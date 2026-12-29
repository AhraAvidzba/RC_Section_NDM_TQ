VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledMinimaxStep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Линейная минимакс-поправка с симметричными ограничениями координат.
' После деления невязок на исходный максимум задача имеет допустимое начало:
' при x = 0 величина z = 0 удовлетворяет ±(r + A x) + z <= 1.
' Максимизация z ограниченным прямым симплекс-методом уменьшает наибольшую
' невязку. Изменяемый базис состоит из координат и запасов неравенств.
Private Const UNBOUNDED As Double = 1E+100
Private Const PIVOT_TOL As Double = 1E-11
Private Const SMALL_PIVOT As Double = 1E-8
Private Const RATIO_ROUNDOFF As Double = 1E-10
Private Const CHECK_TOL As Double = 0.00000002
Private Const MAX_PIVOTS As Long = 4000
Private Const DOUBLE_EPSILON As Double = 2.220446049250313E-16

Private mVariables As Long, mRows As Long
Private mTable() As Double, mCost() As Double, mScale() As Double
Private mValue() As Double, mLower() As Double, mUpper() As Double
Private mBasic() As Long, mNonbasic() As Long, mColumn() As Double
Private mPlaneScale() As Double
Private mPivotCount As Long, mStalledPivots As Long
Private mHasPausedTrial As Boolean
Private mReuseBasis As Boolean
Private mRefineWindowBasis As Boolean, mReuseWindowBasis As Boolean, mReusedPreviousBasis As Boolean
Private mPreviousBasisCount As Long, mPreviousBasisWidth As Long, mPreviousBasisHeight As Long
Private mPreviousBasisRows() As Long, mPreviousBasisCols() As Long, mPreviousBasisSide() As Long, mPreviousBasisValue() As Double
Private mPreviousBasisSystem As New CCoupledLinearSystem
Private mPivotStarts() As Long, mPivotFactors() As Double, mPivotActive() As Double

' matrix(переменная, уравнение). Отрицательная ширина освобождает координату,
' нулевая закрепляет. Результат возвращается в исходных единицах.
' При заданной достаточной норме допустимая проба может быть возвращена до двойственной проверки оптимума.
Friend Function TryMinimize(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef correction() As Double, ByRef predictedNorm As Double, _
        Optional ByVal sufficientNorm As Double = 0#, Optional ByRef paused As Boolean = False) As Boolean
    Dim planes() As Double, bounds() As Double
    TryMinimize = Solve(matrix, residual, widths, planes, bounds, 0, correction, predictedNorm, sufficientNorm)
    paused = mHasPausedTrial
End Function

' Завершает ту же линейную задачу после отклонения пробной поправки нелинейным решателем.
' Матрица, невязка и ширины должны оставаться теми же до возобновления.
Friend Function ResumeMinimize(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean
    If Not mHasPausedTrial Then Err.Raise 5, "CCoupledMinimaxStep", "Нет приостановленной минимаксной поправки."
    Dim planes() As Double, bounds() As Double
    ResumeMinimize = Solve(matrix, residual, widths, planes, bounds, 0, correction, predictedNorm, resumeTrial:=True)
End Function

' Добавляет односторонние ограничения поправки planes(:, i)' * x <= bounds(i).
' Неотрицательный правый столбец сохраняет допустимый начальный базис при x = 0.
Friend Function TryMinimizeConstrained(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef planes() As Double, ByRef bounds() As Double, ByVal planeCount As Long, _
        ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean
    TryMinimizeConstrained = Solve(matrix, residual, widths, planes, bounds, planeCount, correction, predictedNorm)
End Function

' Ограничивает максимум -matrix(:, 1)' * x по неотрицательным весам плоскостей и конечным ширинам.
' Вклад дефекта двойственного уравнения вычисляется в исходных координатах ограниченной поправки.
Friend Function TryBoundedSupportUpper(ByRef matrix() As Double, ByRef widths() As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByRef support As Double) As Boolean
    support = 0#
    On Error GoTo ArithmeticFailure
    Dim planeCount As Long, coordinates As Long, i As Long, j As Long, id As Long
    coordinates = UBound(widths): planeCount = UBound(bounds)
    If LBound(matrix, 1) <> 1 Or UBound(matrix, 1) <> coordinates Or LBound(matrix, 2) <> 1 Or _
            UBound(matrix, 2) <> 1 Or LBound(widths) <> 1 Or LBound(bounds) <> 1 Then Exit Function
    If LBound(planes, 1) <> 1 Or UBound(planes, 1) <> coordinates Or LBound(planes, 2) <> 1 Or _
            UBound(planes, 2) <> planeCount Then Exit Function
    For j = 1 To coordinates
        If widths(j) < 0# Then Exit Function
    Next j

    Dim origin(1 To 1) As Double, planeWeights() As Double
    origin(1) = 1#: mVariables = coordinates + 1: mRows = 2 + planeCount
    mPivotCount = 0: mStalledPivots = 0: mHasPausedTrial = False
    If Not Prepare(matrix, origin, widths, 1#, planes, bounds, planeCount) Then Exit Function
    Call MaximizeGain(0#)
    ReDim planeWeights(1 To planeCount)
    For j = 1 To mVariables
        id = mNonbasic(j) - mVariables - 2
        If id > 0 Then planeWeights(id) = GeomMax(0#, -mCost(j)) / mPlaneScale(id)
    Next j

    Dim defect As Double, magnitude As Double, term As Double, rounding As Double, boxSupport As Double
    rounding = (2# * (coordinates + planeCount) + 8#) * DOUBLE_EPSILON
    For i = 1 To planeCount: support = support + planeWeights(i) * bounds(i): Next i
    For j = 1 To coordinates
        defect = -matrix(j, 1): magnitude = Abs(defect)
        boxSupport = boxSupport + widths(j) * magnitude
        For i = 1 To planeCount
            term = planes(j, i) * planeWeights(i)
            defect = defect - term: magnitude = magnitude + Abs(term)
        Next i
        support = support + widths(j) * (Abs(defect) + rounding * magnitude)
    Next j
    support = GeomMin(support, boxSupport) * (1# + rounding)
    TryBoundedSupportUpper = IsFiniteDouble(support)
    Exit Function
ArithmeticFailure:
    If Err.Number <> 6 And Err.Number <> 11 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

' Предлагает короткую поправку в полосе между параллельными гранями и внутри заданных ширин.
' Демпфирование задаёт квадрат нормы невязки в координатах, масштабированных ширинами.
' Вызывающий решатель проверяет нелинейный отклик и при отказе использует ограниченный минимакс.
' Прямоугольный QR работает только со столбцами физических координат поправки.
Friend Function TryRegularizedSlabStep(ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean
    Erase correction: predictedNorm = 0#
    Dim count As Long, rows As Long, i As Long, j As Long
    count = UBound(widths): rows = UBound(residual)
    If count > rows Then Exit Function
    Dim scaled() As Double, update() As Double, value As Double, penalty As Double, norm As Double, ignored As Double
    Dim factor As Double, extent As Double, columnNorm As Double, largest As Double
    Dim algebra As New CCoupledHybridFactorization
    ReDim scaled(1 To count, 1 To rows)
    For j = 1 To count
        If widths(j) <= 0# Then Exit Function
        columnNorm = 0#
        For i = 1 To rows
            value = matrix(j, i) * widths(j)
            scaled(j, i) = value: columnNorm = columnNorm + value * value
        Next i
        largest = GeomMax(largest, columnNorm)
    Next j
    If largest <= 0# Then Exit Function
    For i = 1 To rows: penalty = penalty + residual(i) ^ 2: Next i
    If penalty <= 0# Then Exit Function
    algebra.Factor scaled, residual, count, pivotColumns:=True, equationCount:=rows
    If Not algebra.TryDampedStep(penalty, update, ignored) Then Exit Function
    If Not RestrictDampedStepToSlab(scaled, residual, widths, planes, bounds, penalty, update) Then Exit Function
    factor = 1#
    For j = 1 To count: extent = GeomMax(extent, Abs(update(j))): Next j
    If extent > 1# Then factor = 1# / extent
    For i = 1 To 2
        value = 0#
        For j = 1 To count: value = value + planes(j, i) * widths(j) * update(j): Next j
        If value > bounds(i) + 0.000000000001 Then factor = GeomMin(factor, bounds(i) / value)
    Next i
    If factor <= 0# Then Exit Function
    ReDim correction(1 To count)
    For j = 1 To count: correction(j) = factor * widths(j) * update(j): Next j
    For i = 1 To rows
        value = residual(i): norm = GeomMax(norm, Abs(value))
        For j = 1 To count: value = value + matrix(j, i) * correction(j): Next j
        predictedNorm = GeomMax(predictedNorm, Abs(value))
    Next i
    TryRegularizedSlabStep = (predictedNorm < (1# - 0.0000001) * norm)
End Function

' Повторяет демпфированное решение вдоль нарушенной грани. Частное решение ортогонально её касательной.
Private Function RestrictDampedStepToSlab(ByRef scaled() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef planes() As Double, ByRef bounds() As Double, _
        ByVal penalty As Double, ByRef update() As Double) As Boolean
    Dim count As Long, rows As Long, i As Long, j As Long, side As Long, face As Long, value As Double
    count = UBound(widths): rows = UBound(residual)
    For side = 1 To 2
        value = 0#
        For j = 1 To count: value = value + planes(j, side) * widths(j) * update(j): Next j
        If value > bounds(side) + 0.000000000001 Then face = side: Exit For
    Next side
    If face = 0 Then RestrictDampedStepToSlab = True: Exit Function
    Dim space As New CCoupledNullSpace, algebra As New CCoupledHybridFactorization
    Dim normal() As Double, reflector() As Double, particular() As Double, matrix() As Double, force() As Double
    Dim target(1 To 1) As Double, reduced() As Double, ignored As Double, product As Double
    ReDim normal(1 To 1, 1 To count)
    For j = 1 To count: normal(1, j) = planes(j, face) * widths(j): Next j
    If Not space.Prepare(normal, count, 1) Then Exit Function
    space.CopySingleReflector reflector
    target(1) = bounds(face): space.SolveTranspose target, particular
    ReDim matrix(1 To count - 1, 1 To rows), force(1 To rows)
    For i = 1 To rows
        value = 0#: force(i) = residual(i)
        For j = 1 To count
            value = value + scaled(j, i) * reflector(j)
            force(i) = force(i) + scaled(j, i) * particular(j)
        Next j
        For j = 2 To count: matrix(j - 1, i) = scaled(j, i) - 2# * value * reflector(j): Next j
    Next i
    algebra.Factor matrix, force, count - 1, pivotColumns:=True, equationCount:=rows
    If Not algebra.TryDampedStep(penalty, reduced, ignored) Then Exit Function
    For j = 2 To count: product = product + reduced(j - 1) * reflector(j): Next j
    update(1) = particular(1) - 2# * product * reflector(1)
    For j = 2 To count: update(j) = particular(j) + reduced(j - 1) - 2# * product * reflector(j): Next j
    RestrictDampedStepToSlab = True
End Function

' Проверяет допустимость и независимо восстанавливает нижнюю оценку линейной задачи.
Private Function Solve(ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByVal planeCount As Long, _
        ByRef correction() As Double, ByRef predictedNorm As Double, _
        Optional ByVal sufficientNorm As Double = 0#, Optional ByVal resumeTrial As Boolean = False) As Boolean
    On Error GoTo ArithmeticFailure
    Erase correction: predictedNorm = 0#: mHasPausedTrial = False: mReusedPreviousBasis = False
    If Not resumeTrial Then mPivotCount = 0: mStalledPivots = 0
    If LBound(matrix, 1) <> 1 Or LBound(matrix, 2) <> 1 Or LBound(residual) <> 1 Or LBound(widths) <> 1 Then GoTo BadSize
    mVariables = UBound(widths) + 1
    mRows = 2 * UBound(residual) + planeCount
    If UBound(matrix, 1) <> UBound(widths) Or UBound(matrix, 2) <> UBound(residual) Then GoTo BadSize
    If planeCount < 0 Then GoTo BadSize
    If planeCount > 0 Then
        If LBound(planes, 1) <> 1 Or UBound(planes, 1) <> UBound(widths) Or LBound(planes, 2) <> 1 Or _
                UBound(planes, 2) < planeCount Or LBound(bounds) <> 1 Or UBound(bounds) < planeCount Then GoTo BadSize
    End If
    Dim norm As Double, value As Double, i As Long, j As Long
    For i = 1 To UBound(residual)
        If Not IsFiniteDouble(residual(i)) Then Exit Function
        If Abs(residual(i)) > norm Then norm = Abs(residual(i))
    Next i
    If norm = 0# Then Exit Function
    If Not resumeTrial Then
        If Not Prepare(matrix, residual, widths, norm, planes, bounds, planeCount) Then Exit Function
        If (mReuseBasis And planeCount = 0) Or mReuseWindowBasis Then
            If TryPreviousBasis(matrix, residual, widths, norm, correction, predictedNorm, planes, bounds, planeCount) Then
                mReusedPreviousBasis = True: Solve = True: Exit Function
            End If
        End If
    End If
    Dim sufficientGain As Double
    If sufficientNorm > 0# And sufficientNorm < norm Then sufficientGain = 1# - sufficientNorm / norm
    If Not MaximizeGain(sufficientGain) Then Exit Function
    ' Уточнение относится к готовой изолированной задаче. При остановке внутри симплекса сохраняется его таблица.
    If mRefineWindowBasis And Not mHasPausedTrial Then Call RefineWindowBasis(matrix, residual, norm, planes, bounds)
    Dim trial() As Double, maximum As Double
    ReDim trial(1 To UBound(widths))
    For j = 1 To UBound(widths)
        trial(j) = mValue(j) * (norm / mScale(j))
        If widths(j) >= 0# And Abs(trial(j)) > widths(j) Then
            If Abs(trial(j)) - widths(j) > CHECK_TOL * GeomMax(widths(j), norm / mScale(j)) Then Exit Function
            trial(j) = Sgn(trial(j)) * widths(j)
        End If
    Next j
    For i = 1 To UBound(residual)
        value = residual(i)
        For j = 1 To UBound(widths)
            value = value + matrix(j, i) * trial(j)
        Next j
        If Abs(value) > maximum Then maximum = Abs(value)
    Next i
    If maximum >= norm * (1# - PIVOT_TOL) Then Exit Function
    If Abs(maximum / norm - (1# - mValue(mVariables))) > CHECK_TOL Then Exit Function
    For i = 1 To planeCount
        value = -bounds(i)
        For j = 1 To UBound(widths): value = value + planes(j, i) * trial(j): Next j
        If value / mPlaneScale(i) > CHECK_TOL Then Exit Function
    Next i
    If mHasPausedTrial Then
        If maximum > sufficientNorm + CHECK_TOL * norm Then Exit Function
    Else
        If Not DualVerified(matrix, residual, widths, norm, maximum, planes, bounds, planeCount) Then Exit Function
        If (mReuseBasis And planeCount = 0) Or mReuseWindowBasis Then RememberBasis norm
    End If
    correction = trial: predictedNorm = maximum: Solve = True
    Exit Function
BadSize:
    Err.Raise 5, "CCoupledMinimaxStep", "Размеры невязок, касательной и ограничений поправки несовместимы."
ArithmeticFailure:
    If Err.Number <> 6 And Err.Number <> 11 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

Private Function Prepare(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByVal norm As Double, ByRef planes() As Double, ByRef bounds() As Double, _
        ByVal planeCount As Long) As Boolean
    Dim total As Long, count As Long, i As Long, j As Long, k As Long, magnitude As Double
    total = mVariables + mRows: count = UBound(residual)
    ReDim mTable(1 To mRows * mVariables): ReDim mCost(1 To mVariables): ReDim mScale(1 To UBound(widths))
    ReDim mBasic(1 To mRows): ReDim mNonbasic(1 To mVariables): ReDim mColumn(1 To mRows)
    ReDim mPivotStarts(1 To mVariables), mPivotActive(1 To mVariables), mPivotFactors(1 To mVariables)
    ReDim mValue(1 To total): ReDim mLower(1 To total): ReDim mUpper(1 To total)
    For j = 1 To UBound(widths)
        If Not IsFiniteDouble(widths(j)) Then Exit Function
        magnitude = 0#
        For i = 1 To count
            If Not IsFiniteDouble(matrix(j, i)) Then Exit Function
            If Abs(matrix(j, i)) > magnitude Then magnitude = Abs(matrix(j, i))
        Next i
        If magnitude = 0# Then magnitude = 1#
        mScale(j) = magnitude
        If widths(j) < 0# Then
            mUpper(j) = UNBOUNDED
        Else
            mUpper(j) = widths(j) * (magnitude / norm)
            If mUpper(j) >= UNBOUNDED Then Exit Function
        End If
        mLower(j) = -mUpper(j): mNonbasic(j) = j
        Dim firstRow As Long: firstRow = (j - 1) * mRows
        For i = 1 To count
            mTable(firstRow + i) = matrix(j, i) / magnitude
            mTable(firstRow + i + count) = -mTable(firstRow + i)
        Next i
    Next j
    mNonbasic(mVariables) = mVariables: mCost(mVariables) = 1#: mUpper(mVariables) = 1#
    For i = 1 To 2 * count
        k = mVariables + i: mBasic(i) = k: mUpper(k) = UNBOUNDED
        mTable((mVariables - 1) * mRows + i) = 1#
        If i <= count Then
            mValue(k) = 1# - residual(i) / norm
        Else
            mValue(k) = 1# + residual(i - count) / norm
        End If
    Next i
    If planeCount > 0 Then
        ReDim mPlaneScale(1 To planeCount)
        Dim row As Long, coefficient As Double
        For i = 1 To planeCount
            row = 2 * count + i: k = mVariables + row
            If Not IsFiniteDouble(bounds(i)) Or bounds(i) < 0# Then Exit Function
            magnitude = bounds(i)
            For j = 1 To UBound(widths)
                If Not IsFiniteDouble(planes(j, i)) Then Exit Function
                coefficient = planes(j, i) * (norm / mScale(j))
                mTable((j - 1) * mRows + row) = coefficient
                magnitude = GeomMax(magnitude, Abs(coefficient))
            Next j
            If magnitude = 0# Then magnitude = 1#
            mPlaneScale(i) = magnitude
            For j = 1 To UBound(widths): mTable((j - 1) * mRows + row) = mTable((j - 1) * mRows + row) / magnitude: Next j
            mBasic(row) = k: mUpper(k) = UNBOUNDED: mValue(k) = bounds(i) / magnitude
        Next i
    End If
    Prepare = True
End Function

' Выполняет симплексные перестановки и при необходимости сохраняет допустимый базис для возобновления.
Private Function MaximizeGain(ByVal sufficientGain As Double) As Boolean
    Dim enter As Long, leave As Long, enteringId As Long, leavingId As Long
    Dim i As Long, id As Long, stalled As Long, direction As Double, rate As Double
    Dim distance As Double, alpha As Double, limit As Double, width As Double, minimum As Double
    Dim firstRow As Long, ratio() As Double: ReDim ratio(1 To mRows)
    Dim firstPivot As Long: firstPivot = mPivotCount
    stalled = mStalledPivots
    For mPivotCount = firstPivot To MAX_PIVOTS - 1
        enter = EnteringColumn(stalled >= 20)
        If enter = 0 Then MaximizeGain = True: Exit Function
        enteringId = mNonbasic(enter): direction = Sgn(mCost(enter))
        If direction > 0# Then width = mUpper(enteringId) - mValue(enteringId) Else width = mValue(enteringId) - mLower(enteringId)
        minimum = UNBOUNDED: firstRow = (enter - 1) * mRows
        For i = 1 To mRows
            id = mBasic(i): mColumn(i) = mTable(firstRow + i)
            rate = direction * mColumn(i): distance = UNBOUNDED
            If rate > PIVOT_TOL And mLower(id) > -UNBOUNDED Then
                distance = (mValue(id) - mLower(id)) / rate
            ElseIf rate < -PIVOT_TOL And mUpper(id) < UNBOUNDED Then
                distance = (mValue(id) - mUpper(id)) / rate
            End If
            ratio(i) = distance
            If distance < minimum Then minimum = distance
        Next i
        leave = 0: alpha = width
        If minimum <= width Then
            If minimum >= UNBOUNDED Then Exit Function
            limit = minimum + 1E-13 * GeomMax(1#, Abs(minimum))
            For i = 1 To mRows
                If ratio(i) <= limit Then
                    If leave = 0 Then
                        leave = i
                    ElseIf stalled >= 20 Then
                        If mBasic(i) < mBasic(leave) Then leave = i
                    ElseIf Abs(mColumn(i)) > Abs(mColumn(leave)) Then
                        leave = i
                    End If
                End If
            Next i
            If mRefineWindowBasis Or Abs(mColumn(leave)) < SMALL_PIVOT Then leave = StableLeavingRow(ratio, width, leave)
            alpha = GeomMax(0#, ratio(leave))
        End If
        For i = 1 To mRows
            id = mBasic(i): mValue(id) = mValue(id) - alpha * direction * mColumn(i)
        Next i
        If alpha <= PIVOT_TOL Then stalled = stalled + 1 Else stalled = 0
        If leave = 0 Then
            If direction > 0# Then mValue(enteringId) = mUpper(enteringId) Else mValue(enteringId) = mLower(enteringId)
        Else
            leavingId = mBasic(leave)
            If direction * mColumn(leave) > 0# Then mValue(leavingId) = mLower(leavingId) Else mValue(leavingId) = mUpper(leavingId)
            mValue(enteringId) = mValue(enteringId) + direction * alpha
            Pivot enter, leave
            mNonbasic(enter) = leavingId: mBasic(leave) = enteringId
        End If
        If sufficientGain > 0# And mValue(mVariables) >= sufficientGain Then
            mHasPausedTrial = True: mStalledPivots = stalled: mPivotCount = mPivotCount + 1
            MaximizeGain = True: Exit Function
        End If
    Next mPivotCount
End Function

' Двухпроходный выбор по Харрису применяется при малом ведущем элементе.
' Рабочий запас относится к нормированному базису. Границы итоговой поправки проверяет Solve.
Private Function StableLeavingRow(ByRef ratio() As Double, ByVal width As Double, ByVal original As Long) As Long
    Dim limit As Double: limit = width ' Входящая координата должна остаться в собственных границах.
    Dim i As Long, magnitude As Double
    For i = 1 To mRows
        If ratio(i) < UNBOUNDED Then limit = GeomMin(limit, ratio(i) + RATIO_ROUNDOFF / Abs(mColumn(i)))
    Next i
    StableLeavingRow = original
    magnitude = Abs(mColumn(original))
    For i = 1 To mRows
        If ratio(i) >= 0# And ratio(i) <= limit And Abs(mColumn(i)) > magnitude Then
            StableLeavingRow = i: magnitude = Abs(mColumn(i))
        End If
    Next i
End Function

' Правило наискорейшего подъёма учитывает изменение всего базиса.
' При последовательных нулевых шагах используется порядок номеров переменных.
Private Function EnteringColumn(ByVal byNumber As Boolean) As Long
    Dim j As Long, id As Long, i As Long, best As Long, score As Double, bestScore As Double
    Dim firstRow As Long, testedRows As Long, cost As Double
    testedRows = 4 * (mRows \ 8)
    For j = 1 To mVariables
        id = mNonbasic(j)
        If (mCost(j) > PIVOT_TOL And mValue(id) < mUpper(id)) Or (mCost(j) < -PIVOT_TOL And mValue(id) > mLower(id)) Then
            If byNumber Then
                If best = 0 Then
                    best = j
                ElseIf id < mNonbasic(best) Then
                    best = j
                End If
            ElseIf Abs(mCost(j)) > bestScore Then
                ' Знаменатель оценки не меньше единицы. Столбец с меньшей приведённой стоимостью не улучшит выбор.
                score = 1#: firstRow = (j - 1) * mRows: cost = Abs(mCost(j))
                If bestScore > 0# And testedRows > 0 Then
                    SumColumnSquares firstRow, 1, testedRows, score
                    ' Оставшиеся квадраты неотрицательны. При равной оценке остаётся прежний столбец.
                    If cost / Sqr(score) <= bestScore Then GoTo NextColumn
                    SumColumnSquares firstRow, testedRows + 1, mRows, score
                Else
                    SumColumnSquares firstRow, 1, mRows, score
                End If
                score = cost / Sqr(score)
                If score > bestScore Then bestScore = score: best = j
            End If
        End If
NextColumn:
    Next j
    EnteringColumn = best
End Function

' Суммирует квадраты в исходном порядке по диапазону ведущего столбца.
Private Sub SumColumnSquares(ByVal firstRow As Long, ByVal first As Long, ByVal last As Long, ByRef score As Double)
    Dim i As Long, position As Long, value As Double
    For i = first To last - 3 Step 4
        position = firstRow + i
        value = mTable(position): score = score + value * value
        value = mTable(position + 1): score = score + value * value
        value = mTable(position + 2): score = score + value * value
        value = mTable(position + 3): score = score + value * value
    Next i
    For i = i To last
        value = mTable(firstRow + i): score = score + value * value
    Next i
End Sub

Private Sub Pivot(ByVal enter As Long, ByVal leave As Long)
    Dim pivotValue As Double, reduced As Double, coefficient As Double, i As Long, j As Long
    Dim firstRow As Long, position As Long, active As Long, enteringOffset As Long
    Dim v1 As Double, v2 As Double, v3 As Double, v4 As Double, v5 As Double, v6 As Double, v7 As Double, v8 As Double, v9 As Double, v10 As Double, v11 As Double, v12 As Double, v13 As Double, v14 As Double, v15 As Double, v16 As Double
    pivotValue = mColumn(leave): reduced = mCost(enter)
    enteringOffset = (enter - 1) * mRows
    For j = 1 To mVariables
        firstRow = (j - 1) * mRows
        If j <> enter Then
            coefficient = mTable(firstRow + leave) / pivotValue
            mPivotFactors(j) = coefficient
            If coefficient <> 0# Then
                active = active + 1
                mPivotStarts(active) = firstRow: mPivotActive(active) = coefficient
                mCost(j) = mCost(j) - reduced * coefficient
            End If
        End If
    Next j
    For i = 1 To mRows - 15 Step 16
        v1 = mColumn(i + 0)
        v2 = mColumn(i + 1)
        v3 = mColumn(i + 2)
        v4 = mColumn(i + 3)
        v5 = mColumn(i + 4)
        v6 = mColumn(i + 5)
        v7 = mColumn(i + 6)
        v8 = mColumn(i + 7)
        v9 = mColumn(i + 8)
        v10 = mColumn(i + 9)
        v11 = mColumn(i + 10)
        v12 = mColumn(i + 11)
        v13 = mColumn(i + 12)
        v14 = mColumn(i + 13)
        v15 = mColumn(i + 14)
        v16 = mColumn(i + 15)
        For j = 1 To active
            position = mPivotStarts(j) + i: coefficient = mPivotActive(j)
            mTable(position + 0) = mTable(position + 0) - v1 * coefficient
            mTable(position + 1) = mTable(position + 1) - v2 * coefficient
            mTable(position + 2) = mTable(position + 2) - v3 * coefficient
            mTable(position + 3) = mTable(position + 3) - v4 * coefficient
            mTable(position + 4) = mTable(position + 4) - v5 * coefficient
            mTable(position + 5) = mTable(position + 5) - v6 * coefficient
            mTable(position + 6) = mTable(position + 6) - v7 * coefficient
            mTable(position + 7) = mTable(position + 7) - v8 * coefficient
            mTable(position + 8) = mTable(position + 8) - v9 * coefficient
            mTable(position + 9) = mTable(position + 9) - v10 * coefficient
            mTable(position + 10) = mTable(position + 10) - v11 * coefficient
            mTable(position + 11) = mTable(position + 11) - v12 * coefficient
            mTable(position + 12) = mTable(position + 12) - v13 * coefficient
            mTable(position + 13) = mTable(position + 13) - v14 * coefficient
            mTable(position + 14) = mTable(position + 14) - v15 * coefficient
            mTable(position + 15) = mTable(position + 15) - v16 * coefficient
        Next j
    Next i
    For i = i To mRows
        v1 = mColumn(i)
        For j = 1 To active
            position = mPivotStarts(j) + i
            mTable(position) = mTable(position) - v1 * mPivotActive(j)
        Next j
    Next i
    coefficient = 1# / pivotValue: mPivotFactors(enter) = coefficient
    For i = 1 To mRows
        mTable(enteringOffset + i) = -mColumn(i) * coefficient
    Next i
    mCost(enter) = -reduced * coefficient
    For j = 1 To mVariables
        mTable((j - 1) * mRows + leave) = mPivotFactors(j)
    Next j
End Sub

' Веса p и q восстанавливаются по приведённым стоимостям запасов. Для q >= 0
' нижняя оценка равна p' r - q' b - sum(width_j * |A_j' p + C_j' q|).
Private Function DualVerified(ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByVal norm As Double, ByVal maximum As Double, ByRef planes() As Double, ByRef bounds() As Double, _
        ByVal planeCount As Long) As Boolean
    If maximum <= CHECK_TOL * norm Then DualVerified = True: Exit Function
    Dim weights() As Double, planeWeights() As Double, count As Long, i As Long, j As Long, id As Long
    Dim grad As Double, total As Double, lower As Double
    count = UBound(residual): ReDim weights(1 To count)
    If planeCount > 0 Then ReDim planeWeights(1 To planeCount)
    For j = 1 To mVariables
        id = mNonbasic(j) - mVariables
        If id > 2 * count Then
            If mCost(j) > CHECK_TOL Then Exit Function
            planeWeights(id - 2 * count) = GeomMax(0#, -mCost(j))
        ElseIf id > count Then
            weights(id - count) = weights(id - count) + mCost(j)
        ElseIf id > 0 Then
            weights(id) = weights(id) - mCost(j)
        End If
    Next j
    For i = 1 To count
        total = total + Abs(weights(i))
    Next i
    total = GeomMax(total, 1#)
    For i = 1 To count
        weights(i) = weights(i) / total: lower = lower + weights(i) * (residual(i) / norm)
    Next i
    For i = 1 To planeCount
        planeWeights(i) = planeWeights(i) / total
        lower = lower - planeWeights(i) * (bounds(i) / mPlaneScale(i))
    Next i
    For j = 1 To UBound(widths)
        grad = 0#
        For i = 1 To count
            grad = grad + (matrix(j, i) / mScale(j)) * weights(i)
        Next i
        For i = 1 To planeCount
            grad = grad + planeWeights(i) * (planes(j, i) * (norm / mScale(j)) / mPlaneScale(i))
        Next i
        If widths(j) < 0# Then
            If Abs(grad) > CHECK_TOL Then Exit Function
        Else
            lower = lower - mUpper(j) * Abs(grad)
        End If
    Next j
    DualVerified = Abs(maximum / norm - lower) <= CHECK_TOL
End Function

Friend Property Get PivotCount() As Long
    PivotCount = mPivotCount
End Property

Friend Sub EnableBasisReuse()
    mReuseBasis = True
End Sub

' Включает пересчёт прямых и двойственных координат для изолированных задач фазового окна.
Friend Sub EnableWindowBasis(ByVal reuse As Boolean)
    mRefineWindowBasis = True: mReuseWindowBasis = reuse
End Sub

' Сообщает, что последняя задача прошла проверку по базису предыдущей задачи.
Friend Property Get ReusedPreviousBasis() As Boolean
    ReusedPreviousBasis = mReusedPreviousBasis
End Property

' Восстанавливает итоговый базис по исходным уравнениям. Запись производится только после решения обеих систем.
Private Function RefineWindowBasis(ByRef matrix() As Double, ByRef residual() As Double, _
        ByVal norm As Double, ByRef planes() As Double, ByRef bounds() As Double) As Boolean
    Dim active() As Boolean, columns() As Long, rows() As Long, indices() As Long
    ReDim active(1 To mVariables + mRows), columns(1 To mVariables), rows(1 To mVariables), indices(1 To mRows)
    Dim i As Long, j As Long, count As Long, total As Long, line As Long, row As Long, source As Long
    For i = 1 To mRows: active(mBasic(i)) = True: Next i
    For j = 1 To mVariables
        If active(j) Then count = count + 1: columns(count) = j
    Next j
    If count = 0 Then Exit Function
    For i = 1 To mRows
        If Not active(mVariables + i) Then
            total = total + 1: rows(total) = i: indices(i) = total
        End If
    Next i
    If total <> count Then Exit Function
    Dim square() As Double, right() As Double, dual() As Double, coefficients() As Double, value As Double, sign As Double
    ReDim square(1 To count, 1 To count), right(1 To count), dual(1 To count), coefficients(1 To mVariables)
    Dim size As Long: size = UBound(residual)
    For i = 1 To count
        line = rows(i)
        If line <= 2 * size Then
            source = line: sign = 1#
            If source > size Then source = source - size: sign = -1#
            right(i) = 1# - sign * residual(source) / norm
            For j = 1 To mVariables - 1: coefficients(j) = sign * matrix(j, source) / mScale(j): Next j
            coefficients(mVariables) = 1#
        Else
            source = line - 2 * size
            right(i) = bounds(source) / mPlaneScale(source)
            For j = 1 To mVariables - 1
                coefficients(j) = planes(j, source) * (norm / mScale(j)) / mPlaneScale(source)
            Next j
            coefficients(mVariables) = 0#
        End If
        For j = 1 To mVariables
            If Not active(j) Then right(i) = right(i) - coefficients(j) * mValue(j)
        Next j
        For j = 1 To count: square(j, i) = coefficients(columns(j)): Next j
    Next i
    If Not mPreviousBasisSystem.Solve(square, right, count) Then Exit Function
    For i = 1 To count
        If columns(i) = mVariables Then dual(i) = 1#
        For j = 1 To i - 1
            value = square(i, j): square(i, j) = square(j, i): square(j, i) = value
        Next j
    Next i
    If Not mPreviousBasisSystem.Solve(square, dual, count) Then Exit Function
    For i = 1 To count: mValue(columns(i)) = right(i): Next i
    For j = 1 To mVariables
        row = mNonbasic(j) - mVariables
        If row > 0 Then mCost(j) = -dual(indices(row))
    Next j
    RefineWindowBasis = True
End Function


' Сохраняет базис текущей задачи. Неподвижные небазисные координаты переносятся по признаку границы.
Private Sub RememberBasis(ByVal norm As Double)
    Dim i As Long, id As Long, row As Long, total As Long
    mPreviousBasisCount = 0: mPreviousBasisWidth = mVariables: mPreviousBasisHeight = mRows
    total = mRows + mVariables
    ReDim mPreviousBasisRows(1 To mVariables), mPreviousBasisCols(1 To mVariables)
    ReDim mPreviousBasisSide(1 To mVariables), mPreviousBasisValue(1 To mVariables)
    Dim active() As Boolean: ReDim active(1 To total)
    For i = 1 To mRows: active(mBasic(i)) = True: Next i
    For id = 1 To mVariables
        If active(id) Then
            mPreviousBasisCount = mPreviousBasisCount + 1: mPreviousBasisCols(mPreviousBasisCount) = id
        ElseIf mValue(id) = mLower(id) Then
            mPreviousBasisSide(id) = -1
        ElseIf mValue(id) = mUpper(id) Then
            mPreviousBasisSide(id) = 1
        ElseIf id < mVariables Then
            mPreviousBasisValue(id) = mValue(id) * (norm / mScale(id))
        Else
            mPreviousBasisValue(id) = mValue(id)
        End If
    Next id
    For i = 1 To mRows
        If Not active(mVariables + i) Then
            row = row + 1: mPreviousBasisRows(row) = i
        End If
    Next i
    If row <> mPreviousBasisCount Then Err.Raise 5, , "Некорректный базис линейной поправки."
End Sub

' Восстанавливает прямое и двойственное решения по базису предыдущей задачи.
' Момент принятия новой материальной истории этим методом не меняется.
Private Function TryPreviousBasis(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByVal norm As Double, ByRef correction() As Double, ByRef predictedNorm As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByVal planeCount As Long) As Boolean
    If mPreviousBasisCount = 0 Or mVariables <> mPreviousBasisWidth Or mRows <> mPreviousBasisHeight Then Exit Function
    Dim count As Long: count = mPreviousBasisCount
    Dim values() As Double, square() As Double, rhs() As Double, dual() As Double, basis() As Boolean
    ReDim values(1 To mVariables), square(1 To count, 1 To count), rhs(1 To count), basis(1 To mVariables)
    Dim i As Long, j As Long, row As Long, id As Long, value As Double, column As Long
    For i = 1 To count: basis(mPreviousBasisCols(i)) = True: Next i
    For id = 1 To mVariables
        If Not basis(id) Then
            If mPreviousBasisSide(id) < 0 Then
                If mLower(id) <= -UNBOUNDED Then Exit Function
                values(id) = mLower(id)
            ElseIf mPreviousBasisSide(id) > 0 Then
                If mUpper(id) >= UNBOUNDED Then Exit Function
                values(id) = mUpper(id)
            ElseIf id < mVariables Then
                values(id) = mPreviousBasisValue(id) * (mScale(id) / norm)
            Else
                values(id) = mPreviousBasisValue(id)
            End If
        End If
    Next id
    For i = 1 To count
        row = mPreviousBasisRows(i): rhs(i) = mValue(mVariables + row)
        For id = 1 To mVariables
            If values(id) <> 0# Then rhs(i) = rhs(i) - mTable((id - 1) * mRows + row) * values(id)
        Next id
        For j = 1 To count: square(j, i) = mTable((mPreviousBasisCols(j) - 1) * mRows + row): Next j
    Next i
    If Not mPreviousBasisSystem.Solve(square, rhs, count) Then Exit Function
    For i = 1 To count: values(mPreviousBasisCols(i)) = rhs(i): Next i
    For id = 1 To mVariables
        If values(id) < mLower(id) - CHECK_TOL Or values(id) > mUpper(id) + CHECK_TOL Then Exit Function
    Next id
    Dim trial() As Double, maximum As Double
    ReDim trial(1 To mVariables - 1)
    For j = 1 To UBound(trial)
        trial(j) = values(j) * (norm / mScale(j))
        If widths(j) >= 0# And Abs(trial(j)) > widths(j) Then trial(j) = Sgn(trial(j)) * widths(j)
    Next j
    For row = 1 To UBound(residual)
        value = residual(row)
        For j = 1 To UBound(trial): value = value + matrix(j, row) * trial(j): Next j
        maximum = GeomMax(maximum, Abs(value))
    Next row
    If maximum >= norm * (1# - PIVOT_TOL) Then Exit Function
    If Abs(maximum / norm - (1# - values(mVariables))) > CHECK_TOL Then Exit Function
    For row = 1 To planeCount
        value = -bounds(row)
        For j = 1 To UBound(trial): value = value + planes(j, row) * trial(j): Next j
        If value / mPlaneScale(row) > CHECK_TOL Then Exit Function
    Next row
    ReDim dual(1 To count)
    For i = 1 To count
        If mPreviousBasisCols(i) = mVariables Then dual(i) = 1#
        For j = 1 To i - 1
            value = square(i, j): square(i, j) = square(j, i): square(j, i) = value
        Next j
    Next i
    If Not mPreviousBasisSystem.Solve(square, dual, count) Then Exit Function
    Dim bound As Double, gradient As Double
    For i = 1 To count
        If dual(i) < -CHECK_TOL Then Exit Function
        dual(i) = GeomMax(dual(i), 0#)
        bound = bound + dual(i) * mValue(mVariables + mPreviousBasisRows(i))
    Next i
    For id = 1 To mVariables
        gradient = 0#: If id = mVariables Then gradient = 1#
        column = (id - 1) * mRows
        For i = 1 To count: gradient = gradient - mTable(column + mPreviousBasisRows(i)) * dual(i): Next i
        If mUpper(id) >= UNBOUNDED Then
            If Abs(gradient) > CHECK_TOL Then Exit Function
        ElseIf gradient > 0# Then
            bound = bound + mUpper(id) * gradient
        Else
            bound = bound + mLower(id) * gradient
        End If
    Next id
    If Abs(bound - values(mVariables)) > CHECK_TOL Then Exit Function
    correction = trial: predictedNorm = maximum: TryPreviousBasis = True
    For id = 1 To mVariables - 1
        If mPreviousBasisSide(id) = 0 Then mPreviousBasisValue(id) = trial(id)
    Next id
    If mPreviousBasisSide(mVariables) = 0 Then mPreviousBasisValue(mVariables) = values(mVariables)
End Function

' Продолжает только текущую минимаксную задачу после добавления неравенств.
' Вызывающий код уже получил проверенный оптимум. Касательная, остатки, границы
' переменных и старые плоскости внутри одной итерации остаются неизменными.
Private Function TryAppendConstrainedPlanes(ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByVal count As Long, ByRef delta() As Double, _
        ByRef predicted As Double, ByRef dualSteps As Long) As Boolean
    If TryExtendConstrainedBasis(matrix, residual, widths, planes, bounds, count, delta, predicted, dualSteps) Then
        TryAppendConstrainedPlanes = True
    Else
        ' Холодное решение полностью переписывает таблицу, включая прерванную перестановку.
        TryAppendConstrainedPlanes = TryMinimizeConstrained(matrix, residual, widths, planes, bounds, count, delta, predicted)
    End If
End Function

' При большом дополнении сначала решает с нуля в запасном объекте. Текущий базис
' сохраняется до проверки нового решения, чтобы при отказе продолжить с него.
Friend Function TryExtendConstrainedWithReserve(ByVal reserve As CCoupledMinimaxStep, ByRef matrix() As Double, _
        ByRef residual() As Double, ByRef widths() As Double, ByRef planes() As Double, ByRef bounds() As Double, _
        ByVal count As Long, ByRef delta() As Double, ByRef predicted As Double, _
        ByRef reserveUsed As Boolean) As Boolean
    Dim dualSteps As Long, added As Long
    reserveUsed = False: added = 2 * UBound(residual) + count - mRows
    If added > UBound(widths) Then
        If reserve.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, count, delta, predicted) Then
            reserveUsed = True
            TryExtendConstrainedWithReserve = True
            Exit Function
        End If
        ' Повторный запуск с нуля уже отклонён. Остаётся попытка восстановить допустимость из текущего базиса.
        TryExtendConstrainedWithReserve = TryExtendConstrainedBasis(matrix, residual, widths, planes, bounds, count, delta, predicted, dualSteps)
    Else
        TryExtendConstrainedWithReserve = TryAppendConstrainedPlanes(matrix, residual, widths, planes, bounds, count, delta, predicted, dualSteps)
    End If
End Function

' Новые запасы начинают в базисе с нулевой стоимостью. Для каждого ограничения
' C x <= b производная запаса по небазисным координатам равна -(C_N - C_B T).
Private Function TryExtendConstrainedBasis(ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByVal count As Long, ByRef delta() As Double, _
        ByRef predicted As Double, ByRef dualSteps As Long) As Boolean
    On Error GoTo Failed
    Dim norm As Double, original As Long, oldRows As Long, added As Long, total As Long, i As Long, j As Long
    Dim start As Long, dest As Long, k As Long, id As Long, row As Long, value As Double, planeMagnitude As Double
    Dim coefficients() As Double, active() As Long, fromRow() As Long, n As Long, column As Long, term As Double
    dualSteps = 0
    original = 2 * UBound(residual): oldRows = mRows: added = original + count - mRows
    If mHasPausedTrial Or mVariables <> UBound(widths) + 1 Or added <= 0 Or oldRows <= original Then Exit Function
    For i = 1 To UBound(residual): norm = GeomMax(norm, Abs(residual(i))): Next i
    If norm <= 0# Then Exit Function
    mRows = oldRows + added: total = mRows + mVariables
    ReDim Preserve mTable(1 To mRows * mVariables), mColumn(1 To mRows)
    ReDim Preserve mBasic(1 To mRows), mPlaneScale(1 To count)
    ReDim Preserve mValue(1 To total), mLower(1 To total), mUpper(1 To total)
    ReDim coefficients(1 To mVariables), active(1 To mVariables), fromRow(1 To mVariables)
    ' Старые столбцы хранятся подряд. Перенос с конца исключает перезапись соседних данных.
    For j = mVariables To 2 Step -1
        start = (j - 1) * oldRows: dest = (j - 1) * mRows
        For i = oldRows To 1 Step -1: mTable(dest + i) = mTable(start + i): Next i
    Next j
    For row = 1 To oldRows
        id = mBasic(row)
        If id < mVariables Then n = n + 1: active(n) = id: fromRow(n) = row
    Next row
    For row = oldRows + 1 To mRows
        i = row - original: planeMagnitude = bounds(i): value = planeMagnitude
        If Not IsFiniteDouble(planeMagnitude) Or planeMagnitude < 0# Then Exit Function
        For j = 1 To mVariables - 1
            term = planes(j, i) * (norm / mScale(j))
            If Not IsFiniteDouble(term) Then Exit Function
            coefficients(j) = term
            If Abs(term) > planeMagnitude Then planeMagnitude = Abs(term)
            value = value - term * mValue(j)
        Next j
        If planeMagnitude = 0# Then planeMagnitude = 1#
        mPlaneScale(i) = planeMagnitude: id = mVariables + row
        mBasic(row) = id: mUpper(id) = UNBOUNDED: mValue(id) = value / planeMagnitude
        For j = 1 To mVariables
            column = (j - 1) * mRows: id = mNonbasic(j): value = 0#
            If id < mVariables Then value = coefficients(id)
            For k = 1 To n: value = value - coefficients(active(k)) * mTable(column + fromRow(k)): Next k
            mTable(column + row) = value / planeMagnitude
        Next j
    Next row
    If Not RestoreConstrainedFeasibility(dualSteps) Then Exit Function
    ' Повторно проверяем исходные неравенства и разрыв прямой и двойственной целей.
    mPivotCount = dualSteps: mStalledPivots = 0
    TryExtendConstrainedBasis = Solve(matrix, residual, widths, planes, bounds, count, delta, predicted, resumeTrial:=True)
    Exit Function
Failed:
    If Err.Number <> 6 And Err.Number <> 11 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

' Двойственный симплекс с нижней и верхней границами. Движение небазисной переменной
' должно уменьшать нарушение выбранной строки при сохранении знаков приведённых стоимостей.
Private Function RestoreConstrainedFeasibility(ByRef steps As Long) As Boolean
    Dim i As Long, j As Long, id As Long, enter As Long, leave As Long, enteringId As Long, leavingId As Long
    Dim gap As Double, worst As Double, limit As Double, direction As Double, coefficient As Double, cost As Double
    Dim pivotAbs As Double, ratio As Double, best As Double, first As Long, movement As Double, desired As Double
    For steps = 0 To 127
        worst = PIVOT_TOL: leave = 0
        For i = 1 To mRows
            id = mBasic(i): gap = mLower(id) - mValue(id)
            If gap > worst Then
                worst = gap: leave = i: limit = mLower(id): desired = 1#
            Else
                gap = mValue(id) - mUpper(id)
                If gap > worst Then worst = gap: leave = i: limit = mUpper(id): desired = -1#
            End If
        Next i
        If leave = 0 Then RestoreConstrainedFeasibility = True: Exit Function
        best = UNBOUNDED: enter = 0: pivotAbs = 0#
        For j = 1 To mVariables
            coefficient = mTable((j - 1) * mRows + leave)
            If Abs(coefficient) <= PIVOT_TOL Then GoTo SkipColumn
            id = mNonbasic(j): direction = -desired * Sgn(coefficient)
            If direction > 0# Then
                If mValue(id) >= mUpper(id) Then GoTo SkipColumn
            Else
                If mValue(id) <= mLower(id) Then GoTo SkipColumn
            End If
            cost = -direction * mCost(j)
            If cost < -PIVOT_TOL Then Exit Function
            If cost < 0# Then cost = 0#
            ratio = cost / Abs(coefficient)
            If ratio < best Or (ratio = best And Abs(coefficient) > pivotAbs) Then
                best = ratio: enter = j: pivotAbs = Abs(coefficient)
            End If
SkipColumn:
        Next j
        If enter = 0 Or pivotAbs < SMALL_PIVOT Then Exit Function
        enteringId = mNonbasic(enter): leavingId = mBasic(leave): first = (enter - 1) * mRows
        movement = (mValue(leavingId) - limit) / mTable(first + leave)
        For i = 1 To mRows
            mColumn(i) = mTable(first + i): id = mBasic(i)
            mValue(id) = mValue(id) - movement * mColumn(i)
        Next i
        mValue(enteringId) = mValue(enteringId) + movement: mValue(leavingId) = limit
        Pivot enter, leave
        mBasic(leave) = enteringId: mNonbasic(enter) = leavingId
    Next steps
End Function
