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
Private Const CHECK_TOL As Double = 0.00000002
Private Const MAX_PIVOTS As Long = 4000

Private mVariables As Long, mRows As Long
Private mTable() As Double, mCost() As Double, mScale() As Double
Private mValue() As Double, mLower() As Double, mUpper() As Double
Private mBasic() As Long, mNonbasic() As Long, mColumn() As Double
Private mPlaneScale() As Double
Private mPivotCount As Long

' matrix(переменная, уравнение). Отрицательная ширина освобождает координату,
' нулевая закрепляет. Результат возвращается в исходных единицах.
Friend Function TryMinimize(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean
    Dim planes() As Double, bounds() As Double
    TryMinimize = Solve(matrix, residual, widths, planes, bounds, 0, correction, predictedNorm)
End Function

' Добавляет односторонние ограничения поправки planes(:, i)' * x <= bounds(i).
' Неотрицательный правый столбец сохраняет допустимый начальный базис при x = 0.
Friend Function TryMinimizeConstrained(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef planes() As Double, ByRef bounds() As Double, ByVal planeCount As Long, _
        ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean
    TryMinimizeConstrained = Solve(matrix, residual, widths, planes, bounds, planeCount, correction, predictedNorm)
End Function

' Проверяет допустимость и независимо восстанавливает нижнюю оценку линейной задачи.
Private Function Solve(ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByVal planeCount As Long, _
        ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean
    On Error GoTo ArithmeticFailure
    Erase correction: predictedNorm = 0#: mPivotCount = 0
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
    If Not Prepare(matrix, residual, widths, norm, planes, bounds, planeCount) Then Exit Function
    If Not MaximizeGain() Then Exit Function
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
    If Not DualVerified(matrix, residual, widths, norm, maximum, planes, bounds, planeCount) Then Exit Function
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

Private Function MaximizeGain() As Boolean
    Dim enter As Long, leave As Long, enteringId As Long, leavingId As Long
    Dim i As Long, id As Long, stalled As Long, direction As Double, rate As Double
    Dim distance As Double, alpha As Double, limit As Double, width As Double, minimum As Double
    Dim firstRow As Long, ratio() As Double: ReDim ratio(1 To mRows)
    For mPivotCount = 0 To MAX_PIVOTS - 1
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
    Next mPivotCount
End Function

' Правило наискорейшего подъёма учитывает изменение всего базиса.
' При последовательных нулевых шагах используется порядок номеров переменных.
Private Function EnteringColumn(ByVal byNumber As Boolean) As Long
    Dim j As Long, id As Long, i As Long, best As Long, score As Double, bestScore As Double
    Dim firstRow As Long, limit As Long, position As Long, value As Double
    limit = mRows - 3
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
                score = 1#: firstRow = (j - 1) * mRows
                ' Сумма накапливается в исходном порядке по строкам.
                For i = 1 To limit Step 4
                    position = firstRow + i
                    value = mTable(position): score = score + value * value
                    value = mTable(position + 1): score = score + value * value
                    value = mTable(position + 2): score = score + value * value
                    value = mTable(position + 3): score = score + value * value
                Next i
                For i = i To mRows
                    value = mTable(firstRow + i): score = score + value * value
                Next i
                score = Abs(mCost(j)) / Sqr(score)
                If score > bestScore Then bestScore = score: best = j
            End If
        End If
    Next j
    EnteringColumn = best
End Function

Private Sub Pivot(ByVal enter As Long, ByVal leave As Long)
    Dim pivotValue As Double, reduced As Double, coefficient As Double, i As Long, j As Long
    Dim firstRow As Long, limit As Long, position As Long
    limit = mRows - 3
    pivotValue = mColumn(leave): reduced = mCost(enter)
    For j = 1 To mVariables
        firstRow = (j - 1) * mRows
        If j = enter Then
            coefficient = 1# / pivotValue
            For i = 1 To mRows
                mTable(firstRow + i) = -mColumn(i) * coefficient
            Next i
            mCost(j) = -reduced * coefficient
        Else
            coefficient = mTable(firstRow + leave) / pivotValue
            If coefficient <> 0# Then
                For i = 1 To limit Step 4
                    position = firstRow + i
                    mTable(position) = mTable(position) - mColumn(i) * coefficient
                    mTable(position + 1) = mTable(position + 1) - mColumn(i + 1) * coefficient
                    mTable(position + 2) = mTable(position + 2) - mColumn(i + 2) * coefficient
                    mTable(position + 3) = mTable(position + 3) - mColumn(i + 3) * coefficient
                Next i
                For i = i To mRows
                    position = firstRow + i
                    mTable(position) = mTable(position) - mColumn(i) * coefficient
                Next i
                mCost(j) = mCost(j) - reduced * coefficient
            End If
        End If
        mTable(firstRow + leave) = coefficient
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
