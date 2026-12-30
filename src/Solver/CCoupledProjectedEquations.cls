VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledProjectedEquations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICoupledEquationSystem
Implements ICoupledEquationAcceptance

' ==========================================================================
' Исключает реакции и связи из читающей системы, добавляет все шесть силовых интегралов.
' Правая проекция задана в тензорной метрике. Левая сохраняет исходную евклидову сумму квадратов.
Private mOwner As CCoupledNewtonSolver, mSource As ICoupledEquationSystem
Private mRight() As Double, mLeft() As Double, mForces() As Double, mOrigin() As Double
Private mProjector() As Double
Private mWeakInput() As Long, mWeakInputCount() As Long ' Ненулевые слагаемые каждой слабой строки в исходном порядке.
Private mRightFirst() As Long, mRightLast() As Long ' Границы ненулевой части каждой колонки правой проекции.
Private mReaction As CCoupledNullSpace, mPhysical As Long, mGauges As Long, mFree As Long, mSize As Long
Private mColumns As Long, mForceTolerance As Double, mControlTolerance As Double
Private mReactionColumns() As Double
Private mAcceptanceRadius As Double, mLastAccepted As Boolean, mLastReady As Boolean
Private mLastCoordinates() As Double, mLastContext As Long, mLastRevision As Long
Private mKernel As CCoupledFlatAssemblyKernel, mReducedProjection() As Double

' Готовит постоянные проекции по строкам связей без обновления принятой материальной истории.
Friend Function Prepare(ByVal owner As CCoupledNewtonSolver, ByRef right() As Double, ByRef forces() As Double, _
        ByVal physical As Long, ByVal gauges As Long, ByVal forceTolerance As Double, ByVal controlTolerance As Double, _
        Optional ByVal kernel As CCoupledFlatAssemblyKernel = Nothing) As Boolean
    If owner Is Nothing Or physical <= gauges Or gauges < 1 Or forceTolerance <= 0# Or controlTolerance <= 0# Then _
        Err.Raise 5, "CCoupledProjectedEquations", "Для проекции нужны владелец, независимые координаты и положительные допуски."
    If UBound(right, 1) <> physical + gauges + 1 Or UBound(right, 2) <> physical - gauges + 1 Then _
        Err.Raise 5, "CCoupledProjectedEquations", "Размер правой проекции не совпадает с полной управляемой системой."
    Set mOwner = owner: Set mSource = owner
    mPhysical = physical: mGauges = gauges: mFree = physical - gauges: mSize = UBound(right, 1)
    mColumns = UBound(right, 2): mRight = right: mForces = forces
    mForceTolerance = forceTolerance: mControlTolerance = controlTolerance
    Set mKernel = kernel
    If Not mKernel Is Nothing Then
        If mKernel.ProjectionAvailable Then ReDim mReducedProjection(1 To mColumns, 1 To mSize)
    End If
    mLastReady = False: mAcceptanceRadius = 0#
    ReDim mOrigin(1 To mSize)
    Dim raw() As Double, matrix() As Double, coupling() As Double, constraints() As Double, rhs() As Double, correction() As Double
    Dim i As Long, j As Long, k As Long, value As Double
    ReDim mRightFirst(1 To mColumns), mRightLast(1 To mColumns)
    For j = 1 To mColumns
        mRightFirst(j) = mSize + 1
        For i = 1 To mSize
            If mRight(i, j) <> 0# Then
                If mRightLast(j) = 0 Then mRightFirst(j) = i
                mRightLast(j) = i
            End If
        Next i
    Next j
    If Not mOwner.TryReadHybridGaugeBlocks(mOrigin, physical, gauges, coupling, constraints, rhs) Then
        If Not mOwner.TryReadBranchLinearization(mOrigin, raw, matrix) Then Exit Function
        ReDim coupling(1 To gauges, 1 To physical), constraints(1 To gauges, 1 To physical), rhs(1 To gauges)
        For j = 1 To gauges
            rhs(j) = -raw(physical + j)
            For i = 1 To physical
                coupling(j, i) = matrix(physical + j, i)
                constraints(j, i) = matrix(i, physical + j)
            Next i
        Next j
    End If
    mReactionColumns = coupling
    Set mReaction = New CCoupledNullSpace
    If Not mReaction.Prepare(coupling, physical, gauges) Then Exit Function
    mReaction.CopyNullBasis mLeft
    ReDim mProjector(1 To physical, 1 To physical)
    For i = 1 To physical
        For j = i To physical ' Элементы симметричной пары имеют одинаковый порядок скалярного произведения.
            value = 0#
            For k = 1 To mFree: value = value + mLeft(k, i) * mLeft(k, j): Next k
            mProjector(i, j) = value: mProjector(j, i) = value
        Next j
    Next i
    ReDim mWeakInput(1 To physical, 1 To physical), mWeakInputCount(1 To physical)
    For j = 1 To physical
        For i = 1 To physical
            If mProjector(j, i) <> 0# Then
                mWeakInputCount(j) = mWeakInputCount(j) + 1
                mWeakInput(mWeakInputCount(j), j) = i
            End If
        Next i
    Next j
    Dim rightSpace As New CCoupledNullSpace
    If Not rightSpace.Prepare(constraints, physical, gauges) Then Exit Function
    rightSpace.SolveTranspose rhs, correction
    For i = 1 To physical: mOrigin(i) = correction(i): Next i
    Prepare = True
End Function

' Обновляет только столбец множителя после изменения его масштаба в нулевой поправке.
' Формирование каждой строки сохраняет порядок операций полного проектирования.
Friend Function TryRefreshAffineLoadColumn(ByRef matrix() As Double) As Boolean
    If mLastReady Or mAcceptanceRadius <> 0# Then Exit Function
    If mRightFirst(mColumns) <> mSize Or mRightLast(mColumns) <> mSize Then Exit Function
    If mRight(mSize, mColumns) <> 1# Then Exit Function
    Dim raw() As Double, controlSlope As Double, row As Long, i As Long, weight As Double
    If Not mOwner.TryReadHybridAffineLoadColumn(raw, controlSlope) Then Exit Function
    If UBound(raw) <> mPhysical Then Exit Function
    For i = 1 To mPhysical: raw(i) = 0# + raw(i) * mRight(mSize, mColumns): Next i
    For row = 1 To mPhysical
        matrix(mColumns, row) = 0#
        For i = 1 To mPhysical
            weight = mProjector(row, i)
            If weight <> 0# Then matrix(mColumns, row) = matrix(mColumns, row) + weight * raw(i) / mForceTolerance
        Next i
    Next row
    For row = 1 To 6
        matrix(mColumns, mPhysical + row) = 0#
        For i = 1 To mPhysical
            weight = mForces(i, row)
            If weight <> 0# Then matrix(mColumns, mPhysical + row) = matrix(mColumns, mPhysical + row) + weight * raw(i) / mForceTolerance
        Next i
    Next row
    matrix(mColumns, mPhysical + 7) = (0# + controlSlope * mRight(mSize, mColumns)) / mControlTolerance
    TryRefreshAffineLoadColumn = True
End Function

' Переводит независимые координаты в полное поле и при запросе восстанавливает четыре реакции из всех слабых строк.
Friend Function TryMap(ByRef coordinates() As Double, ByRef full() As Double, Optional ByVal reactions As Boolean = False) As Boolean
    full = mOrigin
    Dim i As Long, j As Long, value As Double
    For i = 1 To mSize
        value = full(i)
        For j = 1 To mColumns: value = value + mRight(i, j) * coordinates(j): Next j
        full(i) = value
    Next i
    If reactions Then
        Dim raw() As Double, unused() As Double, physical() As Double, coefficients() As Double
        If Not mSource.TryEvaluate(full, False, raw, unused) Then Exit Function
        ReDim physical(1 To mPhysical)
        For i = 1 To mPhysical: physical(i) = raw(i): Next i
        mReaction.FitColumns physical, coefficients
        For j = 1 To mGauges: full(mPhysical + j) = full(mPhysical + j) - coefficients(j): Next j
        If mAcceptanceRadius > 0# And mOwner.RecoverPostPeakReactions Then
            Dim tolerance As Double, extra() As Double
            If mOwner.ReadProjectedEquilibriumBounds(full, mAcceptanceRadius, tolerance) Then
                For i = 1 To mPhysical
                    For j = 1 To mGauges
                        physical(i) = physical(i) - mReactionColumns(j, i) * coefficients(j)
                    Next j
                Next i
                If TryFitReactionTolerance(physical, tolerance, extra) Then
                    For j = 1 To mGauges: full(mPhysical + j) = full(mPhysical + j) + extra(j): Next j
                End If
            End If
        End If
    End If
    TryMap = True
End Function

' Возвращает малую поправку исходного поля для точного выполнения постоянных кинематических связей.
Friend Sub CopyOrigin(ByRef origin() As Double)
    origin = mOrigin
End Sub





' Считает проектированные слабые уравнения, шесть интегральных невязок и материальную строку с точной производной.
' Сохраняет результат приёмки для вызывающего решателя, если тот использует проверку этой системы.
Friend Function TryEvaluate(ByRef coordinates() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef matrix() As Double, Optional ByVal cacheAcceptance As Boolean = True) As Boolean
    mLastReady = False
    Dim full() As Double, raw() As Double, tangent() As Double, rows As Long
    If Not TryMap(coordinates, full) Then Exit Function
    If withMatrix Then
        If Not mOwner.TryReadBranchLinearization(full, raw, tangent) Then Exit Function
    Else
        If Not mSource.TryEvaluate(full, False, raw, tangent) Then Exit Function
    End If
    rows = mPhysical + 7
    If Not TryProjectNative(raw, tangent, withMatrix, residual, matrix) Then
        ReDim residual(1 To rows)
        ProjectEquations raw, tangent, withMatrix, residual, matrix, rows
    End If
    If cacheAcceptance And mAcceptanceRadius > 0# Then
        Dim tolerance As Double
        mLastAccepted = mOwner.ReadProjectedEquilibriumBounds(full, mAcceptanceRadius, tolerance)
        If mLastAccepted Then
            mLastAccepted = (Abs(residual(rows)) <= 1#)
            If mLastAccepted Then mLastAccepted = ProjectedWeakWithinTolerance(residual, tolerance)
        End If
        mLastCoordinates = coordinates: mLastContext = mOwner.EquationContext: mLastRevision = mOwner.AcceptedRevision
        mLastReady = True
    End If
    TryEvaluate = True
End Function

' Проецирует текущую пробу. Читающему запросу касательная и рабочая матрица не нужны.
Private Function TryProjectNative(ByRef raw() As Double, ByRef tangent() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef matrix() As Double) As Boolean
    If mKernel Is Nothing Then Exit Function
    If Not mKernel.ProjectionAvailable Then Exit Function
    ReDim residual(1 To mPhysical + 7)
    Dim tangentPointer As LongPtr, matrixPointer As LongPtr, scratchPointer As LongPtr, scratchLength As Long
    If withMatrix Then
        ReDim matrix(1 To mColumns, 1 To mPhysical + 7)
        tangentPointer = VarPtr(tangent(1, 1)): matrixPointer = VarPtr(matrix(1, 1))
        scratchPointer = VarPtr(mReducedProjection(1, 1)): scratchLength = mColumns * mSize
    End If
    TryProjectNative = mKernel.TryProject(mPhysical, mSize, mColumns, withMatrix, mForceTolerance, mControlTolerance, _
        VarPtr(raw(1)), tangentPointer, VarPtr(mRight(1, 1)), VarPtr(mRightFirst(1)), VarPtr(mRightLast(1)), _
        VarPtr(mProjector(1, 1)), VarPtr(mForces(1, 1)), VarPtr(residual(1)), matrixPointer, scratchPointer, scratchLength)
End Function

' Использует исходный порядок слагаемых VBA при расчёте без машинной проекции.
Private Sub ProjectEquations(ByRef raw() As Double, ByRef tangent() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef matrix() As Double, ByVal rows As Long)
    Dim i As Long, j As Long, row As Long, weight As Double
    For row = 1 To mPhysical
        For i = 1 To mPhysical: residual(row) = residual(row) + mProjector(row, i) * raw(i) / mForceTolerance: Next i
    Next row
    For row = 1 To 6
        For i = 1 To mPhysical: residual(mPhysical + row) = residual(mPhysical + row) + mForces(i, row) * raw(i) / mForceTolerance: Next i
    Next row
    residual(rows) = raw(mSize) / mControlTolerance
    If withMatrix Then
        Dim reduced() As Double
        ReDim reduced(1 To mColumns, 1 To mSize), matrix(1 To mColumns, 1 To rows)
        ' Связи уже исключены правым базисом. Для вывода нужны физические строки и строка управления.
        For i = 1 To mPhysical: ProjectRightRow tangent, i, reduced: Next i
        ProjectRightRow tangent, mSize, reduced
        ProjectWeakMatrix reduced, matrix
        For row = 1 To 6
            For i = 1 To mPhysical
                weight = mForces(i, row)
                If weight <> 0# Then
                    For j = 1 To mColumns: matrix(j, mPhysical + row) = matrix(j, mPhysical + row) + weight * reduced(j, i) / mForceTolerance: Next j
                End If
            Next i
        Next row
        For j = 1 To mColumns: matrix(j, rows) = reduced(j, mSize) / mControlTolerance: Next j
    End If
End Sub

' Считает одну нужную строку правой проекции с прежним порядком слагаемых.
Private Sub ProjectRightRow(ByRef tangent() As Double, ByVal row As Long, ByRef reduced() As Double)
    Dim j As Long, degree As Long, value As Double
    For j = 1 To mColumns
        value = 0#
        For degree = mRightFirst(j) To mRightLast(j)
            value = value + tangent(degree, row) * mRight(degree, j)
        Next degree
        reduced(j, row) = value
    Next j
End Sub

' Считает физические слабые строки по подготовленным ненулевым весам без перестановки слагаемых.
Private Sub ProjectWeakMatrix(ByRef reduced() As Double, ByRef matrix() As Double)
    Dim row As Long, position As Long, i As Long, j As Long, weight As Double
    For row = 1 To mPhysical
        For position = 1 To mWeakInputCount(row)
            i = mWeakInput(position, row): weight = mProjector(row, i)
            For j = 1 To mColumns: matrix(j, row) = matrix(j, row) + weight * reduced(j, i) / mForceTolerance: Next j
        Next position
    Next row
End Sub

' Сверяет слабые строки после ортогонального исключения реакций.
' Когда максимум строк превышает допуск, проверяет допустимые реакции в исходной норме равновесия.
Friend Function ProjectedWeakWithinTolerance(ByRef residual() As Double, ByVal tolerance As Double) As Boolean
    Dim row As Long, maximum As Double
    For row = 1 To mPhysical: maximum = GeomMax(maximum, Abs(residual(row)) * mForceTolerance): Next row
    If maximum <= tolerance Then
        ProjectedWeakWithinTolerance = True
        Exit Function
    End If
    If Not mOwner.RecoverPostPeakReactions Then Exit Function
    Dim weak() As Double, extra() As Double
    ReDim weak(1 To mPhysical)
    For row = 1 To mPhysical: weak(row) = residual(row) * mForceTolerance: Next row
    ProjectedWeakWithinTolerance = TryFitReactionTolerance(weak, tolerance, extra)
End Function

' Передаёт те же полные строки через общий численный интерфейс без дополнительной проекции.
Private Function ICoupledEquationSystem_TryEvaluate(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    ICoupledEquationSystem_TryEvaluate = TryEvaluate(coordinates, withJacobian, residual, jacobian)
End Function

' Ограничивает раннюю приёмку тем же физическим радиусом, который проверяет владелец поправки.
Friend Sub LimitAcceptanceRadius(ByVal radius As Double)
    If Not IsFiniteDouble(radius) Or radius <= 0# Then Err.Raise 5, "CCoupledProjectedEquations", "Радиус приёмки должен быть положительным и конечным."
    mAcceptanceRadius = radius: mLastReady = False
End Sub

' Проверяет только последнюю точную пробу: полную слабую невязку, шесть фактических усилий, связи, фазу и радиус.
' Материальные ограничения проверяет владелец продолжения после решения равновесия.
Private Function ICoupledEquationAcceptance_IsConverged(ByRef coordinates() As Double) As Boolean
    If Not mLastReady Or Not mLastAccepted Then Exit Function
    If Not mOwner.MatchesEquationContext(mLastContext, mLastRevision) Or mOwner.WallTimeExpired Then Exit Function
    If LBound(coordinates) <> LBound(mLastCoordinates) Or UBound(coordinates) <> UBound(mLastCoordinates) Then Exit Function
    Dim i As Long
    For i = LBound(coordinates) To UBound(coordinates)
        If coordinates(i) <> mLastCoordinates(i) Then Exit Function
    Next i
    ICoupledEquationAcceptance_IsConverged = True
End Function



' Копирует ортонормированные независимые слабые строки без изменения подготовленного контекста.
Friend Sub CopyLeft(ByRef basis() As Double)
    basis = mLeft
End Sub


' Читает скалярную строку в том же правом базисе, не пересчитывая остальные материальные точки.
Friend Function TryReadFieldConstraint(ByRef coordinates() As Double, ByVal withGradient As Boolean, _
        ByRef value As Double, ByRef gradient() As Double) As Boolean
    Dim full() As Double, row() As Double, raw As Double, i As Long, j As Long
    If Not TryMap(coordinates, full) Then Exit Function
    If Not mOwner.TryReadFieldConstraint(full, withGradient, raw, row) Then Exit Function
    value = raw / mControlTolerance
    If withGradient Then
        ReDim gradient(1 To mColumns)
        For j = 1 To mColumns
            For i = 1 To mSize: gradient(j) = gradient(j) + row(i) * mRight(i, j) / mControlTolerance: Next i
        Next j
    Else
        Erase gradient
    End If
    TryReadFieldConstraint = True
End Function

' Строит строку линейной фазы с тем же порядком проецирования, что и полная касательная.
Friend Function TryReadLinearPhase(ByRef coordinates() As Double, ByRef value As Double, _
        ByRef gradient() As Double, ByRef mechanicalRows As Long) As Boolean
    If mOwner.WallTimeExpired Then Exit Function
    Dim full() As Double, row() As Double, raw As Double, j As Long, degree As Long, projected As Double
    If Not TryMap(coordinates, full) Then Exit Function
    If Not mOwner.TryReadLinearPhase(full, raw, row) Then Exit Function
    ReDim gradient(1 To mColumns)
    For j = 1 To mColumns
        projected = 0#
        For degree = mRightFirst(j) To mRightLast(j)
            projected = projected + row(degree) * mRight(degree, j)
        Next degree
        gradient(j) = projected
        gradient(j) = gradient(j) / mControlTolerance
    Next j
    value = raw / mControlTolerance
    mechanicalRows = mPhysical + 6
    TryReadLinearPhase = True
End Function

' Подбирает реакции по наибольшей слабой невязке при неизменных деформациях и усилиях.
Private Function TryFitReactionTolerance(ByRef weak() As Double, ByVal tolerance As Double, ByRef extra() As Double) As Boolean
    Dim i As Long, j As Long, maximum As Double
    For i = 1 To mPhysical: maximum = GeomMax(maximum, Abs(weak(i))): Next i
    If maximum <= tolerance Or tolerance <= 0# Or mOwner.WallTimeExpired Then Exit Function
    Dim widths() As Double, optimum As Double, value As Double, actual As Double
    Dim optimizer As New CCoupledMinimaxStep
    ReDim widths(1 To mGauges)
    For j = 1 To mGauges: widths(j) = -1#: Next j
    If Not optimizer.TryMinimize(mReactionColumns, weak, widths, extra, optimum) Then Exit Function
    For i = 1 To mPhysical
        value = weak(i)
        For j = 1 To mGauges: value = value + mReactionColumns(j, i) * extra(j): Next j
        actual = GeomMax(actual, Abs(value))
    Next i
    TryFitReactionTolerance = (actual <= tolerance And Not mOwner.WallTimeExpired)
End Function
