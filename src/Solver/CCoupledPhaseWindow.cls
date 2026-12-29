VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledPhaseWindow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Ограничивает продвижение поля вдоль фазы. Нагрузка и реакции связей в метрику не входят.
' Силовые строки сохраняются, равенство одной фиксированной фазе заменяется диапазоном и конусом.
Private Const GEOMETRY_ROUNDOFF As Double = 0.0000000001
Private mOwner As CCoupledNewtonSolver, mEquations As CCoupledProjectedEquations
Private mMinimum As Double, mMaximum As Double, mForceTolerance As Double
Private mPhysical() As Double, mForward() As Double, mBackward() As Double, mForwardSquare As Double
Private mSeed() As Double, mSeedAdvance As Double, mCoordinateCount As Long
Private mContext As Long, mRevision As Long, mReady As Boolean
Private mLastPoint() As Double, mLastReady As Boolean, mMechanicalNorm As Double
Private mLastMechanicalResidual() As Double
Private mPureLoadCoordinate As Boolean
Private mPreparedLoadSlope() As Double, mPreparedLoadSlopeReady As Boolean

' Подготавливает фазовый диапазон в том же базисе, что и проектированные уравнения.
Friend Function Prepare(ByVal owner As CCoupledNewtonSolver, ByVal equations As CCoupledProjectedEquations, _
        ByRef seed() As Double, ByRef right() As Double, ByVal minimum As Double, ByVal maximum As Double, _
        ByVal forceTolerance As Double) As Boolean
    If owner Is Nothing Or equations Is Nothing Then _
        Err.Raise 5, "CCoupledPhaseWindow", "Для фазового окна нужны подготовленные уравнения."
    If Not IsFiniteDouble(minimum) Or Not IsFiniteDouble(maximum) Or Not IsFiniteDouble(forceTolerance) Then _
        Err.Raise 5, "CCoupledPhaseWindow", "Границы фазового окна и допуск сил должны быть конечными."
    If minimum <= 0# Or maximum < minimum Or forceTolerance <= 0# Then _
        Err.Raise 5, "CCoupledPhaseWindow", "Неверные границы фазового окна или допуск сил."
    mReady = False: mLastReady = False: mForwardSquare = 0#: mPreparedLoadSlopeReady = False
    Set mOwner = owner: Set mEquations = equations
    mMinimum = minimum: mMaximum = maximum: mForceTolerance = forceTolerance
    mContext = mOwner.EquationContext: mRevision = mOwner.AcceptedRevision
    mSeed = seed: mCoordinateCount = UBound(seed)
    mOwner.CopyPhaseWindowProjection right, mPhysical, mForward
    ' У повторной проверки меняется только нормированная координата нагрузки, если её строка и столбец отделены.
    Dim lastRow As Long, i As Long
    lastRow = UBound(right, 1)
    mPureLoadCoordinate = (right(lastRow, mCoordinateCount) = 1#)
    For i = 1 To lastRow - 1
        If right(i, mCoordinateCount) <> 0# Then mPureLoadCoordinate = False: Exit For
    Next i
    For i = 1 To mCoordinateCount - 1
        If right(lastRow, i) <> 0# Then mPureLoadCoordinate = False: Exit For
    Next i
    ReDim mBackward(1 To UBound(mForward))
    Dim j As Long, length As Double, dual() As Double
    For j = 1 To UBound(mForward)
        mForwardSquare = mForwardSquare + mForward(j) ^ 2
        mBackward(j) = -mForward(j)
    Next j
    If mForwardSquare <= 0# Then Exit Function
    If Not mOwner.TryReadPhaseWindowMotion(mEquations, mSeed, mSeedAdvance, length, dual) Then Exit Function
    mReady = True
    Prepare = Contains(mSeed)
    mReady = Prepare
End Function

' Сохраняет аффинную производную механических строк после нормирования множителя нагрузки.
Friend Sub RememberWindowLoadSlope(ByRef jacobian() As Double)
    If Not mReady Or Not mPureLoadCoordinate Then Exit Sub
    If UBound(jacobian, 1) <> mCoordinateCount Then _
        Err.Raise 5, "CCoupledPhaseWindow", "Размер касательной не совпадает с координатами фазового окна."
    Dim rows As Long, row As Long
    rows = UBound(jacobian, 2) - 1 ' Строка фазового условия не входит в механический минимакс.
    ReDim mPreparedLoadSlope(1 To rows)
    For row = 1 To rows: mPreparedLoadSlope(row) = jacobian(mCoordinateCount, row): Next row
    mPreparedLoadSlopeReady = True
End Sub

' Возвращает подготовленный столбец только в том же контексте принятой истории и масштаба нагрузки.
Friend Function TryCopyWindowLoadSlope(ByRef slope() As Double) As Boolean
    If Not mPreparedLoadSlopeReady Then Exit Function
    If Not mOwner.MatchesEquationContext(mContext, mRevision) Then Exit Function
    slope = mPreparedLoadSlope
    TryCopyWindowLoadSlope = True
End Function

' Проверяет фактическое движение и окно на том же контексте принятой истории.
Friend Function Contains(ByRef coordinates() As Double) As Boolean
    Dim advance As Double, length As Double, dual() As Double, roundoff As Double
    If Not ReadMotion(coordinates, advance, length, dual) Then Exit Function
    roundoff = GEOMETRY_ROUNDOFF * mMaximum
    Contains = (advance >= mMinimum - roundoff And advance <= mMaximum + roundoff And _
        length > 0# And advance + roundoff >= 0.5 * length)
End Function

' Возвращает резервный прогноз в допустимый конус вдоль отрезка к его оси.
Friend Function TryProject(ByRef coordinates() As Double) As Boolean
    Dim advance As Double, length As Double, dual() As Double, offset As Double, target As Double, j As Long
    If Not ReadMotion(coordinates, advance, length, dual) Then Exit Function
    target = GeomMin(mMaximum, GeomMax(mMinimum, advance))
    offset = (target - advance) / mForwardSquare
    For j = 1 To UBound(mForward): coordinates(j) = coordinates(j) + offset * mForward(j): Next j
    If Contains(coordinates) Then
        TryProject = True: Exit Function
    End If
    Dim center() As Double, projected() As Double, lower As Double, upper As Double, fraction As Double, step As Long
    center = mSeed: center(mCoordinateCount) = coordinates(mCoordinateCount)
    offset = (target - mSeedAdvance) / mForwardSquare
    For j = 1 To UBound(mForward): center(j) = center(j) + offset * mForward(j): Next j
    If Not Contains(center) Then Exit Function
    projected = center: upper = 1#
    For step = 1 To 12
        fraction = 0.5 * (lower + upper)
        For j = 1 To UBound(mForward): projected(j) = center(j) + fraction * (coordinates(j) - center(j)): Next j
        If Contains(projected) Then
            lower = fraction
        Else
            upper = fraction
        End If
    Next step
    For j = 1 To UBound(mForward): coordinates(j) = center(j) + lower * (coordinates(j) - center(j)): Next j
    TryProject = Contains(coordinates)
End Function

' Возвращает все силовые невязки и их касательную без строки фиксированной фазы.
Friend Function TryEvaluate(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    mLastReady = False
    If Not Contains(coordinates) Then Exit Function
    ' У окна собственная приёмка по механическим строкам, геометрии и исходным усилиям.
    If Not mEquations.TryEvaluate(coordinates, withJacobian, residual, jacobian, cacheAcceptance:=False) Then Exit Function
    Dim i As Long, rows As Long
    rows = UBound(residual) - 1
    ReDim Preserve residual(1 To rows)
    If withJacobian Then ReDim Preserve jacobian(1 To mCoordinateCount, 1 To rows)
    mMechanicalNorm = 0#
    For i = 1 To rows: mMechanicalNorm = GeomMax(mMechanicalNorm, Abs(residual(i))): Next i
    If mOwner.RecoverPostPeakReactions Then mLastMechanicalResidual = residual
    mLastPoint = coordinates: mLastReady = True
    TryEvaluate = True
End Function

' Отбрасывает восстановленную нагрузку, если неизменное поле уже не проходит проверку шести усилий.
' Когда меняется поле, этот отсев не применяется. Положительное решение требует повторной полной проверки.
Friend Function ResultantsExcludeConvergence(ByRef coordinates() As Double) As Boolean
    If Not mPureLoadCoordinate Or Not mLastReady Then Exit Function
    If Not mOwner.MatchesEquationContext(mContext, mRevision) Then Exit Function
    Dim i As Long
    For i = 1 To mCoordinateCount - 1
        If coordinates(i) <> mLastPoint(i) Then Exit Function
    Next i
    ResultantsExcludeConvergence = Not mOwner.CanBalanceLastResultants(coordinates(mCoordinateCount))
End Function

' Сверяет фактические допуски сил при восстановленной нагрузке по последней точной пробе.
Friend Function IsConverged(ByRef coordinates() As Double) As Boolean
    If Not mLastReady Then Exit Function
    If Not mOwner.MatchesEquationContext(mContext, mRevision) Then Exit Function
    Dim i As Long, full() As Double, tolerance As Double
    For i = 1 To mCoordinateCount
        If coordinates(i) <> mLastPoint(i) Then Exit Function
    Next i
    If Not mEquations.TryMap(coordinates, full) Then Exit Function
    If Not mOwner.ReadProjectedEquilibriumBounds(full, 2# * mMaximum, tolerance) Then Exit Function
    IsConverged = (mMechanicalNorm * mForceTolerance <= tolerance)
    If Not IsConverged And mOwner.RecoverPostPeakReactions Then _
        IsConverged = mEquations.ProjectedWeakWithinTolerance(mLastMechanicalResidual, tolerance)
End Function

' Строит опоры обеих границ окна и конуса в масштабе линейной поправки без координаты нагрузки.
Friend Function TryLinearize(ByRef coordinates() As Double, ByRef widths() As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByRef count As Long, _
        Optional ByVal fixedPhaseEliminated As Boolean = False) As Boolean
    Dim advance As Double, length As Double, dual() As Double, cone() As Double
    If Not ReadMotion(coordinates, advance, length, dual) Or length <= 0# Then Exit Function
    ReDim planes(1 To UBound(widths), 1 To 3), bounds(1 To 3)
    count = 0
    If Not fixedPhaseEliminated Then
        AppendPlane mForward, widths, mMaximum - advance, planes, bounds, count
        AppendPlane mBackward, widths, advance - mMinimum, planes, bounds, count
    End If
    ConeDerivative dual, length, cone
    AppendPlane cone, widths, advance - 0.5 * length, planes, bounds, count
    TryLinearize = True
End Function

' Возвращает нормаль точной фазы в независимых координатах поля.
Friend Sub CopyFixedPhaseNormal(ByRef normal() As Double)
    If Not mReady Or mMaximum <> mMinimum Or Not mPureLoadCoordinate Then _
        Err.Raise 5, "CCoupledPhaseWindow", "Точная фазовая координата не подготовлена."
    normal = mForward
End Sub

' Читает дополнительную опору конуса на пробе, вышедшей за границу направления.
Friend Function TryReadConeCut(ByRef coordinates() As Double, ByRef plane() As Double, ByRef excess As Double) As Boolean
    Dim advance As Double, length As Double, dual() As Double
    If Not ReadMotion(coordinates, advance, length, dual) Then Exit Function
    excess = 0.5 * length - advance
    If excess > 0# And length > 0# Then ConeDerivative dual, length, plane
    TryReadConeCut = True
End Function

' Читает геометрию в текущем численном контексте той же принятой ревизии.
Private Function ReadMotion(ByRef coordinates() As Double, ByRef advance As Double, ByRef length As Double, _
        ByRef dual() As Double) As Boolean
    If Not mReady Then Exit Function
    If Not mOwner.MatchesEquationContext(mContext, mRevision) Then Exit Function
    ReadMotion = mOwner.TryReadPhaseWindowMotion(mEquations, coordinates, advance, length, dual)
End Function

' Пропускает плоскость вне доверительного интервала и нормирует остальные строки.
Private Sub AppendPlane(ByRef normal() As Double, ByRef widths() As Double, ByVal gap As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByRef count As Long)
    Dim i As Long, rowScale As Double, reach As Double
    For i = 1 To UBound(normal)
        rowScale = GeomMax(rowScale, Abs(normal(i)))
        reach = reach + Abs(normal(i)) * widths(i)
    Next i
    If rowScale <= 0# Or reach < gap Then Exit Sub
    count = count + 1
    For i = 1 To UBound(normal): planes(i, count) = normal(i) / rowScale: Next i
    bounds(count) = GeomMax(0#, gap / rowScale)
End Sub

' Производная функции конуса в физической тензорной метрике.
Private Sub ConeDerivative(ByRef dual() As Double, ByVal length As Double, ByRef cone() As Double)
    Dim j As Long, degree As Long, rate As Double
    ReDim cone(1 To UBound(mForward))
    For j = 1 To UBound(mForward)
        rate = 0#
        For degree = 1 To UBound(mPhysical, 1): rate = rate + dual(degree) * mPhysical(degree, j): Next degree
        cone(j) = 0.5 * rate / length - mForward(j)
    Next j
End Sub
