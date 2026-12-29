VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledPhaseSQP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Снижает максимум механических невязок методом последовательной квадратичной оптимизации.
' Тензорная плоскость исключена из координат. Окончательная проверка принадлежит исходному оператору.
Private Const RADIUS_WEIGHT As Double = 50#
Private Const MAX_LINE_PROBES As Long = 12
Private mExact As CCoupledReducedEquations, mEquations As ICoupledEquationSystem, mAcceptance As ICoupledEquationAcceptance
Private mColumns As Long, mWidth As Double, mLoadScale As Double
Private mOrigin() As Double, mFieldColumns() As Double
Private mReads As Long, mMatrices As Long, mSubproblems As Long, mQPFailures As Long
Private mStartingUse As Double, mBestUse As Double, mLastQP As Double
Private mOutside As Long, mRejectedBalance As Long
Private mRadiusAttempts As Long
Private mCenter() As Double, mDiskRadius As Double, mSmallestOvershoot As Double
Private mRestorations As Long
Private mAugmentedRetries As Long, mAugmentedRecoveries As Long, mInexactDirections As Long

Friend Function TrySolve(ByVal exact As CCoupledReducedEquations, ByRef initial() As Double, _
        ByVal share As Double, ByVal lambdaScale As Double, ByVal budget As CCoupledWallBudget, _
        ByRef answer() As Double) As Boolean
    If share <= 0# Or lambdaScale <= 0# Then Exit Function
    Set mExact = exact: Set mEquations = exact: Set mAcceptance = exact
    mColumns = UBound(initial): mWidth = share: mLoadScale = lambdaScale
    PrepareFieldColumns
    PrepareDisk
    Dim x() As Double, trial() As Double, initialResidual() As Double, unused() As Double
    Dim limits() As Double, afterLimits() As Double, jacobian() As Double, afterMatrix() As Double
    Dim gradient() As Double, model() As Double, identity() As Double, correction() As Double, dual() As Double, penalty() As Double
    Dim variables As Long, rows As Long, i As Long, turn As Long, probe As Long
    Dim span As Double, measured As Double, violation As Double, score As Double, slope As Double, fraction As Double
    Dim moved As Boolean, qp As New CCoupledQuadraticProgram, restorationLevel As Long
    Dim quadraticSolved As Boolean, directionTolerance As Double
    Dim trialSlope As Double
    variables = mColumns + 1
    ReDim x(1 To variables), gradient(1 To variables), identity(1 To variables, 1 To variables)
    For i = 1 To mColumns - 1: x(i) = initial(i) * mWidth: Next i
    x(mColumns) = initial(mColumns) * mLoadScale
    gradient(variables) = 1#
    If Not mEquations.TryEvaluate(initial, False, initialResidual, unused) Then Exit Function
    x(variables) = Maximum(initialResidual): mStartingUse = x(variables): mBestUse = mStartingUse
    rows = 2 * UBound(initialResidual) + 2
    ReDim penalty(1 To rows)
    For i = 1 To variables: identity(i, i) = 1#: Next i
    identity(variables, variables) = 0#
    model = identity
    For turn = 1 To 96
        If budget.IsExpired Then Exit Function
        If Not Evaluate(x, True, limits, jacobian, span, measured) Then Exit Function
        If IsAccepted(x, span, measured, answer) Then TrySolve = True: Exit Function
        mSubproblems = mSubproblems + 1
        directionTolerance = GeomMax(0.00000005, 0.000005 * GeomMin(1#, measured ^ 2))
        quadraticSolved = qp.TrySolve(model, gradient, jacobian, limits, budget, correction, dual, fastNormal:=True, _
                                      directionTolerance:=directionTolerance)
        If Not quadraticSolved And Not budget.IsExpired Then
            ' Повтор решает ту же подзадачу без исключения переменных и с тем же критерием невязки.
            mAugmentedRetries = mAugmentedRetries + 1
            quadraticSolved = qp.TrySolve(model, gradient, jacobian, limits, budget, correction, dual, startAugmented:=True)
            If quadraticSolved Then mAugmentedRecoveries = mAugmentedRecoveries + 1
        End If
        If Not quadraticSolved Then
            mQPFailures = mQPFailures + 1: mLastQP = qp.ErrorUse: Exit Function
        End If
        mLastQP = qp.ErrorUse
        If mLastQP > 0.00000005 Then mInexactDirections = mInexactDirections + 1
        For i = 1 To rows: penalty(i) = GeomMax(dual(i), 0.5 * (penalty(i) + dual(i))): Next i
        violation = ConstraintPenalty(limits, penalty)
        score = x(variables) + violation: slope = correction(variables) - violation
        If slope >= 0# Then
            If Not RestoreQuadraticModel(identity, model, penalty, restorationLevel) Then Exit Function
        Else
            fraction = 1#: moved = False
            For probe = 1 To MAX_LINE_PROBES
                If budget.IsExpired Then Exit Function
                trial = x
                For i = 1 To variables: trial(i) = trial(i) + fraction * correction(i): Next i
                If Evaluate(trial, False, afterLimits, unused, span, measured) Then
                    If IsAccepted(trial, span, measured, answer) Then TrySolve = True: Exit Function
                    trialSlope = fraction * slope
                    If trialSlope < 0# And trial(variables) + ConstraintPenalty(afterLimits, penalty) <= score + 0.1 * trialSlope Then
                        If Not Evaluate(trial, True, afterLimits, afterMatrix, span, measured) Then Exit Function
                        UpdateCurvature model, jacobian, afterMatrix, dual, correction, fraction
                        x = trial: moved = True
                        restorationLevel = 0
                        Exit For
                    End If
                End If
                fraction = fraction * 0.5
            Next probe
            If Not moved Then
                If Not RestoreQuadraticModel(identity, model, penalty, restorationLevel) Then Exit Function
            End If
        End If
    Next turn
End Function

' После отказа поиска шага отбрасывает накопленную кривизну и веса. Пробу уменьшает квадратичный штраф.
Private Function RestoreQuadraticModel(ByRef identity() As Double, ByRef model() As Double, _
        ByRef penalty() As Double, ByRef level As Long) As Boolean
    level = level + 1
    If level > 4 Then Exit Function
    Dim i As Long, damping As Double
    damping = 4# ^ level: model = identity
    For i = 1 To UBound(model): model(i, i) = model(i, i) * damping: Next i
    For i = 1 To UBound(penalty): penalty(i) = 0#: Next i
    mRestorations = mRestorations + 1
    RestoreQuadraticModel = True
End Function

' Получает линейное отображение из точной плоскости в нормированное тензорное поле.
Private Sub PrepareFieldColumns()
    Dim reduced() As Double, full() As Double, i As Long, j As Long
    ReDim reduced(1 To mColumns)
    mExact.Unpack reduced, mOrigin
    ReDim mFieldColumns(1 To mColumns, 1 To mColumns - 1)
    For j = 1 To mColumns - 1
        reduced(j) = 1#
        mExact.Unpack reduced, full
        For i = 1 To mColumns: mFieldColumns(i, j) = full(i) - mOrigin(i): Next i
        reduced(j) = 0#
    Next j
    For i = 1 To mColumns: mOrigin(i) = mOrigin(i) * mWidth: Next i
End Sub

' Сфера пересекает точную плоскость по диску. Его центр — проекция принятой опоры на плоскость.
Private Sub PrepareDisk()
    Dim i As Long, j As Long, minPoint() As Double, distance As Double
    ReDim mCenter(1 To mColumns - 1)
    minPoint = mOrigin
    For j = 1 To mColumns - 1
        For i = 1 To mColumns: mCenter(j) = mCenter(j) - mOrigin(i) * mFieldColumns(i, j): Next i
        For i = 1 To mColumns: minPoint(i) = minPoint(i) + mCenter(j) * mFieldColumns(i, j): Next i
    Next j
    For i = 1 To mColumns: distance = distance + minPoint(i) ^ 2: Next i
    mDiskRadius = Sqr(GeomMax(0#, (2# * mWidth * (1# - 0.0000000001)) ^ 2 - distance))
    mSmallestOvershoot = 1E+20
End Sub

Private Sub Unpack(ByRef coordinates() As Double, ByRef reduced() As Double)
    Dim i As Long
    ReDim reduced(1 To mColumns)
    For i = 1 To mColumns - 1: reduced(i) = coordinates(i) / mWidth: Next i
    reduced(mColumns) = coordinates(mColumns) / mLoadScale
End Sub

Private Function Evaluate(ByRef coordinates() As Double, ByVal withMatrix As Boolean, ByRef limits() As Double, _
        ByRef jacobian() As Double, ByRef span As Double, ByRef worst As Double) As Boolean
    Dim reduced() As Double, residual() As Double, matrix() As Double, field() As Double
    Dim i As Long, j As Long, rows As Long, variables As Long, cap As Double, value As Double, coordinateScale As Double
    Unpack coordinates, reduced
    mReads = mReads + 1
    If Not mEquations.TryEvaluate(reduced, withMatrix, residual, matrix) Then Exit Function
    rows = UBound(residual): variables = mColumns + 1: cap = coordinates(variables)
    worst = Maximum(residual): mBestUse = GeomMin(mBestUse, worst)
    field = mOrigin: span = 0#
    For i = 1 To mColumns
        For j = 1 To mColumns - 1: field(i) = field(i) + mFieldColumns(i, j) * coordinates(j): Next j
        span = span + field(i) * field(i)
    Next i
    span = Sqr(span)
    ReDim limits(1 To 2 * rows + 2)
    For i = 1 To rows
        limits(i) = cap - residual(i): limits(i + rows) = cap + residual(i)
    Next i
    limits(2 * rows + 1) = RADIUS_WEIGHT * (2# * mWidth - span): limits(2 * rows + 2) = cap
    If withMatrix Then
        mMatrices = mMatrices + 1
        ReDim jacobian(1 To variables, 1 To 2 * rows + 2)
        For j = 1 To mColumns
            coordinateScale = mWidth: If j = mColumns Then coordinateScale = mLoadScale
            For i = 1 To rows
                jacobian(j, i) = matrix(j, i) / coordinateScale: jacobian(j, i + rows) = -jacobian(j, i)
            Next i
        Next j
        For i = 1 To 2 * rows: jacobian(variables, i) = -1#: Next i
        If span > 0# Then
            For j = 1 To mColumns - 1
                value = 0#
                For i = 1 To mColumns: value = value + field(i) * mFieldColumns(i, j): Next i
                jacobian(j, 2 * rows + 1) = RADIUS_WEIGHT * value / span
            Next j
        End If
        jacobian(variables, 2 * rows + 2) = -1#
    End If
    Evaluate = True
End Function

' Использует исходную физическую проверку после геометрического отсева прогноза.
Private Function IsAccepted(ByRef point() As Double, ByVal span As Double, ByVal worst As Double, _
        ByRef result() As Double) As Boolean
    If worst > 1.10 Then Exit Function
    If span > 2# * mWidth Then
        mOutside = mOutside + 1
        IsAccepted = TryRadiusRepair(point, span, result)
        Exit Function
    End If
    Dim reduced() As Double: Unpack point, reduced
    If Not mAcceptance.IsConverged(reduced) Then mRejectedBalance = mRejectedBalance + 1: Exit Function
    result = reduced: IsAccepted = True
End Function

' Убирает выход из радиуса внутри той же плоскости и заново вычисляет исходный отклик.
Private Function TryRadiusRepair(ByRef source() As Double, ByVal span As Double, ByRef result() As Double) As Boolean
    Dim overshoot As Double: overshoot = span / (2# * mWidth) - 1#
    If overshoot >= mSmallestOvershoot Or mDiskRadius <= 0# Or mRadiusAttempts >= 8 Then Exit Function
    mSmallestOvershoot = overshoot: mRadiusAttempts = mRadiusAttempts + 1
    Dim corrected() As Double
    Dim limits() As Double, unused() As Double, measured As Double, newSpan As Double
    corrected = source
    If Not ProjectOntoDisk(corrected) Then Exit Function
    If Not Evaluate(corrected, False, limits, unused, newSpan, measured) Then Exit Function
    If newSpan > 2# * mWidth Or measured > 1.10 Then Exit Function
    Dim reduced() As Double: Unpack corrected, reduced
    If Not mAcceptance.IsConverged(reduced) Then Exit Function
    result = reduced: TryRadiusRepair = True
End Function

' Проецирует только касательную часть поля. Множитель нагрузки и координата эпиграфа сохраняются.
Private Function ProjectOntoDisk(ByRef point() As Double) As Boolean
    If mDiskRadius <= 0# Then Exit Function
    Dim length As Double, i As Long, factor As Double
    For i = 1 To mColumns - 1: length = length + (point(i) - mCenter(i)) ^ 2: Next i
    If length <= mDiskRadius ^ 2 Then Exit Function
    factor = mDiskRadius / Sqr(length)
    For i = 1 To mColumns - 1: point(i) = mCenter(i) + factor * (point(i) - mCenter(i)): Next i
    ProjectOntoDisk = True
End Function

' Обновляет кривизну по разности градиентов лагранжиана с теми же множителями.
Private Sub UpdateCurvature(ByRef matrix() As Double, ByRef before() As Double, ByRef after() As Double, ByRef dual() As Double, _
        ByRef correction() As Double, ByVal fraction As Double)
    Dim size As Long, i As Long, j As Long, row As Long, h() As Double, change() As Double, movement() As Double
    Dim curvature As Double, updated As Double, damping As Double
    size = UBound(correction) - 1
    ReDim h(1 To size), change(1 To size), movement(1 To size)
    For i = 1 To size: movement(i) = correction(i) * fraction: Next i
    For i = 1 To size
        For j = 1 To size: h(i) = h(i) + matrix(i, j) * movement(j): Next j
        For row = 1 To UBound(dual): change(i) = change(i) + (after(i, row) - before(i, row)) * dual(row): Next row
        curvature = curvature + movement(i) * h(i): updated = updated + movement(i) * change(i)
    Next i
    If curvature <= 0.00000000000001 Then Exit Sub
    If updated < 0.2 * curvature Then
        damping = 0.8 * curvature / (curvature - updated)
        updated = 0#
        For i = 1 To size
            change(i) = damping * change(i) + (1# - damping) * h(i)
            updated = updated + movement(i) * change(i)
        Next i
    End If
    If updated <= 0# Then Exit Sub
    For i = 1 To size
        For j = 1 To size
            matrix(i, j) = matrix(i, j) + change(i) * change(j) / updated - h(i) * h(j) / curvature
        Next j
    Next i
End Sub

Private Function ConstraintPenalty(ByRef limits() As Double, ByRef weights() As Double) As Double
    Dim i As Long
    For i = 1 To UBound(limits): ConstraintPenalty = ConstraintPenalty + weights(i) * GeomMax(0#, -limits(i)): Next i
End Function

Private Function Maximum(ByRef residual() As Double) As Double
    Dim i As Long
    For i = 1 To UBound(residual): Maximum = GeomMax(Maximum, Abs(residual(i))): Next i
End Function

Friend Property Get Details() As String
    Details = "проб " & CStr(mReads) & "; касательных " & CStr(mMatrices) & "; подзадач " & CStr(mSubproblems) & _
        "; отказов подзадач " & CStr(mQPFailures) & "; условия подзадачи " & CStr(mLastQP) & _
        "; максимум " & CStr(mStartingUse) & " -> " & CStr(mBestUse) & _
        "; за радиусом " & CStr(mOutside) & "; отказов полной приёмки " & CStr(mRejectedBalance) & _
        "; возвратов в радиус " & CStr(mRadiusAttempts)
    If mRadiusAttempts > 0 Then Details = Details & "; наименьший относительный выход " & CStr(mSmallestOvershoot)
    If mRestorations > 0 Then Details = Details & "; сбросов кривизны " & CStr(mRestorations)
    If mAugmentedRetries > 0 Then Details = Details & "; резервов полной системы " & CStr(mAugmentedRetries) & _
        "; успешных резервов " & CStr(mAugmentedRecoveries)
    If mInexactDirections > 0 Then Details = Details & "; направлений с приближённой подзадачей " & CStr(mInexactDirections)
End Property
