' На зафиксированной истории пробует два прогноза по наименее жёсткому направлению
' касательной. Скалярное условие управления сохраняется в каждом прогнозе.
Private Function TrySoftModeProbe(ByVal equations As ICoupledEquationSystem, ByRef stalled() As Double, _
        ByVal past As Collection, ByVal acceptedFactor As Double, ByRef result() As Double, ByRef log As String) As Boolean
    If past Is Nothing Then Exit Function
    If past.Count < 2 Or WallTimeExpired Then Exit Function
    Dim n As Long, i As Long, j As Long, count As Long, target As Double
    Dim weights() As Double, reduced() As Double, center() As Double, mode() As Double, displaced() As Double
    Dim residual() As Double, matrix() As Double, transposed() As Double, columnNorm() As Double
    Dim slice As New CAffineControlEquations, restricted As ICoupledEquationSystem
    n = UBound(stalled): ReDim weights(1 To n): target = mTargetControl
    Dim current() As Double, previous() As Double, stepSize As Double
    current = past(past.Count): previous = past(past.Count - 1): stepSize = target
    For i = 1 To mGaugeStart - 1
        weights(i) = mControlProjection(i) * mHybridScales(i)
        target = target - mControlProjection(i) * mHybridSeed(i)
        stepSize = stepSize - mControlProjection(i) * current(i)
    Next i
    If stepSize <= 0# Then Exit Function
    If Not slice.Prepare(equations, stalled, weights, target, reduced) Then Exit Function
    Set restricted = slice: count = UBound(reduced)
    If Not restricted.TryEvaluate(reduced, True, residual, matrix) Then Exit Function
    ReDim columnNorm(1 To count), transposed(1 To count, 1 To count)
    For j = 1 To count
        For i = 1 To count: columnNorm(j) = columnNorm(j) + matrix(j, i) ^ 2: Next i
        If columnNorm(j) <= 0# Then Exit Function
        columnNorm(j) = Sqr(columnNorm(j))
        For i = 1 To count
            matrix(j, i) = matrix(j, i) / columnNorm(j)
            transposed(i, j) = matrix(j, i)
        Next i
    Next j
    ' Обратная итерация для правого сингулярного вектора использует две LU-факторизации
    ' и не образует нормальную матрицу, число обусловленности которой возводилось бы в квадрат.
    Dim direct As New CCoupledLinearSystem, adjoint As New CCoupledLinearSystem
    If Not direct.Factor(matrix, count) Then Exit Function
    If Not adjoint.Factor(transposed, count) Then Exit Function
    Dim prior() As Double, dot As Double, norm As Double, iteration As Long
    ReDim mode(1 To count)
    For i = 1 To count: mode(i) = Sin(CDbl(i)): Next i
    For iteration = 1 To 12
        prior = mode
        If Not adjoint.SolveFactored(mode) Then Exit Function
        If Not direct.SolveFactored(mode) Then Exit Function
        norm = 0#: dot = 0#
        For i = 1 To count: norm = norm + mode(i) ^ 2: Next i
        If norm <= 0# Then Exit Function
        norm = Sqr(norm)
        For i = 1 To count: mode(i) = mode(i) / norm: dot = dot + mode(i) * prior(i): Next i
        If iteration > 1 And Abs(1# - Abs(dot)) < 0.00000001 Then Exit For
    Next iteration
    If iteration > 12 Then Exit Function
    slice.Expand reduced, center
    For i = 1 To count: reduced(i) = reduced(i) + mode(i) / columnNorm(i): Next i
    slice.Expand reduced, displaced
    Dim first() As Double, second() As Double, centerLambda As Double, displacedLambda As Double, measured As Double
    ReadEquationField center, first, centerLambda: ReadEquationField displaced, second, displacedLambda
    measured = SpatialFieldDistance(first, second)
    If measured <= 0# Then Exit Function
    Dim amplitude As Double, signIndex As Long, candidate() As Double, physical() As Double
    amplitude = 1.5 * stepSize / measured
    If (displacedLambda - centerLambda) * (acceptedFactor - centerLambda) < 0# Then amplitude = -amplitude
    log = log & " modeIterations=" & iteration
    For signIndex = 1 To 2
        If WallTimeExpired Then Exit Function
        candidate = center
        For i = 1 To n: candidate(i) = center(i) + amplitude * (displaced(i) - center(i)): Next i
        log = log & " modeProbe=" & signIndex
        If GuidedRoot(equations, candidate, physical, 0.00000002, 48, log) Then
            If IsLocalProjectedTrial(previous, current, physical, stepSize) Then
                result = physical: TrySoftModeProbe = True: Exit Function
            End If
        End If
        amplitude = -amplitude
    Next signIndex
End Function
