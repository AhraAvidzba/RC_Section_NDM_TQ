' По касательной в пробном равновесии ищет соседнее равновесие на той же зафиксированной истории.
Private Function TryNeighboringProjectedRoot(ByVal equations As ICoupledEquationSystem, ByVal origin As Double, _
        ByVal fullStep As Double, ByVal fromS As Double, ByRef point() As Double, ByRef nextS As Double, _
        ByRef neighbor() As Double, ByRef log As String) As Boolean
    Dim residual() As Double, jacobian() As Double, rhs() As Double, guess() As Double
    Dim n As Long, i As Long, attempt As Long, increment As Double
    mTargetControl = origin + fromS * fullStep: ActivateHybridContext
    If Not equations.TryEvaluate(point, True, residual, jacobian) Then Exit Function
    n = UBound(point): ReDim rhs(1 To n), guess(1 To n)
    rhs(n) = mReferenceModulus * fullStep
    If Not mSystem.Solve(jacobian, rhs, n) Then Exit Function
    increment = fromS
    For attempt = 1 To 4
        If WallTimeExpired Then Exit Function
        nextS = fromS + increment
        For i = 1 To n: guess(i) = point(i) + increment * rhs(i): Next i
        log = log & " tangent"
        If TryFrozenProjectionProbe(equations, origin + nextS * fullStep, nextS, guess, neighbor, log) Then
            TryNeighboringProjectedRoot = True: Exit Function
        End If
        increment = 0.5 * increment
    Next attempt
End Function
