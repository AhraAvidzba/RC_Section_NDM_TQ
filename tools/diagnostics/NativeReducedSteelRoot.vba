' Удерживает деформацию стержня алгебраически на каждой итерации и затем пересчитывает исходные уравнения.
Private Function TryReducedSteelRoot(ByVal equations As ICoupledEquationSystem, ByRef initial() As Double, _
        ByVal maximumCalls As Long, ByRef found() As Double, ByRef log As String, ByRef calls As Long) As Boolean
    Dim model As New CAffineControlEquations, weights() As Double, reduced() As Double
    Dim solved() As Double, residual() As Double, matrix() As Double, i As Long, target As Double
    ReDim weights(1 To UBound(initial)): target = mTargetControl
    If UBound(mControlProjection) < mGaugeStart - 1 Then _
        Err.Raise 5, "TryReducedSteelRoot", "Недостаточно физических координат в проекции деформации стержня."
    ' Условия фиксации поля и множитель нагрузки не входят в деформацию материала.
    For i = 1 To mGaugeStart - 1
        weights(i) = mControlProjection(i) * mHybridScales(i)
        target = target - mControlProjection(i) * mHybridSeed(i)
    Next i
    If Not model.Prepare(equations, initial, weights, target, reduced) Then Exit Function
    log = log & " reduced"
    If Not GuidedRoot(model, reduced, solved, 0.00000002, maximumCalls, log, calls) Then Exit Function
    model.Expand solved, found
    If Not equations.TryEvaluate(found, False, residual, matrix) Then Exit Function
    For i = 1 To UBound(residual): If Abs(residual(i)) > 0.000001 Then Exit Function
    Next i
    TryReducedSteelRoot = True
End Function
