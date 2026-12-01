' После неудачи основного шага и его половины строит прогноз с другой стороны трудного участка.
' Дальняя проба не принимается. Возвращается только проверенное равновесие на первоначальном шаге.
Private Function TrySteelStepInterpolation(ByVal equations As ICoupledEquationSystem, ByRef accepted() As Double, _
        ByRef halfSeed() As Double, ByVal past As Collection, ByRef found() As Double, ByRef reached As Double, ByRef log As String) As Boolean
    If past Is Nothing Then Exit Function
    If past.Count < 2 Or WallTimeExpired Then Exit Function
    Dim original As Double, origin As Double, halfStep As Double, i As Long, calls As Long
    Dim current() As Double, previous() As Double, guess() As Double, outside() As Double, inside() As Double
    original = mTargetControl: current = past(past.Count): previous = past(past.Count - 1)
    For i = 1 To mGaugeStart - 1: origin = origin + mControlProjection(i) * current(i): Next i
    halfStep = original - origin
    If halfStep <= 0# Then Exit Function
    If 4# * halfStep > 3# * SpatialFieldDistance(previous, current) Then Exit Function
    On Error GoTo Failed
    guess = accepted
    For i = 1 To UBound(accepted): guess(i) = accepted(i) + 4# * (halfSeed(i) - accepted(i)): Next i
    mTargetControl = origin + 4# * halfStep: ActivateHybridContext
    log = log & " steelOuter"
    If Not TryReducedSteelRoot(equations, guess, 32, outside, log, calls) Then GoTo Restore
    If Not IsLocalProjectedTrial(previous, current, outside, 4# * halfStep) Then GoTo Restore
    If outside(UBound(outside)) * mHybridScales(UBound(outside)) <= 0# Or WallTimeExpired Then GoTo Restore
    For i = 1 To UBound(accepted): guess(i) = accepted(i) + 0.5 * (outside(i) - accepted(i)): Next i
    mTargetControl = origin + 2# * halfStep: ActivateHybridContext
    log = log & " steelInterior"
    If Not TryReducedSteelRoot(equations, guess, 32, inside, log, calls) Then GoTo Restore
    If Not IsLocalProjectedTrial(previous, current, inside, 2# * halfStep) Then GoTo Restore
    reached = mTargetControl: found = inside: TrySteelStepInterpolation = True
    Exit Function
Restore:
    mTargetControl = original: ActivateHybridContext
    Exit Function
Failed:
    Dim number As Long, reason As String: number = Err.Number: reason = Err.Description
    mTargetControl = original: ActivateHybridContext
    Err.Raise number, "TrySteelStepInterpolation", reason
End Function
