' Подбирает две пробные точки по трём принятым состояниям. Масштабированные координаты включают множитель нагрузки.
Private Function TryFrozenProjectionBridge(ByVal equations As ICoupledEquationSystem, ByVal fields As Collection, _
        ByVal olderLambda As Double, ByVal prevLambda As Double, ByRef accepted() As Double, _
        ByRef found() As Double, ByRef log As String, ByVal allowPartial As Boolean, ByRef reached As Double) As Boolean
    reached = mTargetControl
    If fields Is Nothing Then Exit Function
    If fields.Count < 3 Then Exit Function
    Dim a() As Double, b() As Double, c() As Double, i As Long, n As Long
    Dim h0 As Double, h1 As Double, origin As Double, fullStep As Double, original As Double
    a = fields(fields.Count - 2): b = fields(fields.Count - 1): c = fields(fields.Count)
    original = mTargetControl: n = UBound(accepted)
    For i = 1 To mDegreeCount
        h0 = h0 + mControlProjection(i) * (b(i) - a(i))
        h1 = h1 + mControlProjection(i) * (c(i) - b(i))
        origin = origin + mControlProjection(i) * c(i)
    Next i
    fullStep = original - origin
    If fullStep <= 0# Or h1 <= 0# Or h0 <= 0# Then Exit Function
    If GeomMin(h0, h1) < 0.000001 * GeomMax(h0, h1) Then Exit Function
    On Error GoTo Failed
    Dim velocity() As Double, curvature() As Double, guess() As Double, trial() As Double
    Dim left() As Double, right() As Double, leftS As Double, rightS As Double, s As Double
    Dim stepSize As Double, h As Double, attempts As Long, ok As Boolean, priorSlope As Double
    ReDim velocity(1 To n), curvature(1 To n), guess(1 To n)
    For i = 1 To n
        If i < n Then
            velocity(i) = (c(i) - b(i)) / (h1 * mHybridScales(i))
            priorSlope = (b(i) - a(i)) / (h0 * mHybridScales(i))
        Else
            velocity(i) = (accepted(i) - prevLambda / mHybridScales(i)) / h1
            priorSlope = (prevLambda - olderLambda) / (h0 * mHybridScales(i))
        End If
        curvature(i) = (velocity(i) - priorSlope) / (h0 + h1)
    Next i
    s = 1# / 16#
    For attempts = 1 To 6
        If WallTimeExpired Then GoTo Restore
        h = fullStep * s
        For i = 1 To n: guess(i) = accepted(i) + h * (velocity(i) + (h + h1) * curvature(i)): Next i
        ok = TryFrozenProjectionProbe(equations, origin + h, s, guess, trial, log)
        If ok Then
            If rightS > 0# Then left = trial: leftS = s: Exit For
            right = trial: rightS = s
        End If
        s = 0.5 * s
    Next attempts
    If leftS <= 0# Then GoTo Restore
    stepSize = rightS - leftS
    For attempts = 1 To 32
        If WallTimeExpired Then Exit For
        s = GeomMin(1#, rightS + stepSize)
        For i = 1 To n: guess(i) = right(i) + (s - rightS) / (rightS - leftS) * (right(i) - left(i)): Next i
        If s = 1# Then mTargetControl = original Else mTargetControl = origin + s * fullStep
        If TryFrozenProjectionProbe(equations, mTargetControl, s, guess, trial, log) Then
            If s = 1# Then found = trial: TryFrozenProjectionBridge = True: Exit For
            ' После обычного деления шага можно продолжать с его середины, если поле проходит тот же контроль ориентации.
            If allowPartial And s >= 0.5 Then
                If IsLocalProjectedTrial(b, c, trial, s * fullStep) Then
                    reached = mTargetControl: found = trial: TryFrozenProjectionBridge = True
                    log = log & " partial=" & CStr(s): Exit For
                End If
            End If
            left = right: leftS = rightS: right = trial: rightS = s
            stepSize = 1.4 * stepSize
        Else
            stepSize = 0.5 * stepSize
            If stepSize < 1# / 2048# Then Exit For
        End If
    Next attempts
Restore:
    mTargetControl = original: ActivateHybridContext
    Exit Function
Failed:
    Dim number As Long, description As String
    number = Err.Number: description = Err.Description
    mTargetControl = original: ActivateHybridContext
    Err.Raise number, "TryFrozenProjectionBridge", description
End Function

' Определяет ориентацию физического равновесия относительно двух последних принятых полей.
Private Function IsLocalProjectedTrial(ByRef previous() As Double, ByRef current() As Double, _
        ByRef trial() As Double, ByVal stepSize As Double) As Boolean
    Dim field() As Double, factor As Double, advance As Double, reference As Double
    ReadEquationField trial, field, factor
    If SpatialIncrementAdvances(previous, current, field, advance, reference) Then
        IsLocalProjectedTrial = SpatialFieldDistance(current, field) <= 3# * GeomMin(advance, stepSize)
    End If
End Function

' Проверяет исходные уравнения на промежуточной проекции. Пробное поле используется только в прогнозе.
Private Function TryFrozenProjectionProbe(ByVal equations As ICoupledEquationSystem, ByVal control As Double, _
        ByVal fraction As Double, ByRef guess() As Double, ByRef trial() As Double, ByRef log As String, _
        Optional ByVal maximumCalls As Long = 90) As Boolean
    mTargetControl = control: ActivateHybridContext
    log = log & " proj=" & CStr(fraction)
    If Not GuidedRoot(equations, guess, trial, 0.00000002, maximumCalls, log) Then Exit Function
    Dim residual() As Double, jacobian() As Double, i As Long
    If Not equations.TryEvaluate(trial, False, residual, jacobian) Then Exit Function
    For i = LBound(residual) To UBound(residual): If Abs(residual(i)) > 0.000001 Then Exit Function
    Next i
    TryFrozenProjectionProbe = trial(UBound(trial)) * mHybridScales(UBound(trial)) > 0#
End Function
