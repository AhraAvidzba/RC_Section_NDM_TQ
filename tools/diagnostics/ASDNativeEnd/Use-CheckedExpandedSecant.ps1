# ДЛЯ ТЕСТОВ. Сравнивает дешёвую проверку секущего прогноза с очередным сокращением шага.
param([Parameter(Mandatory)][string]$Source, [switch]$UseRejectedWidth, [switch]$BeforeCorrection,
      [switch]$AnchorTangentReserve, [switch]$ReboundSecant)
$site = '            If solved Then' + "`n" + '                solved = TryLocateMaterialCrossing(phase, desiredCoordinate, h, factor, found)'
if ([regex]::Matches($Source, [regex]::Escape($site)).Count -ne 1) { throw 'Недоступна проверка после отклонения фазовой поправки.' }
$probe = @'
            If Not solved And predictor = 0 And attempt >= 0 And cut = 2 And stage = fcsUsual And material Is Nothing Then
                Dim secantWidth As Double: secantWidth = {SECANT_WIDTH}
                If mDesignIndex > 0 And previousFraction = 1# And factor > previousLoad And lastLength > 0# And _
                        lastLength <= secantWidth / 8# And priorUse < bandFloor And Not mBudget.IsExpired Then
                    If SecantPredictionsAgree(older, factor, priorFactor, lastLength, span, secantWidth) Then
                        solved = TestCheckExpandedSecant(priorAccepted, anchor, previousLoad, factor, lastLength, secantWidth, _
                            phase, desiredCoordinate, found, bandFloor)
                        If solved Then h = secantWidth: mRejected = mRejected + 1
                    End If
                End If
            End If
'@
$helper = @'

' ДЛЯ ТЕСТОВ. Использует тот же физический шаг и полную проверку без нелинейного уточнения прогноза.
Private Function TestCheckExpandedSecant(ByRef previous() As Double, ByRef anchor() As Double, _
        ByVal previousLoad As Double, ByVal factor As Double, ByVal lastLength As Double, ByVal width As Double, _
        ByRef phase() As Double, ByRef coordinate As Double, ByRef found As Double, ByVal materialBand As Double) As Boolean
    Dim delta() As Double, predicted() As Double, secant() As Double, i As Long, alignment As Double
    delta = anchor: predicted = anchor
    For i = 1 To UBound(anchor)
        delta(i) = anchor(i) - previous(i)
        alignment = alignment + phase(i) * delta(i) / lastLength
    Next i
    If alignment < 0.95 Then Exit Function
    Dim origin As Double, span As Double, target As Double, guess As Double
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, delta, secant, origin, span) Then Exit Function
    guess = factor + width / span * (factor - previousLoad)
    If guess <= factor Or guess > mMaximum Then Exit Function
    target = origin + width
    For i = 1 To UBound(anchor): predicted(i) = anchor(i) + width / span * delta(i): Next i
    mSolver.DiscardStep
    Dim accepted As Boolean
    If mSolver.TryRestoreControlledTrial(mOffset, mDirection, secant, target, guess, predicted, mAbsolute, mRelative) Then
        accepted = (mSolver.GoverningMaterialUse(False) < materialBand)
    End If
    Dim file As Integer: file = FreeFile
    Open ThisWorkbook.Path & "\TestExpandedSecant.tsv" For Append As #file
    Print #file, CStr(mFields.Count) & vbTab & Trim$(Str$(factor)) & vbTab & Trim$(Str$(guess)) & vbTab & _
        Trim$(Str$(lastLength)) & vbTab & Trim$(Str$(width)) & vbTab & Trim$(Str$(alignment)) & vbTab & CStr(Abs(CLng(accepted)))
    Close #file
    If accepted Then
        phase = secant: coordinate = target: found = guess
        TestCheckExpandedSecant = True
    Else
        mSolver.DiscardStep
    End If
End Function
'@
if ($AnchorTangentReserve) {
    if (!$BeforeCorrection) { throw 'Касательная проверяется после отказа ранней секущей.' }
    $helper += @'

' ДЛЯ ТЕСТОВ. На той же ширине после отказа секущей проверяет касательную в принятом поле.
Private Function TestAnchorTangentReserve(ByRef previous() As Double, ByRef anchor() As Double, ByVal factor As Double, _
        ByVal width As Double, ByRef phase() As Double, ByRef coordinate As Double, ByRef found As Double, _
        ByVal materialBand As Double) As Boolean
    Const CALL_LIMIT As Long = 24
    Dim guess As Double, target As Double, actualFactor As Double, origin As Double, span As Double
    Dim change As Double, alignment As Double, progress As Double, started As Double, elapsed As Double
    Dim passes As Long, calls As Long, i As Long, file As Integer
    Dim normal() As Double, delta() As Double, secant() As Double, seed() As Double, trial() As Double, force() As Double
    Dim predicted As Boolean, direct As Boolean, solved As Boolean, plane As New CCoupledFieldPhaseControl
    If mBudget.IsExpired Then Exit Function
    started = CDbl(Timer)
    mSolver.DiscardStep
    predicted = mSolver.PredictJointArcPlane(mOffset, mDirection, previous, anchor, factor, width, 0#, _
        seed, guess, normal, target, passes, change, singlePass:=True)
    If predicted And guess <= mMaximum Then
        delta = anchor
        For i = 1 To UBound(anchor): delta(i) = anchor(i) - previous(i): Next i
        If mSolver.SelectSpatialDirectionControl(previous, anchor, delta, secant, origin, span) Then
            For i = 1 To UBound(anchor): alignment = alignment + normal(i) * delta(i) / span: Next i
            If alignment >= 0.95 And Not mBudget.IsExpired Then
                direct = mSolver.TryRestoreControlledTrial(mOffset, mDirection, normal, target, guess, seed, mAbsolute, mRelative)
                solved = direct: actualFactor = guess
                If Not solved And Not mBudget.IsExpired Then
                    mSolver.DiscardStep: plane.Initialize normal, target
                    solved = mSolver.TryGuidedEquilibrium(mOffset, mDirection, normal, target, guess, actualFactor, seed, _
                        width, mAbsolute, mRelative, mIterations, constraint:=plane, refinedControl:=True, _
                        acceptedFieldRadius:=width, acceptedLambda:=factor, rectangularFieldCorrection:=True, maximumFieldCalls:=CALL_LIMIT)
                    calls = mSolver.CorrectionFunctionCalls
                End If
                If solved Then
                    mSolver.CopyTrial trial, force
                    For i = 1 To UBound(anchor): progress = progress + secant(i) * (trial(i) - anchor(i)): Next i
                    solved = (progress > 0# And actualFactor > 0# And actualFactor <= mMaximum And _
                        mSolver.GoverningMaterialUse(False) < materialBand)
                End If
            End If
        End If
    End If
    elapsed = CDbl(Timer) - started: If elapsed < 0# Then elapsed = elapsed + 86400#
    file = FreeFile
    Open ThisWorkbook.Path & "\TestAnchorTangentReserve.tsv" For Append As #file
    Print #file, CStr(mFields.Count) & vbTab & Trim$(Str$(factor)) & vbTab & Trim$(Str$(width)) & vbTab & _
        Trim$(Str$(guess)) & vbTab & Trim$(Str$(alignment)) & vbTab & CStr(Abs(CLng(direct))) & vbTab & _
        CStr(calls) & vbTab & CStr(Abs(CLng(solved))) & vbTab & Trim$(Str$(actualFactor)) & vbTab & _
        Trim$(Str$(progress)) & vbTab & Trim$(Str$(elapsed))
    Close #file
    If solved Then
        phase = normal: coordinate = target: found = actualFactor
        TestAnchorTangentReserve = True
    Else
        mSolver.DiscardStep
    End If
End Function
'@
}
if ($ReboundSecant) {
    if (!$BeforeCorrection) { throw 'Проба после возобновления роста требует ранней проверки секущей.' }
    $hook = '            If Not solved And predictor = 0 And cut = 2 And material Is Nothing And availableCalls(1) > 0 Then'
    if ([regex]::Matches($Source, [regex]::Escape($hook)).Count -ne 1) { throw 'Недоступна проба после обычной фазовой поправки.' }
    $trial = @'
            Dim reboundSecantTried As Boolean
            If Not solved And Not reboundSecantTried And predictor = 0 And material Is Nothing Then
                If mDesignIndex > 0 And previousFraction = 1# And factor > previousLoad And factor < mPeak And _
                        priorUse < bandFloor And Not mBudget.IsExpired Then
                    solved = TestReboundSecant(anchor, factor, previousLoad, reboundSecantTried, _
                        phase, desiredCoordinate, h, found, bandFloor)
                    If solved Then mRejected = mRejected + 1
                End If
            End If
'@
    $Source = $Source.Replace($hook, $trial.Replace("`r`n", "`n") + "`n" + $hook)
    $helper += @'

' ДЛЯ ТЕСТОВ. Сокращает ширину после разворота и меняет только направление прогноза.
Private Function TestReboundSecant(ByRef anchor() As Double, ByVal factor As Double, ByVal previousLoad As Double, _
        ByRef tried As Boolean, ByRef phase() As Double, ByRef coordinate As Double, ByRef width As Double, _
        ByRef found As Double, ByVal materialBand As Double) As Boolean
    Const CHORD_LENGTH As Long = 4
    Const CALL_LIMIT As Long = 48
    Dim earlierFraction As Double, earlierLoad As Double, proposed As Double, origin As Double, span As Double
    Dim previous() As Double, older() As Double, delta() As Double, forecast() As Double, secant() As Double
    Dim target As Double, guess As Double, actualFactor As Double, progress As Double, elapsed As Double
    Dim trial() As Double, force() As Double, started As Double, solved As Boolean
    Dim i As Long, file As Integer, plane As New CCoupledFieldPhaseControl
    If mFields.Count < mDesignIndex + CHORD_LENGTH Then Exit Function
    mTrace.ReadPoint mFields.Count - 2, earlierFraction, earlierLoad
    If earlierFraction <> 1# Or previousLoad >= earlierLoad Then Exit Function
    older = mFields(mFields.Count - CHORD_LENGTH)
    proposed = mSolver.SpatialFieldDistance(older, anchor) / CHORD_LENGTH
    If proposed <= 0# Or proposed > width Then Exit Function
    previous = mFields(mFields.Count - 1): delta = anchor: forecast = anchor
    For i = 1 To UBound(anchor): delta(i) = anchor(i) - previous(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, delta, secant, origin, span) Then Exit Function
    guess = factor + proposed / span * (factor - previousLoad)
    If guess > mMaximum Then Exit Function
    For i = 1 To UBound(anchor): forecast(i) = anchor(i) + proposed / span * delta(i): Next i
    target = origin + proposed: plane.Initialize secant, target
    tried = True: started = CDbl(Timer)
    mSolver.DiscardStep
    solved = mSolver.TryGuidedEquilibrium(mOffset, mDirection, secant, target, guess, actualFactor, forecast, _
        proposed, mAbsolute, mRelative, GeomMin(mIterations, CALL_LIMIT), constraint:=plane, refinedControl:=True, _
        acceptedFieldRadius:=proposed, acceptedLambda:=factor, maximumFieldCalls:=CALL_LIMIT)
    If solved Then
        mSolver.CopyTrial trial, force
        For i = 1 To UBound(anchor): progress = progress + secant(i) * (trial(i) - anchor(i)): Next i
        solved = (progress > 0# And actualFactor > factor And actualFactor <= mMaximum And _
            mSolver.GoverningMaterialUse(False) < materialBand)
    End If
    elapsed = CDbl(Timer) - started: If elapsed < 0# Then elapsed = elapsed + 86400#
    file = FreeFile
    Open ThisWorkbook.Path & "\TestReboundSecant.tsv" For Append As #file
    Print #file, CStr(mFields.Count) & vbTab & Trim$(Str$(factor)) & vbTab & Trim$(Str$(proposed)) & vbTab & _
        Trim$(Str$(guess)) & vbTab & CStr(mSolver.CorrectionFunctionCalls) & vbTab & CStr(Abs(CLng(solved))) & vbTab & _
        Trim$(Str$(actualFactor)) & vbTab & Trim$(Str$(progress)) & vbTab & Trim$(Str$(elapsed))
    Close #file
    If solved Then
        phase = secant: coordinate = target: width = proposed: found = actualFactor
        TestReboundSecant = True
    Else
        mSolver.DiscardStep
    End If
End Function
'@
}
$width = 'h'
if ($BeforeCorrection) {
    $correction = @'
            solved = TryCorrection(phase, desiredCoordinate, guess, found, forecast, h, factor, selected, _
                affineForecast:=(predictor = 1), maximumCalls:=IIf(predictor = 2, 0, availableCalls(cut)), _
                retryOriginalForecast:=(predictor = 2 And Not hadMaterialControl), stage:=stage, deferredSeed:=deferredSeed(cut))
'@.Replace("`r`n", "`n")
    if ([regex]::Matches($Source, [regex]::Escape($correction)).Count -ne 1) { throw 'Недоступна исходная фазовая поправка.' }
    $before = @'
            solved = False
            If predictor = 0 And attempt = 0 And material Is Nothing And hasRecentRejection Then
                ' Берём ширину двух делений обычной пробы после резкого сокращения принятого шага.
                Dim earlySecantWidth As Double: earlySecantWidth = STEP_GROWTH * nominal / 4#
                If mDesignIndex > 0 And previousFraction = 1# And factor > previousLoad And lastLength > 0# And _
                        lastLength <= earlySecantWidth / 8# And priorUse < bandFloor And Not mBudget.IsExpired Then
                    If SecantPredictionsAgree(older, factor, priorFactor, lastLength, span, earlySecantWidth) Then
                        solved = TestCheckExpandedSecant(priorAccepted, anchor, previousLoad, factor, lastLength, earlySecantWidth, _
                            phase, desiredCoordinate, found, bandFloor)
                        If solved Then h = earlySecantWidth
                    End If
                End If
            End If
            If Not solved Then
'@.Replace("`r`n", "`n")
    if ($AnchorTangentReserve) {
        $siteEarly = '                        If solved Then h = earlySecantWidth'
        $anchorTrial = @'
                        If Not solved Then
                            solved = TestAnchorTangentReserve(priorAccepted, anchor, factor, earlySecantWidth, _
                                phase, desiredCoordinate, found, bandFloor)
                        End If
'@
        $before = $before.Replace($siteEarly, $anchorTrial.Replace("`r`n", "`n") + "`n" + $siteEarly)
    }
    $Source = $Source.Replace($correction, $before + "`n    " + $correction.Replace("`n", "`n    ") + "`n            End If")
    return $Source + "`n" + $helper.Replace("`r`n", "`n")
}
if ($UseRejectedWidth) {
    $correction = "`n" + '            solved = TryCorrection(phase, desiredCoordinate, guess, found, forecast, h, factor, selected, _'
    if ([regex]::Matches($Source, [regex]::Escape($correction)).Count -ne 1) { throw 'Недоступна исходная ширина фазовой поправки.' }
    $Source = $Source.Replace($correction, "`n" + '            Dim rejectedPhaseWidth As Double: rejectedPhaseWidth = h' + $correction)
    $width = 'rejectedPhaseWidth'
}
$probe = $probe.Replace('{SECANT_WIDTH}', $width)
$Source.Replace($site, $probe.Replace("`r`n", "`n") + "`n" + $site) + "`n" + $helper.Replace("`r`n", "`n")
