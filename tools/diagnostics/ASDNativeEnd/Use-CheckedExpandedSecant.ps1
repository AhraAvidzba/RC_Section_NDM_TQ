# ДЛЯ ТЕСТОВ. Сравнивает дешёвую проверку секущего прогноза с очередным сокращением шага.
param([Parameter(Mandatory)][string]$Source, [switch]$UseRejectedWidth, [switch]$BeforeCorrection)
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
