# ДЛЯ ТЕСТОВ. Сравнивает обычную короткую секущую с ограниченным поиском более длинной фазы.
param([Parameter(Mandatory)][string]$Source)

$Source = $Source.Replace("`r`n", "`n")
$site = @'
                    ElseIf cut = MAX_STEP_CUTS \ 2 And lastLength < nominal Then
                        h = STEP_GROWTH * lastLength / (2# ^ MAX_STEP_CUTS) ' Нижний масштаб тех же делений относительно принятого шага.
                        solved = TryForwardSecant(priorAccepted, anchor, factor, phase, desiredCoordinate, h, found)
'@
$replacement = @'
                    ElseIf cut = MAX_STEP_CUTS \ 2 And lastLength < nominal Then
                        If factor < mPeak And lastLength <= nominal / (2# ^ cut) Then
                            solved = TestRecoverContractedSecant(priorAccepted, anchor, previousLoad, factor, lastLength, _
                                phase, desiredCoordinate, h, found)
                        End If
                        If Not solved Then
                            h = STEP_GROWTH * lastLength / (2# ^ MAX_STEP_CUTS)
                            solved = TryForwardSecant(priorAccepted, anchor, factor, phase, desiredCoordinate, h, found)
                        End If
'@
$site = $site.Replace("`r`n", "`n")
if ($Source.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
    throw 'Недоступна точка короткой секущей фазовой пробы.'
}
$helper = @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' На принятой секущей проверяет три длины обычной поправкой без запуска направляемого резерва.
Private Function TestRecoverContractedSecant(ByRef previous() As Double, ByRef anchor() As Double, _
        ByVal last As Double, ByVal factor As Double, ByVal lastLength As Double, ByRef phase() As Double, _
        ByRef target As Double, ByRef width As Double, ByRef found As Double) As Boolean
    Dim delta() As Double, prediction() As Double, localPhase() As Double, origin As Double, span As Double
    Dim ratio As Double, stepWidth As Double, coordinate As Double, guess As Double, trialLoad As Double
    Dim advance As Double, reference As Double, distance As Double, started As Double, elapsed As Double
    Dim trial() As Double, forces() As Double, control As CCoupledFieldPhaseControl, deferredSeed As Variant
    Dim accepted As Boolean, restored As Boolean, i As Long, cut As Long, channel As Long, revision As Long
    delta = anchor: prediction = anchor
    For i = 1 To UBound(anchor): delta(i) = anchor(i) - previous(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, delta, localPhase, origin, span) Then Exit Function
    If span <= 0# Then Exit Function
    revision = mSolver.AcceptedRevision
    For cut = 1 To 3
        If mBudget.IsExpired Then Exit Function
        mSolver.DiscardStep
        ratio = lastLength / (2# ^ cut) / span
        stepWidth = ratio * span: guess = factor + ratio * (factor - last): coordinate = origin + stepWidth
        If guess > mMaximum Then GoTo NextWidth
        For i = 1 To UBound(anchor): prediction(i) = anchor(i) + ratio * delta(i): Next i
        started = mBudget.ElapsedSeconds
        restored = mSolver.TryRestoreControlledTrial(mOffset, mDirection, localPhase, coordinate, guess, prediction, mAbsolute, mRelative)
        If restored Then restored = (mSolver.GoverningMaterialUse(False) <= 1#)
        trialLoad = guess: accepted = restored
        If Not accepted Then
            mSolver.DiscardStep
            Set control = New CCoupledFieldPhaseControl: control.Initialize localPhase, coordinate
            accepted = TryCorrection(localPhase, coordinate, guess, trialLoad, prediction, stepWidth, factor, control, _
                stage:=fcsOrdinaryOnly, deferredSeed:=deferredSeed)
        End If
        distance = 0#: advance = 0#
        If accepted Then
            mSolver.CopyTrial trial, forces
            distance = mSolver.SpatialFieldDistance(anchor, trial)
            accepted = mSolver.SpatialIncrementAdvances(previous, anchor, trial, advance, reference)
            accepted = (accepted And advance >= 0.5 * distance And distance <= 2# * stepWidth And _
                trialLoad > factor And trialLoad <= mMaximum And mSolver.GoverningMaterialUse(False) <= 1# And _
                mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1#)
        End If
        If mSolver.AcceptedRevision <> revision Then InvalidInput "Сравнение ширины изменило принятую историю."
        elapsed = mBudget.ElapsedSeconds - started: channel = FreeFile
        Open ThisWorkbook.Path & "\TestContractedSecant.tsv" For Append As #channel
        Print #channel, mFields.Count & vbTab & factor & vbTab & stepWidth & vbTab & guess & vbTab & trialLoad & vbTab & _
            CLng(restored) & vbTab & CLng(accepted) & vbTab & advance & vbTab & distance & vbTab & elapsed
        Close #channel
        If accepted Then
            phase = localPhase: target = coordinate: width = stepWidth: found = trialLoad
            TestRecoverContractedSecant = True
            Exit Function
        End If
NextWidth:
    Next cut
    mSolver.DiscardStep
End Function
'@
$Source.Replace($site, $replacement.Replace("`r`n", "`n")) + "`n" + $helper.Replace("`r`n", "`n")
