# ДЛЯ ТЕСТОВ. После резкого сокращения проверяет продолжение по принятой секущей без нелинейной поправки.
param([Parameter(Mandatory)][string]$Source, [ValidateSet(2,4)][int]$ProbeCount = 4)

$Source = $Source.Replace("`r`n", "`n")
$declaration = 'Private Const MAX_STEP_CUTS As Long = 6'
$site = '            cut = attempt: stage = fcsUsual: earlyAffine = False: solvedTensionPhase = False'
foreach ($marker in $declaration, $site) {
    if ($Source.Split([string[]]@($marker), [StringSplitOptions]::None).Length -ne 2) {
        throw "Неоднозначная точка роста секущей: $marker"
    }
}
$Source = $Source.Replace($declaration, $declaration + "`n" + 'Private mTestGrowContracted As Boolean')
$entry = @'
            If orderedAttempt = firstAttempt And sweep = fsTangent And mSolver.HasPrincipalBoundaries And _
                    material Is Nothing And deferredMaterial Is Nothing And _
                    mDesignIndex > 0 And mFields.Count >= mVariableStart + 2 And previousFraction = 1# And factor > previousLoad Then
                priorAccepted = mFields(mFields.Count - 1)
                priorDistance = mSolver.SpatialFieldDistance(priorAccepted, anchor)
                solved = TestGrowContractedPredictor(priorAccepted, anchor, priorDistance, nominal, previousLoad, factor, _
                    phase, desiredCoordinate, h, found)
                If solved Then GoTo InspectSolvedTrial
            End If
'@
$Source = $Source.Replace($site, $site + "`n" + $entry.Replace("`r`n", "`n"))
$Source += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет близкие длины по последней принятой секущей. При отказе остаётся обычный порядок продолжения.
Private Function TestGrowContractedPredictor(ByRef previous() As Double, ByRef anchor() As Double, _
        ByVal last As Double, ByVal nominal As Double, ByVal previousLoad As Double, ByVal factor As Double, _
        ByRef phase() As Double, ByRef coordinate As Double, ByRef h As Double, ByRef found As Double) As Boolean
    Dim followGrowth As Boolean: followGrowth = mTestGrowContracted
    mTestGrowContracted = False
    If last <= 0# Or last > nominal / 8# Then Exit Function
    Dim preceding() As Double: preceding = mFields(mFields.Count - 2)
    If Not followGrowth And 8# * last > mSolver.SpatialFieldDistance(preceding, previous) Then Exit Function
    Dim direction() As Double, localPhase() As Double, field() As Double, origin As Double, span As Double
    Dim index As Long, trial As Long, ratio As Double, width As Double, target As Double, guess As Double
    Dim revision As Long, channel As Long, accepted As Boolean, started As Double, equilibrium As Double
    direction = anchor: field = anchor
    For index = 1 To UBound(anchor): direction(index) = anchor(index) - previous(index): Next index
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, direction, localPhase, origin, span) Then Exit Function
    If span <= 0# Then Exit Function
    revision = mSolver.AcceptedRevision
    For trial = 1 To {PROBE_COUNT}
        If mBudget.IsExpired Then Exit For
        mSolver.DiscardStep
        ratio = Choose(trial, STEP_GROWTH, 1#, 0.5, 0.25)
        width = ratio * span: target = origin + width: guess = factor + ratio * (factor - previousLoad)
        If guess > mMaximum Then GoTo NextTrial
        For index = 1 To UBound(anchor): field(index) = anchor(index) + ratio * direction(index): Next index
        started = mBudget.ElapsedSeconds
        accepted = mSolver.TryRestoreControlledTrial(mOffset, mDirection, localPhase, target, guess, field, mAbsolute, mRelative)
        equilibrium = 0#
        If accepted Then
            equilibrium = mSolver.CandidateEquilibriumUse(mAbsolute, mRelative)
            accepted = (equilibrium <= 1# And mSolver.GoverningMaterialUse(False) < 1#)
        End If
        If mSolver.AcceptedRevision <> revision Then InvalidInput "Проба роста секущей изменила принятую историю."
        channel = FreeFile
        Open ThisWorkbook.Path & "\TestContractedPredictorGrowth.tsv" For Append As #channel
        Print #channel, mFields.Count & vbTab & factor & vbTab & last & vbTab & width & vbTab & guess & vbTab & _
            Abs(CLng(accepted)) & vbTab & equilibrium & vbTab & mBudget.ElapsedSeconds - started
        Close #channel
        If accepted Then
            phase = localPhase: coordinate = target: h = width: found = guess
            mLastFailure = vbNullString: mTestGrowContracted = True: TestGrowContractedPredictor = True
            Exit Function
        End If
NextTrial:
    Next trial
    mSolver.DiscardStep
End Function
'@
return $Source.Replace('{PROBE_COUNT}', [string]$ProbeCount)
