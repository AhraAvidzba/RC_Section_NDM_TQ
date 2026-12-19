# ДЛЯ ТЕСТОВ. Сравнивает последующую фазу с продолжением по распределённому сжатию.
param([Parameter(Mandatory)][string]$Source)

$sourceText=$Source.Replace("`r`n","`n")
$pattern='(?ms)^Private Function TryAdvanceAfterCompression\(.*?^End Function(?=\n|\z)'
$matches=[regex]::Matches($sourceText,$pattern)
if($matches.Count -ne 1) {throw 'Ожидался один фазовый регулятор.'}
function Replace-Site([string]$Body,[string]$Anchor,[string]$Replacement) {
    if ($Body.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Ожидалась одна точка измерения. $Anchor"
    }
    $Body.Replace($Anchor,$Replacement.Replace("`r`n","`n"))
}
$original=$matches[0].Value
$body=Replace-Site $original '    For phaseSweep = 1 To sweeps' @'
    Dim testDistributed As CCoupledDistributedCompression, testFirstSweep As Long
    Dim testBefore As Double, testAim As Double, testClock As Double, testWritten As Long, testDistributedSolved As Boolean
    testFirstSweep = 1
    If mTestDistributedMisses < 2 And Not mPolicy.IsMaterialStrainLocalized(previousUse) Then
        Set testDistributed = mSolver.CreateDistributedCompression()
        If Not testDistributed Is Nothing Then
            testBefore = testDistributed.ValueAt(anchor)
            testFirstSweep = 0
        End If
    End If
    For phaseSweep = testFirstSweep To sweeps
'@
$body=Replace-Site $body '            share = 0.5 ^ cut: width = spacing * share: coordinate = origin + width' @'
            share = 0.5 ^ cut
            If phaseSweep = 0 Then
                If cut = 3 Then Exit For
                share = 2# * share
            End If
            width = spacing * share: coordinate = origin + width
'@
$body=Replace-Site $body '                If phaseSweep = 2 And mode = 2 Then Exit For' '                If phaseSweep <> 1 And mode = 2 Then Exit For'
$site='                accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, width, _'+"`n"+
    '                    mAbsolute, mRelative, phaseIterations, fullSectionCorrection:=True, useStrainMetric:=(mode = 2), scaledTrustRegion:=(mode = 1))'
$body=Replace-Site $body $site (@'
                If phaseSweep = 0 Then
                    testClock = mBudget.ElapsedSeconds
                    testAim = testDistributed.ValueAt(forecast)
                    accepted = False
                    ' Здесь средняя деформация задаёт только координату следующего равновесия.
                    If testAim > testBefore Then
                        testDistributed.SetTarget testAim
                        accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, width, _
                            mAbsolute, mRelative, phaseIterations, constraint:=testDistributed, acceptedFieldRadius:=2# * width)
                    End If
                    testDistributedSolved = accepted
                Else
'@+"`n"+$site+"`n"+'                End If')
$site='                            accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, originalFactor, current, _'+"`n"+
    '                                field, width, mAbsolute, mRelative, 0, checkSeed:=True, refinedControl:=True)'
$body=Replace-Site $body $site (@'
                            If phaseSweep = 0 Then
                                accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, originalFactor, current, _
                                    field, width, mAbsolute, mRelative, 0, constraint:=testDistributed, checkSeed:=True, refinedControl:=True)
                            Else
'@+"`n"+$site+"`n"+'                            End If')
$site='                If mSolver.AcceptedRevision <> revision Then InvalidInput "Фазовая проба изменила принятую историю."'
$body=Replace-Site $body $site (@'
                If phaseSweep = 0 Then
                    testWritten = FreeFile
                    Open ThisWorkbook.Path & "\TestDistributedPhase.csv" For Append As #testWritten
                    Write #testWritten, mFields.Count, width, testBefore, testAim, current, use, moved, advance, _
                        Abs(CLng(testDistributedSolved)), Abs(CLng(accepted)), Abs(CLng(done)), testClock, mBudget.ElapsedSeconds
                    Close #testWritten
                    If accepted Then mTestDistributedMisses = 0
                End If
'@+"`n"+$site)
$body=Replace-Site $body '    Next phaseSweep' @'
        If phaseSweep = 0 Then mTestDistributedMisses = mTestDistributedMisses + 1
    Next phaseSweep
'@
$sourceText.Replace($original,$body).Replace('Private mPhaseAfterCompression As Boolean',
    ('Private mPhaseAfterCompression As Boolean'+"`n"+'Private mTestDistributedMisses As Long'))
