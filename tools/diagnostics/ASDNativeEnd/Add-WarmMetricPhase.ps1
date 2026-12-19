# ДЛЯ ТЕСТОВ. Передаёт пригодную промежуточную поправку между корректорами одной фазы.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][ValidateSet('CCoupledFieldContinuation','CCoupledNewtonSolver')][string]$Module
)

$sourceText=$Source.Replace("`r`n","`n")
function Edit-Method([string]$Name,[scriptblock]$Edit) {
    $pattern='(?ms)^(Friend|Private) Function '+$Name+'\(.*?^End Function(?=\n|\z)'
    $matches=[regex]::Matches($sourceText,$pattern)
    if ($matches.Count -ne 1) {throw "Ожидался один метод $Name."}
    $body=$matches[0].Value
    $sourceText.Replace($body,(& $Edit $body))
}

function Replace-Site([string]$Body,[string]$Anchor,[string]$Replacement) {
    if ($Body.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Ожидалась одна точка правки. $Anchor"
    }
    $Body.Replace($Anchor,$Replacement.Replace("`r`n","`n"))
}

if ($Module -eq 'CCoupledNewtonSolver') {
    $sourceText=Edit-Method 'TryGuidedEquilibrium' {
        param($body)
        $body=Replace-Site $body 'Optional ByVal requireNondecreasingLoad As Boolean = False) As Boolean' @'
Optional ByVal requireNondecreasingLoad As Boolean = False, _
        Optional ByRef testPhaseProgress As Variant) As Boolean
'@
        $body=Replace-Site $body 'TryStrainMetricCorrection(solution, maxIterations, increment)' 'TryStrainMetricCorrection(solution, maxIterations, increment, testPhaseProgress)'
        $body=Replace-Site $body 'TryProjectedSectionCorrection(solution, maxIterations, increment, allowDifferenceTangent, scaledTrustRegion)' @'
TryProjectedSectionCorrection(solution, maxIterations, increment, allowDifferenceTangent, _
                scaledTrustRegion, testPhaseProgress)
'@
        Replace-Site $body '    TryGuidedEquilibrium = True' @'
    If Not IsMissing(testPhaseProgress) Then testPhaseProgress = Empty
    TryGuidedEquilibrium = True
'@
    }
    $sourceText=Edit-Method 'TryProjectedSectionCorrection' {
        param($body)
        $body=Replace-Site $body 'Optional ByVal scaledTrustRegion As Boolean = False) As Boolean' @'
Optional ByVal scaledTrustRegion As Boolean = False, Optional ByRef testPhaseProgress As Variant) As Boolean
'@
        $site='                            residual = trial: norm = trialNorm'
        Replace-Site $body $site ($site+"`n"+@'
                            If Not IsMissing(testPhaseProgress) Then
                                ' Сохраняем только улучшенное поле, помещающееся в радиус второго корректора.
                                If SpatialFieldDistance(centered, acceptedField) <= width Then testPhaseProgress = solution
                            End If
'@)
    }
    $sourceText=Edit-Method 'TryStrainMetricCorrection' {
        param($body)
        $body=Replace-Site $body 'ByVal width As Double) As Boolean' @'
ByVal width As Double, _
        Optional ByRef testPhaseProgress As Variant) As Boolean
'@
        $site='    If Not ReadProjectedSectionEquations(solution, plane, pivot, offset, area, length, residual, good, field) Then Exit Function'
        Replace-Site $body $site (@'
    If IsArray(testPhaseProgress) Then solution = testPhaseProgress
'@+"`n"+$site)
    }
} else {
    $sourceText=Edit-Method 'TryAdvanceAfterCompression' {
        param($body)
        $site='    For phaseSweep = 1 To sweeps'
        $body=Replace-Site $body $site (@'
    Dim testPhaseProgress As Variant, testWarm As Boolean, testWarmSolved As Boolean, testWarmDone As Double
'@+"`n"+$site)
        $site='            For mode = 1 To 2'
        $body=Replace-Site $body $site ('            testPhaseProgress = Empty'+"`n"+$site)
        $site='                accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, width, _'+"`n"+
            '                    mAbsolute, mRelative, phaseIterations, fullSectionCorrection:=True, useStrainMetric:=(mode = 2), scaledTrustRegion:=(mode = 1))'
        Replace-Site $body $site (@'
                testWarm = (mode = 2 And IsArray(testPhaseProgress))
                accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, width, _
                    mAbsolute, mRelative, phaseIterations, fullSectionCorrection:=True, useStrainMetric:=(mode = 2), _
                    scaledTrustRegion:=(mode = 1), testPhaseProgress:=testPhaseProgress)
                If testWarm Then
                    testWarmDone = mBudget.ElapsedSeconds: testWarmSolved = accepted
                    If Not accepted And Not mBudget.IsExpired Then
                        mSolver.DiscardStep
                        field = forecast: current = 0#
'@+"`n"+$site+"`n"+@'
                    End If
                    testChannel = FreeFile
                    Open ThisWorkbook.Path & "\TestWarmMetricPhase.csv" For Append As #testChannel
                    Write #testChannel, mFields.Count, cut, width, Abs(CLng(testWarmSolved)), Abs(CLng(accepted)), _
                        current, testStart, testWarmDone, mBudget.ElapsedSeconds
                    Close #testChannel
                End If
'@)
    }
}
$sourceText
