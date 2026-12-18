# ДЛЯ ТЕСТОВ. Сокращает копирование состояния для одношаговых проб касательной ASD.
param([Parameter(Mandatory)][string]$Concrete, [Parameter(Mandatory)][string]$Newton, [switch]$Verify)
$Concrete=$Concrete.Replace("`r`n","`n")
$Newton=$Newton.Replace("`r`n","`n")
$site='Private mPreferSpectralTangent As Boolean'
$Concrete=Replace-SingleFragment $Concrete $site ($site+"`n"+'Private mTestCompactProbes As Long, mTestCompactChecks As Long')
$site='    Dim stressOnlyProbe As Boolean'
$Concrete=Replace-SingleFragment $Concrete $site ($site+', compactBranch As Boolean')
$site=@'
    If mode = ctmCenteredProbe And Not mGuideIntegration And Not mASDFlow Is Nothing Then
        stressOnlyProbe = mASDFlow.UsesNativeSingleUpdate
        If stressOnlyProbe Then
'@
$begin=@'
    If Not mGuideIntegration And Not mASDFlow Is Nothing Then
        If mASDFlow.UsesNativeSingleUpdate Then
            stressOnlyProbe = (mode = ctmCenteredProbe)
            compactBranch = (branchConsistent And baseSubsteps = 1)
        End If
        If stressOnlyProbe Or compactBranch Then
'@
$Concrete=Replace-SingleFragment $Concrete ($site.TrimEnd().Replace("`r`n","`n")) ($begin.TrimEnd().Replace("`r`n","`n"))
foreach($side in 'plus','minus'){
    $site=('                    Else'+"`n"+'                        {0}Ok = UpdateWithSubsteps(perturbed, mHistory(point, mCommitted), scratch, {0}, unused, sideSubsteps)') -f $side
    $branch=@'
                    ElseIf compactBranch Then
                        {0}Ok = TestCompactBranchProbe(perturbed, mHistory(point, mCommitted), priorStrain, priorEffective, _
                            {0}, effective, unusedPlastic, scratch, sideSubsteps)
'@
    $Concrete=Replace-SingleFragment $Concrete $site (($branch.TrimEnd() -f $side)+"`n"+$site)
}
$verifyToken=if ($Verify) {'True'} else {'False'}
$fragment=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'CompactBranchProbe.txt'))
$Concrete+="`n"+$fragment.Replace('TEST_VERIFY_COMPACT',$verifyToken)
$site='    TryGuidedEquilibrium = True'+"`n"+"Finished:"
$Newton=Replace-SingleFragment $Newton $site ($site+"`n"+'    TestLogCompactBranch mAcceptedRevision, acceptedLambda')
$logger=@'
' ДЛЯ ТЕСТОВ. Суммирует пробы трёх станций после завершения полевой поправки.
Private Sub TestLogCompactBranch(ByVal revision As Long, ByVal factor As Double)
    If Not mUseSpatialHistory Or Not HasPrincipalBoundaries Then Exit Sub
    Dim side As Long, probes As Long, checks As Long, total As Long, verified As Long, channel As Long
    Dim response As CCoupledReinforcedResponse, concrete As CCoupledConcreteResponse
    For side = -1 To 1
        Set response = YieldResponse(side): Set concrete = response.OutputConcrete
        If Not concrete Is Nothing Then
            concrete.TestReadCompactBranchCounts probes, checks
            total = total + probes: verified = verified + checks
        End If
    Next side
    channel = FreeFile
    Open ThisWorkbook.Path & "\TestCompactBranch.tsv" For Append As #channel
    Print #channel, revision & vbTab & factor & vbTab & total & vbTab & verified
    Close #channel
End Sub
'@
$Newton+="`n"+$logger
return @{Concrete=$Concrete;Newton=$Newton}
