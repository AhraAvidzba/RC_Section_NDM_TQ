# ДЛЯ ТЕСТОВ. Считает совпадения касательных при неизменной истории и физическом поле.
param([Parameter(Mandatory)][string]$Source)

$Source=$Source.Replace("`r`n","`n")
$marker='Private mTestForceHits As Long, mTestForceReads As Long'
$probe=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'TangentReuseProfile.txt')).Replace("`r`n","`n")
$split=$probe.IndexOf("' -------------------- ДЛЯ ТЕСТОВ --------------------",[StringComparison]::Ordinal)
if (!$Source.Contains($marker) -or $split -lt 0) { throw 'Не найдены объявления профиля касательных.' }
$Source=$Source.Replace($marker,$marker+"`n"+$probe.Substring(0,$split))
$marker='    Evaluate = EvaluateCore(field, withMatrix, useGradientTangent, recordTrial, consistentBranch, refinedBranch, forceEquationsOnly, centeredProbe)'
if (!$Source.Contains($marker)) { throw 'Не найден вызов сборки уравнений.' }
$before=@'
    Dim tangentProbeMode As Long, tangentCacheHits As Long
    If withMatrix And mUseSpatialHistory And Not recordTrial And Not mJointGradientBlend Then
        tangentProbeMode = ctmFull
        If consistentBranch Then tangentProbeMode = ctmFullBranchConsistent
        If refinedBranch Then tangentProbeMode = ctmRefinedBranchConsistent
        If centeredProbe Then tangentProbeMode = ctmCenteredProbe
        tangentProbeMode = tangentProbeMode + 1
        If forceEquationsOnly Then tangentProbeMode = tangentProbeMode + 16
        tangentCacheHits = mTestForceHits
    End If
'@
$after=@'
    If tangentProbeMode <> 0 And Evaluate Then _
        TestObserveTangentInput field, tangentProbeMode, mTestForceHits > tangentCacheHits, started
'@
$Source=$Source.Replace($marker,$before.Replace("`r`n","`n")+"`n"+$marker+"`n"+$after.Replace("`r`n","`n"))
return $Source+"`n"+$probe.Substring($split)
