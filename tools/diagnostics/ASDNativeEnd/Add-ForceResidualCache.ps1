# ДЛЯ ТЕСТОВ. Сравнивает запомненную силовую невязку со штатной сборкой.
param([Parameter(Mandatory)][string]$Newton, [switch]$Verify)

function Replace-SingleFragment([string]$Text, [string]$Before, [string]$After) {
    if ($Text.Split([string[]]@($Before), [StringSplitOptions]::None).Length -ne 2) {
        throw "Нет уникальной замены $Before"
    }
    return $Text.Replace($Before, $After)
}

$Newton=$Newton.Replace("`r`n","`n")
$site='Private mTestForceHits As Long, mTestForceReads As Long'
$state=@'
Private mTestResidualCache(1 To 48) As TForceTangent
Private mTestResidualRevision As Long, mTestResidualCount As Long, mTestResidualNext As Long
Private mTestResidualReads As Long, mTestResidualHits As Long, mTestResidualTangentHits As Long
Private mTestResidualChecks As Long, mTestResidualLookupSeconds As Double
'@
$Newton=Replace-SingleFragment $Newton $site ($site+"`n"+$state)
$site='    mForceCount = 0: mForceNext = 0'
$Newton=Replace-SingleFragment $Newton $site ($site+"`n"+'    mTestResidualCount = 0: mTestResidualNext = 0')
$site='    mSection.StartEquations field, mExternal, mResidual, mMatrix, withMatrix'
$lookup=@'
    Dim readResidual As Boolean, reuseResidual As Boolean, residualFromTangent As Boolean
    Dim savedResidual() As Double, savedResultants() As Double, lookupStarted As Double
    ' При запросе только напряжений флаги ветви касательной не влияют на собранные силы.
    readResidual = mCacheMaterialTrial And Not withMatrix And mUseSpatialHistory And forceEquationsOnly And Not recordTrial And _
                   Not centeredProbe And Not useGradientTangent And Not mJointGradientBlend
    If readResidual Then
        mTestResidualReads = mTestResidualReads + 1: lookupStarted = Timer
        reuseResidual = TestReadForceResidual(field, savedResidual, savedResultants, residualFromTangent)
        mTestResidualLookupSeconds = mTestResidualLookupSeconds + PerformanceElapsedSeconds(lookupStarted)
        If reuseResidual Then
            mTestResidualHits = mTestResidualHits + 1
            If residualFromTangent Then mTestResidualTangentHits = mTestResidualTangentHits + 1
            If Not TEST_VERIFY Then
                RequireWallTime
                mResidual = savedResidual: mTrialResultants = savedResultants
                mMaterialPoint = 0: mFailureCode = sfcNone
                EvaluateCore = True: Exit Function
            End If
        End If
    End If
'@
# Режим сверки выполняет обе сборки и проверяет каждое совпадение ключа.
$verifyToken=if ($Verify) {'True'} else {'False'}
$lookup=$lookup.Replace('TEST_VERIFY',$verifyToken)
$Newton=Replace-SingleFragment $Newton $site ($lookup+"`n"+$site)
$site='    If readTangent Then SaveForceTangent field'
$save=@'
    If readResidual Then
        If reuseResidual Then
            TestCheckForceResidual savedResidual, savedResultants
            mTestResidualChecks = mTestResidualChecks + 1
        Else
            TestSaveForceResidual field
        End If
    End If
'@
$Newton=Replace-SingleFragment $Newton $site ($site+"`n"+$save)
$site='    TryGuidedEquilibrium = True'+"`n"+"Finished:"
$Newton=Replace-SingleFragment $Newton $site ($site+"`n"+'    TestLogForceResidual mAcceptedRevision, acceptedLambda, increment, TryGuidedEquilibrium')
return $Newton+"`n"+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ForceResidualCache.txt'))
