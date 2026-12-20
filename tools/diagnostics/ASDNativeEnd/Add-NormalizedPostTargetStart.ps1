# ДЛЯ ТЕСТОВ. Сравнивает порядок двух штатных способов продолжения после заданного НДС.
param([Parameter(Mandatory)][string]$Source)

function Replace-SingleFragment([string]$Text, [string]$Before, [string]$After) {
    if ($Text.Split([string[]]@($Before), [StringSplitOptions]::None).Length -ne 2) {
        throw "Нет уникальной замены $Before"
    }
    return $Text.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Source = $Source.Replace("`r`n", "`n")
$site = '    Dim failedPrincipalDeparture As Boolean, provisionalPeakOutgrown As Boolean'
$Source = Replace-SingleFragment $Source $site @'
    Dim failedPrincipalDeparture As Boolean, provisionalPeakOutgrown As Boolean, testNormalizeFirst As Boolean
    ' Повтор использует альтернативный старт только для обычной истории User с целью lambda = 1.
    testNormalizeFirst = mCalibratedASD And Not mAutomaticIntegration And Not prepareJointArc And maximumLambda > 1# And _
        Not mBuildingQuadratureGuide And Not mFollowingQuadratureGuide
'@
$site = '        acceptedTrace, progress, AcceptedFields:=originalFields, relativeLambdaTolerance:=relativeLambdaTolerance, _'
$Source = Replace-SingleFragment $Source $site @'
        acceptedTrace, progress, normalizeInitialStep:=testNormalizeFirst, AcceptedFields:=originalFields, _
        relativeLambdaTolerance:=relativeLambdaTolerance, _
'@
if ($Source.Contains('selectTargetDeparture:=True, normalizedDeparture:=normalizedDeparture)')) {
    # В сборке с автоматическим выбором опыт принудительно задаёт нормированный старт и сохраняет действующий повтор.
    return Replace-SingleFragment $Source 'selectTargetDeparture:=True, normalizedDeparture:=normalizedDeparture)' `
        'selectTargetDeparture:=False, normalizedDeparture:=normalizedDeparture)'
}
$site = '        repeatedTrace, progress, Not useAcceptedSeeds And Not provisionalPeakOutgrown, repeatedFields, relativeLambdaTolerance, _'
$Source = Replace-SingleFragment $Source $site @'
        repeatedTrace, progress, Not useAcceptedSeeds And Not provisionalPeakOutgrown And Not (testNormalizeFirst And postTargetRetry), _
        repeatedFields, relativeLambdaTolerance, _
'@
$site = '    ElseIf postTargetRetry Then'
$Source = Replace-SingleFragment $Source $site @'
    ElseIf postTargetRetry And testNormalizeFirst Then
        retryDescription = "Повтор ASD по исходной пропорциональной истории до единицы, далее штатные силовые шаги. "
    ElseIf postTargetRetry Then
'@
return $Source
