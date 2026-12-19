# ДЛЯ ТЕСТОВ. Сохраняет спектр исходной итерации и исключает пробы, где знаки заведомо сохраняются.
param([Parameter(Mandatory)][string]$Source, [switch]$Check)
$site='    Dim touched() As Boolean, count As Long, pass As Long, best() As Double, bestScore As Double, bestRatio As Double'
$source=Replace-SingleFragment $Source $site ($site+[Environment]::NewLine+
    '    Dim originStress() As Double, originSpectrum() As Double, originRead() As Byte, originCached As Boolean')
$site='        If guard And ratio < 0.1 Then'
$body=@'
            If Not sameOrigin Or Not originCached Then
                ReDim originStress(1 To 6, 1 To mSection.ConcretePointCount, -1 To 1)
                ReDim originSpectrum(1 To 3, 1 To mSection.ConcretePointCount, -1 To 1)
                ReDim originRead(1 To mSection.ConcretePointCount, -1 To 1)
                originCached = True
            End If
'@
$source=Replace-SingleFragment $source $site ($site+[Environment]::NewLine+$body)
# После шага к новому полю первое чтение знаков должно забыть кэш даже при отсутствии плохой пробы.
$site='        sameOrigin = (nextScore >= score)'
$source=Replace-SingleFragment $source $site ($site+[Environment]::NewLine+'        If Not sameOrigin Then originCached = False')
$site='                measuredOK = TestConeFaces(x, trial, stepSize, planes, bounds, count, touched)'
$source=Replace-SingleFragment $source $site (@'
                measuredOK = TestScreenedConeFaces(x, trial, stepSize, planes, bounds, count, touched, _
                    originStress, originSpectrum, originRead)
'@.TrimEnd())
$module=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'PrincipalConeScreen.txt'))
if (!$Check) {$module=Replace-SingleFragment $module 'Const CHECK_SCREEN As Boolean = True' 'Const CHECK_SCREEN As Boolean = False'}
return $source+[Environment]::NewLine+$module
