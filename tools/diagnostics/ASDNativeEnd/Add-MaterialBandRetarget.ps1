# ДЛЯ ТЕСТОВ. Сверяет пробу с фактически достигнутой деформацией внутри действующей полосы материала.
param([Parameter(Mandatory)][string]$Source)
$ErrorActionPreference = 'Stop'

$Source = $Source.Replace("`r`n", "`n")
$begin = $Source.IndexOf('Private Function TryRefineMaterialEvent(', [StringComparison]::Ordinal)
if ($begin -lt 0) { throw 'Не найдена прямая поправка материального события.' }
$end = $Source.IndexOf('End Function', $begin, [StringComparison]::Ordinal)
if ($end -lt 0) { throw 'Не найдена граница прямой поправки.' }
$body = $Source.Substring($begin, $end - $begin)
$site = '        If Not mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, candidate, solved, trial, width, _'
if ([regex]::Matches($body, [regex]::Escape($site)).Count -ne 1) {
    throw 'Не найдена проверка нового равновесия.'
}
$probe = @'
        ' Контрольное уравнение оценивает нагрузку при фактической деформации пробного поля.
        ' Остаётся та же точка и тот же предел. До приёмки повторно проверяются материал, равновесие и остаток.
        Dim actualUse As Double
        If Not material.TryValueAt(trial, actualUse) Then GoTo NextFraction
        If actualUse <= 0# Or actualUse > material.LimitValue Then GoTo NextFraction
        If Not mPolicy.IsMaterialStrainLocalized(actualUse / material.LimitValue) Then GoTo NextFraction
        material.SetTarget actualUse
'@
$body = $body.Replace($site, $probe.Replace("`r`n", "`n") + "`n" + $site)
$Source.Substring(0, $begin) + $body + $Source.Substring($end)
