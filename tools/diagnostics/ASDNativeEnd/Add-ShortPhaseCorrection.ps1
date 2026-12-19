# ДЛЯ ТЕСТОВ. Распределяет вычисления фазовой поправки между пробными длинами шага.
param([Parameter(Mandatory)][string]$Source)

$begin=$Source.IndexOf('Private Function TestAdvancePhaseOnly(', [StringComparison]::Ordinal)
if ($begin -lt 0) {throw 'Фазовая поправка отсутствует.'}
$end=$Source.IndexOf('End Function',$begin,[StringComparison]::Ordinal)
if ($end -lt 0) {throw 'Не найдена граница фазовой поправки.'}
$phase=$Source.Substring($begin,$end-$begin).Replace("`r`n","`n")
function Set-TestShortPhaseSource([string]$Anchor,[string]$Replacement) {
    if ($phase.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Изменилась точка испытания короткой фазовой поправки. $Anchor"
    }
    $phase.Replace($Anchor,$Replacement.Replace("`r`n","`n"))
}
$start=@'
    Dim phaseSweep As Long, sweeps As Long, phaseIterations As Long
    sweeps = 2
    If mPolicy.IsMaterialStrainLocalized(previousUse) Then sweeps = 1 ' Около материала сохраняем исходный порядок поправок.
    For phaseSweep = 1 To sweeps
    For cut = 0 To 3
'@
$phase=Set-TestShortPhaseSource '    For cut = 0 To 3' $start
$attempt=@'
        For mode = 1 To 2
            If phaseSweep = 2 And mode = 2 Then Exit For ' На этой плоскости метрическая поправка уже проверена.
            phaseIterations = 12
            If sweeps = 2 And phaseSweep = 1 And mode = 1 Then phaseIterations = 0 ' Нулевая квота оставляет шесть начальных проходов.
'@
$phase=Set-TestShortPhaseSource '        For mode = 1 To 2' $attempt
$anchor='mAbsolute, mRelative, 12, fullSectionCorrection:=True'
$phase=Set-TestShortPhaseSource $anchor $anchor.Replace(', 12,',', phaseIterations,')
$phase=Set-TestShortPhaseSource 'Abs(CLng(quadratic))' 'Abs(CLng(quadratic)), phaseSweep, phaseIterations'
$phase=Set-TestShortPhaseSource '    Next cut' ("    Next cut`n    Next phaseSweep")
$Source.Substring(0,$begin)+$phase+$Source.Substring($end)
