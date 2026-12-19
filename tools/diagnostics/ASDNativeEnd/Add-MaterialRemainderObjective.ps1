# ДЛЯ ТЕСТОВ. Включает остаток до предельной деформации в цель материального уточнения.
param([Parameter(Mandatory)][string]$Source)

function Set-TestRemainderSource([string]$Text,[string]$Anchor,[string]$Replacement) {
    if ($Text.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Изменилась точка расчёта остатка до предельной деформации. $Anchor"
    }
    $Text.Replace($Anchor,$Replacement)
}
$begin=$Source.IndexOf('Friend Function TryPrepareMaterialAdjoint(', [StringComparison]::Ordinal)
if ($begin -lt 0) {throw 'Нет подготовки материальной поправки.'}
$end=$Source.IndexOf('End Function',$begin,[StringComparison]::Ordinal)
if ($end -lt 0) {throw 'Не найдена граница подготовки материальной поправки.'}
$body=$Source.Substring($begin,$end-$begin)
$site='ByRef strainTolerance As Double) As Boolean'
$body=Set-TestRemainderSource $body $site ('ByRef strainTolerance As Double, _'+[Environment]::NewLine+
    '        ByVal current As Double, ByVal prior As Double, ByVal remainderSlope As Double, ByRef objective As Double) As Boolean')
$site='    Dim residual() As Double, cap As Double, norm As Double, total As Double, margin As Double, control As Double'
$body=Set-TestRemainderSource $body $site ($site+', difference As Double, normalizedSlope As Double')
$site='    reducedSize = size - GAUGE_COUNT: count = weak + 6: variables = reducedSize + weak'
$body=Set-TestRemainderSource $body $site ($site+' + 1')
$body=Set-TestRemainderSource $body '2 * count + weak + 2), bounds(1 To 2 * count + weak + 2)' '2 * count + weak + 4), bounds(1 To 2 * count + weak + 4)'
$site='    TryPrepareMaterialAdjoint = True'
$objective=@'
    ' При фиксированной материальной цели остаток пропорционален |lambda - prior|.
    ' Дополнительная переменная — уменьшение этого модуля в координатах множителя.
    difference = (current - prior) / mHybridScales(size)
    normalizedSlope = remainderSlope * mHybridScales(size) / (cap * total)
    objective = 1# + normalizedSlope * Abs(difference)
    weighted(variables, 1) = -normalizedSlope
    widths(variables) = -1#
    planes(reducedSize, row + 2) = 1#: planes(reducedSize, row + 3) = -1#
    planes(variables, row + 2) = 1#: planes(variables, row + 3) = 1#
    bounds(row + 2) = Abs(difference) - difference: bounds(row + 3) = Abs(difference) + difference
'@
$body=Set-TestRemainderSource $body $site ($objective+[Environment]::NewLine+$site)
$Source=$Source.Substring(0,$begin)+$body+$Source.Substring($end)

$begin=$Source.IndexOf('Friend Function TryMaterialAdjointDirection(', [StringComparison]::Ordinal)
if ($begin -lt 0) {throw 'Нет решения материальной поправки.'}
$end=$Source.IndexOf('End Function',$begin,[StringComparison]::Ordinal)
if ($end -lt 0) {throw 'Не найдена граница решения материальной поправки.'}
$body=$Source.Substring($begin,$end-$begin)
$body=Set-TestRemainderSource $body 'ByVal signCount As Long) As Boolean' 'ByVal signCount As Long, ByVal objective As Double) As Boolean'
$body=Set-TestRemainderSource $body '    origin(1) = 1#' '    origin(1) = objective'
$Source.Substring(0,$begin)+$body+$Source.Substring($end)
