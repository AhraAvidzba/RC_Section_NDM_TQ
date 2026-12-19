# ДЛЯ ТЕСТОВ. Сравнивает подшаги одной абсолютной длины после восстановления истории.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][ValidateRange(0.01,1)][double]$Share
)

$sourceText = $Source.Replace("`r`n", "`n")
function Replace-Site([string]$Body, [string]$Anchor, [string]$Replacement) {
    if ($Body.Split([string[]]@($Anchor), [StringSplitOptions]::None).Length -ne 2) {
        throw "Ожидалась одна точка правки. $Anchor"
    }
    $Body.Replace($Anchor, $Replacement.Replace("`r`n", "`n"))
}

$anchor = 'Private mPhaseAfterCompression As Boolean'
$sourceText = Replace-Site $sourceText $anchor ($anchor + "`n" + 'Private mTestNominalPhaseWidth As Double')
$anchor = '    Dim phaseSweep As Long, sweeps As Long, phaseIterations As Long'
$shareText = $Share.ToString('0.################', [Globalization.CultureInfo]::InvariantCulture)
$sourceText = Replace-Site $sourceText $anchor (@'
    ' Назначаем одну физическую ширину от восстановленного состояния. Корректор может сократить пробу.
'@ + "`n    If mTestNominalPhaseWidth = 0# Then mTestNominalPhaseWidth = spacing * $shareText`n" + $anchor)
Replace-Site $sourceText '            share = 0.5 ^ cut: width = spacing * share: coordinate = origin + width' @'
            width = mTestNominalPhaseWidth * 0.5 ^ cut: share = width / spacing: coordinate = origin + width
'@
