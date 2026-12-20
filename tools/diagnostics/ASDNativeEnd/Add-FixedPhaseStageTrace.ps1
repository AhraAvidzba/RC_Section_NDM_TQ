# -------------------- ДЛЯ ТЕСТОВ --------------------
# Сохраняет ход вспомогательных стадий точной фазы без дополнительных сборок невязки.
param(
    [Parameter(Mandatory)][string]$Source,
    [switch]$ExtendFixedPhaseBudget,
    [switch]$ShortFirstFixedPhaseStage,
    [switch]$LimitFixedPhaseGrowth
)

$Source = $Source.Replace("`r`n", "`n")
$patches = @(
    @{
        Site = 'Private mOrthogonalTrust As Boolean, mPhaseReflector() As Double'
        Addition = 'Private mTestStageNorm As Double'
    }
    @{
        Site = '        old = MaximumResidual(residual)'
        Addition = '        mTestStageNorm = old'
    }
    @{
        Site = '            solution = trial'
        Addition = '            mTestStageNorm = actual'
    }
    @{
        Site = '        evaluations = evaluations + used'
        Addition = @'
        If mSpan = 1# Then
            Dim testChannel As Long: testChannel = FreeFile
            Open ThisWorkbook.Path & "\TestFixedPhaseStages.csv" For Append As #testChannel
            Write #testChannel, stage, mStageTolerance, cap, used, mTestStageNorm, Abs(CLng(solved))
            Close #testChannel
        End If
'@
    }
)
foreach ($patch in $patches) {
    $site = "`n" + $patch.Site + "`n"
    if ($Source.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
        throw "Недоступна точка записи вспомогательной стадии: $($patch.Site)"
    }
    $Source = $Source.Replace($site, $site + $patch.Addition.Replace("`r`n", "`n") + "`n")
}
$site = '        solved = CorrectArc(prediction, cap, result, used)'
$Source = $Source.Replace($site, '        mTestStageNorm = -1#' + "`n" + $site)
if ($ExtendFixedPhaseBudget) {
    $site = '        If stage < 1# Then cap = CLng(GeomMin(cap, STAGE_CALLS))'
    if (!$Source.Contains($site)) { throw 'Недоступна граница вычислений вспомогательной стадии.' }
    $Source = $Source.Replace($site, '        If stage < 1# Then cap = CLng(GeomMin(cap, IIf(mSpan = 1#, 128, STAGE_CALLS)))')
}
if ($ShortFirstFixedPhaseStage) {
    $site = '    previous = initial: current = initial: fraction = FIRST_STAGE'
    if (!$Source.Contains($site)) { throw 'Недоступна первая доля снятия невязки.' }
    $Source = $Source.Replace($site, $site + "`n" + '    If mSpan = 1# Then fraction = 0.125')
}
if ($LimitFixedPhaseGrowth) {
    $site = '            If Not restrictStageGrowth Or used <= DIRECT_CALLS Then fraction = GeomMin(0.5, 1.5 * fraction)'
    if (!$Source.Contains($site)) { throw 'Недоступен регулятор доли снятия невязки.' }
    $Source = $Source.Replace($site, $site.Replace('Not restrictStageGrowth', '(Not restrictStageGrowth And mSpan <> 1#)'))
}
$Source
