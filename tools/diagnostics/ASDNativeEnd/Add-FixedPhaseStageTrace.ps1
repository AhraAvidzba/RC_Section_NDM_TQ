# -------------------- ДЛЯ ТЕСТОВ --------------------
# Сохраняет ход вспомогательных стадий точной фазы без дополнительных сборок невязки.
param(
    [Parameter(Mandatory)][string]$Source,
    [switch]$ExtendFixedPhaseBudget,
    [switch]$ShortFirstFixedPhaseStage,
    [switch]$LimitFixedPhaseGrowth,
    [switch]$TraceStageForecasts,
    [switch]$UseBestFixedStageForecast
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
if ($TraceStageForecasts) {
    $site = '    Dim extrapolation As Double, pass As Long, i As Long, cap As Long, used As Long, solved As Boolean'
    if (!$Source.Contains($site)) { throw 'Недоступны локальные данные вспомогательной стадии.' }
    $Source = $Source.Replace($site, $site + "`n" +
        '    Dim testForecastNorm As Double, testCurrentBound As Double, testPreviousNorm As Double')
    $site = '        If extrapolation > 0# Then' + "`n"
    if (!$Source.Contains($site)) { throw 'Недоступна запись секущего прогноза.' }
    $Source = $Source.Replace($site,
        '        testForecastNorm = -1#: testCurrentBound = testPreviousNorm + (stage - reached) * initialNorm' + "`n" + $site)
    $site = '            If Not TryEvaluate(prediction, False, residual, unused) Then prediction = current'
    if (!$Source.Contains($site)) { throw 'Недоступно чтение остатка прогноза.' }
    $forecast = @'
            If TryEvaluate(prediction, False, residual, unused) Then
                testForecastNorm = MaximumResidual(residual)
            Else
                prediction = current
            End If
'@
    $Source = $Source.Replace($site, $forecast.Replace("`r`n", "`n"))
    $site = '            Write #testChannel, stage, mStageTolerance, cap, used, mTestStageNorm, Abs(CLng(solved))'
    $Source = $Source.Replace($site, $site + ', testForecastNorm, testCurrentBound')
    $site = '            previous = current: current = result: prior = reached: reached = stage'
    $Source = $Source.Replace($site, $site + "`n" + '            testPreviousNorm = mTestStageNorm')
}
if ($UseBestFixedStageForecast) {
    $site = 'Private mTestStageNorm As Double'
    $Source = $Source.Replace($site, $site + "`n" + 'Private mTestLastProjectedResidual() As Double')
    $site = '    mMapped = full: TryEvaluate = True'
    $Source = $Source.Replace($site, '    If mSpan = 1# Then mTestLastProjectedResidual = residual' + "`n" + $site)
    $site = '    Dim testForecastNorm As Double, testCurrentBound As Double, testPreviousNorm As Double'
    $Source = $Source.Replace($site, $site + "`n" +
        '    Dim testBaseResidual() As Double, testBaseNorm As Double, testForecastReady As Boolean')
    $site = '            If TryEvaluate(prediction, False, residual, unused) Then' + "`n" +
        '                testForecastNorm = MaximumResidual(residual)' + "`n" +
        '            Else' + "`n" + '                prediction = current' + "`n" + '            End If'
    if (!$Source.Contains($site)) { throw 'Недоступен выбор секущего прогноза по исходной невязке.' }
    $selection = @'
            testForecastReady = TryEvaluate(prediction, False, residual, unused)
            If mSpan = 1# And Not testForecastReady And evaluations + 2 < limit Then
                If ProjectTrial(prediction) Then
                    evaluations = evaluations + 1
                    testForecastReady = TryEvaluate(prediction, False, residual, unused)
                End If
            End If
            If testForecastReady Then
                testForecastNorm = MaximumResidual(residual)
                If mSpan = 1# Then
                    testBaseNorm = 0#
                    For i = 1 To UBound(testBaseResidual)
                        testBaseNorm = GeomMax(testBaseNorm, Abs(testBaseResidual(i) + (stage - reached) * mDefect(i)))
                    Next i
                    If testForecastNorm > testBaseNorm Then prediction = current
                End If
            Else
                prediction = current
            End If
'@
    $Source = $Source.Replace($site, $selection.Replace("`r`n", "`n"))
    $site = '            testPreviousNorm = mTestStageNorm'
    $Source = $Source.Replace($site, $site + "`n" + '            If mSpan = 1# Then testBaseResidual = mTestLastProjectedResidual')
    $site = '        testForecastNorm = -1#: testCurrentBound = testPreviousNorm + (stage - reached) * initialNorm'
    $Source = $Source.Replace($site, $site + "`n" + '        testBaseNorm = -1#')
    $site = '            Write #testChannel, stage, mStageTolerance, cap, used, mTestStageNorm, Abs(CLng(solved)), testForecastNorm, testCurrentBound'
    $Source = $Source.Replace($site, $site + ', testBaseNorm')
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
