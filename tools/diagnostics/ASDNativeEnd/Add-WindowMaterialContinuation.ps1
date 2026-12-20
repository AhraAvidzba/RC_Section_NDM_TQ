# -------------------- ДЛЯ ТЕСТОВ --------------------
# Испытывает материальный прогноз на последовательности штатных оконных шагов.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][int]$MaterialCalls
)

function Edit-Unique([string]$Text, [string]$Site, [string]$Replacement) {
    if ($Text.Split([string[]]@($Site), [StringSplitOptions]::None).Length -ne 2) {
        throw "Недоступна точка продолжения с материальным прогнозом: $Site"
    }
    return $Text.Replace($Site, $Replacement.Replace("`r`n", "`n"))
}

$Source = $Source.Replace("`r`n", "`n")
$site = '    Dim moved As Double, forward As Double' + "`n" + '    start = CLng(GeomMax(mVariableStart + 1, mFields.Count - (LONG_WINDOW - 1)))'
$Source = Edit-Unique $Source $site ('    Dim testMaterialForecastTried As Boolean' + "`n" + $site)
$site = @'
            ready = SolveWindowTrial(mode, phase, coordinate, width, guess, factor, current, field, calls, _
                (maximumWidth > WINDOW_WIDTH), arcCalls, arcNorm)
'@
$replacement = @'
            ready = False
            ' На первой ширине после поворота достаточно одной дополнительной попытки перед дорогой поправкой.
            If Not testMaterialForecastTried And cut = 0 And mWindowUseLastStep And mode <> wcOrdinary And calls > WINDOW_DIRECT_CALLS Then
                testMaterialForecastTried = True
                ready = TestTryWindowMaterialForecast(anchor, forecast, phase, coordinate, width, guess, factor, _
                    current, field, {MATERIAL_CALLS}, maximumWidth > WINDOW_WIDTH, Not splitArc, arcCalls, arcNorm)
                If ready Then mode = wcCombined
            End If
            If Not ready Then
                If mBudget.IsExpired Then Exit Function
                field = forecast: current = 0#
                ready = SolveWindowTrial(mode, phase, coordinate, width, guess, factor, current, field, calls, _
                    (maximumWidth > WINDOW_WIDTH), arcCalls, arcNorm)
            End If
'@
$Source = Edit-Unique $Source ($site.Replace("`r`n", "`n")) ($replacement.Replace('{MATERIAL_CALLS}', [string]$MaterialCalls))
$Source + "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestWindowMaterialContinuation.txt') -Raw -Encoding UTF8)
