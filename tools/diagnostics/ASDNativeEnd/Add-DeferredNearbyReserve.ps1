# ДЛЯ ТЕСТОВ. На соседних материальных целях откладывает дорогой прямоугольный резерв.
param([Parameter(Mandatory)][string]$Source, [switch]$AfterFirstFailure)

$Source = $Source.Replace("`r`n", "`n")

function Replace-Site([string]$Code, [string]$Before, [string]$After) {
    $Before = $Before.Replace("`r`n", "`n")
    if ($Code.Split([string[]]@($Before), [StringSplitOptions]::None).Length -ne 2) {
        throw "Не найдена единственная точка отложенной поправки: $Before"
    }
    return $Code.Replace($Before, $After.Replace("`r`n", "`n"))
}

$stockOrder = 'deferRectangular = (sweep = fsNearbyMaterial And nearbyReserveFailed)'
if ($Source.Contains($stockOrder)) {
    if ($AfterFirstFailure) { return $Source }
    $Source = Replace-Site $Source $stockOrder 'deferRectangular = (sweep = fsNearbyMaterial)'
    return (Replace-Site $Source '                    triedNearby = True' '                    triedNearby = False')
}

$defer = if ($AfterFirstFailure) { 'sweep = fsNearbyMaterial And testNearbyReserveFailed' } else { 'sweep = fsNearbyMaterial' }
$call = @'
                retryOriginalForecast:=(predictor = 2 And Not hadMaterialControl), stage:=stage, deferredSeed:=deferredSeed(cut))
'@
$changedCall = @'
                retryOriginalForecast:=(predictor = 2 And Not hadMaterialControl), stage:=stage, deferredSeed:=deferredSeed(cut), _
                deferRectangular:=({DEFER}))
'@
$changedCall = $changedCall.Replace('{DEFER}', $defer)
$Source = Replace-Site $Source $call $changedCall
if ($AfterFirstFailure) {
    $site = '    Dim sweep As EFieldSweep, interleave As Boolean, triedNearby As Boolean, middleCut As Long'
    $Source = Replace-Site $Source $site "$site`n    Dim testNearbyReserveFailed As Boolean, testBeforeReserve As Long, testDeferredCut As Long`n    testDeferredCut = -1"
    $site = "            solved = TryCorrection(phase, desiredCoordinate, guess, found, forecast, h, factor, selected, _`n" +
        "                affineForecast:=(predictor = 1), maximumCalls:=IIf(predictor = 2, 0, availableCalls(cut)), _`n" + $changedCall
    $Source = Replace-Site $Source $site "            testBeforeReserve = mRectangularAttempts`n$site"
    $tail = @'
            If Not solved And sweep = fsNearbyMaterial Then
                ' Откладываем повтор дорогой поправки в той же истории после одного отказа.
                If testNearbyReserveFailed Then testDeferredCut = cut
                If mRectangularAttempts > testBeforeReserve Then testNearbyReserveFailed = True
            End If
'@
    $Source = Replace-Site $Source $changedCall ($changedCall + "`n" + $tail)
}
if (!$AfterFirstFailure) {
    $Source = Replace-Site $Source '                    triedNearby = True' @'
                    ' Эти цели прошли только предварительный поиск. Поздний материальный проход сохраняет все поправки.
                    triedNearby = False
'@
} else {
    $site = '                If triedNearby And (cut = middleCut Or cut = middleCut + 1) Then GoTo NextCut'
    $Source = Replace-Site $Source $site ($site.Replace('triedNearby And', 'triedNearby And cut <> testDeferredCut And'))
}
$Source = Replace-Site $Source '        Optional ByVal stage As EFieldCorrectionStage = fcsUsual, Optional ByRef deferredSeed As Variant) As Boolean' @'
        Optional ByVal stage As EFieldCorrectionStage = fcsUsual, Optional ByRef deferredSeed As Variant, _
        Optional ByVal deferRectangular As Boolean = False) As Boolean
'@
$Source = Replace-Site $Source '    If Not TryCorrection And retryOriginalForecast And Not mBudget.IsExpired Then' @'
    If Not TryCorrection And retryOriginalForecast And Not mBudget.IsExpired Then
        If deferRectangular Then
            Dim testChannel As Long: testChannel = FreeFile
            Open ThisWorkbook.Path & "\TestDeferredNearbyReserve.tsv" For Append As #testChannel
            Print #testChannel, mFields.Count & vbTab & acceptedFactor & vbTab & h & vbTab & mBudget.ElapsedSeconds
            Close #testChannel
            GoTo ProfileFieldExit
        End If
'@
if (!$Source.Contains("ProfileFieldExit:`n")) { throw 'Отложенный резерв требует профиль фазовых поправок.' }
return $Source
