# ДЛЯ ТЕСТОВ. На соседних материальных целях откладывает дорогой прямоугольный резерв.
param([Parameter(Mandatory)][string]$Source)

$Source = $Source.Replace("`r`n", "`n")

function Replace-Site([string]$Code, [string]$Before, [string]$After) {
    $Before = $Before.Replace("`r`n", "`n")
    if ($Code.Split([string[]]@($Before), [StringSplitOptions]::None).Length -ne 2) {
        throw "Не найдена единственная точка отложенной поправки: $Before"
    }
    return $Code.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Source = Replace-Site $Source @'
                retryOriginalForecast:=(predictor = 2 And Not hadMaterialControl), stage:=stage, deferredSeed:=deferredSeed(cut))
'@ @'
                retryOriginalForecast:=(predictor = 2 And Not hadMaterialControl), stage:=stage, deferredSeed:=deferredSeed(cut), _
                deferRectangular:=(sweep = fsNearbyMaterial))
'@
$Source = Replace-Site $Source '                    triedNearby = True' @'
                    ' Эти цели прошли только предварительный поиск. Поздний материальный проход сохраняет все поправки.
                    triedNearby = False
'@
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
