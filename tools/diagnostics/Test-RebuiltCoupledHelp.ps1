# ДЛЯ ТЕСТОВ. Сверяет ссылки и тексты численных настроек с каталогом в повторно открытой книге Excel.
param([Parameter(Mandatory=$true)][string]$WorkbookPath,[Parameter(Mandatory=$true)][string]$ReportPath)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../build_workbook/SettingsCatalog.ps1')
$path=(Resolve-Path -LiteralPath $WorkbookPath).Path
$sourceHash=(Get-FileHash -LiteralPath $path).Hash
$before=@(Get-Process Excel -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$all=@(Get-SettingsInstructionCatalog -IncludeDedicatedSections)
$general=@(Get-SettingsInstructionCatalog)
$entries=@(Get-CoupledNumericalGuideEntries)
$registry=@(Get-SystemSettingsCatalog | Where-Object Name -ceq 'CoupledNumericalSettings')[0].Rows
if ($entries.Count -ne $registry.Count -or $all.Count -ne $general.Count+$entries.Count) { throw 'Разбиение каталога справки неполно.' }
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class RebuiltHelpWindow { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr handle, out uint id); }'
# Ограничивает время жизни всех COM-ссылок на листы и ячейки рамками проверки.
function Test-SavedNumericalLinks($book) {
    $settings=$book.Names.Item('rngSystemSettings').RefersToRange
    $guide=$book.Worksheets.Item('Справка')
    $rows=$settings.Value2
    $records=@()
    $nextRow=0
    for ($i=0;$i -lt $entries.Count;$i++) {
        $key=$entries[$i].Key
        $inputRows=@(for ($j=2;$j -le $rows.GetLength(0);$j++) { if ($rows[$j,1] -ceq $key) { $j } })
        if ($inputRows.Count -ne 1 -or $registry[$i][0] -cne $key) { throw "Нарушена уникальность или порядок Config для $key" }
        $link=$settings.Cells.Item($inputRows[0],5)
        if ($link.Hyperlinks.Count -ne 1) { throw "Нет единственной ссылки для $key" }
        $target=[string]$link.Hyperlinks.Item(1).SubAddress
        if ($target -cnotmatch "^'?Справка'?!A([1-9][0-9]*)$") { throw "Некорректный адрес ссылки $target для $key" }
        $row=[int]$Matches[1]
        if ($i -eq 0) {
            $headingRow=$row-1
            if ($guide.Cells.Item($headingRow,1).Value2 -cne 'Численные настройки связанного расчёта') { throw 'Нарушено положение заголовка блока.' }
        } elseif ($row -ne $nextRow) { throw "Нарушен порядок абзацев для $key" }
        $text=@(Get-SettingInstructionLines $key '')
        if ($text.Count -ne 1 -or $text[0] -cne $entries[$i].Text) { throw "Ошибка общего каталога для $key" }
        $lines=@(Split-GuideParagraphRows $text[0])
        for ($j=0;$j -lt $lines.Count;$j++) {
            if ($guide.Cells.Item($row+$j,1).Value2 -cne $lines[$j]) { throw "Изменился текст $key в строке $($row+$j)" }
        }
        $nextRow=$row+$lines.Count
        $records+= [ordered]@{Key=$key;Config=$link.Address(0,0);Target=$target;TextRows=$lines.Count;ExactText=$true}
    }
    $calc=$book.Worksheets.Item('Расчет')
    $filterRanges=@(foreach ($name in $calc.Names) {
        if ($name.Name -match '!(_xlnm\.)?_FilterDatabase$') {
            [ordered]@{Name=[string]$name.Name;Address=$name.RefersToRange.Address();Sheet=[string]$name.RefersToRange.Worksheet.Name;Visible=[bool]$name.Visible}
        }
    })
    $activeFilter=$calc.AutoFilter
    $notes=@(foreach ($note in $settings.Worksheet.Comments) { [ordered]@{Name=[string]$note.Shape.Name;Cell=$note.Parent.Address()} })
    $page=$guide.PageSetup
    return [ordered]@{ConfigRange=$settings.Address();HeadingRow=$headingRow;LastTextRow=$nextRow-1;PrintArea=$page.PrintArea;Links=$records
        Header=@($page.LeftHeader,$page.CenterHeader,$page.RightHeader);Footer=@($page.LeftFooter,$page.CenterFooter,$page.RightFooter)
        Notes=$notes;FilterNames=$filterRanges;AutoFilterMode=[bool]$calc.AutoFilterMode;FilterMode=[bool]$calc.FilterMode
        AutoFilterRange=if ($null -ne $activeFilter) {$activeFilter.Range.Address()} else {$null}}
}
$app=$null;$book=$null;$ownedPid=0;$ownedStart=0
$report=[ordered]@{Status='FAIL';SHA256=$sourceHash;Catalog=$all.Count;General=$general.Count;Dedicated=$entries.Count}
try {
    $app=New-Object -ComObject Excel.Application
    [uint32]$excelPid=0
    [void][RebuiltHelpWindow]::GetWindowThreadProcessId([IntPtr]$app.Hwnd,[ref]$excelPid)
    if (!$excelPid -or $excelPid -in $before) { throw 'Не подтверждён отдельный экземпляр Excel.' }
    $worker=Get-Process -Id $excelPid
    if ($worker.ProcessName -ine 'EXCEL') { throw 'Не подтверждён процесс Excel.' }
    $ownedPid=$worker.Id;$ownedStart=$worker.StartTime.ToUniversalTime().Ticks
    $report.OwnedPID=$ownedPid;$report.StartTicksUTC=[string]$ownedStart
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.EnableEvents=$false;$app.AutomationSecurity=3
    $book=$app.Workbooks.Open($path,0,$true)
    if (!$book.ReadOnly) { throw 'Книга должна быть открыта только для чтения.' }
    $report.ReadOnly=$book.ReadOnly
    $report.Guide=Test-SavedNumericalLinks $book
    $report.NativeComponents=$book.VBProject.VBComponents.Count
    $report.Status='PASS'
} catch {
    $report.Error=$_.Exception.Message
    throw
} finally {
    if ($book) { $book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) }
    if ($ownedPid) { $app.Quit() }
    if ($app) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
    if ($ownedPid) { [void]$worker.WaitForExit(5000);$report.OwnedExcelExited=$worker.HasExited }
    $report.SavedHashUnchanged=(Get-FileHash -LiteralPath $path).Hash -ceq $sourceHash
    if (!$report.OwnedExcelExited -or !$report.SavedHashUnchanged) { $report.Status='FAIL' }
    $report | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $ReportPath -Encoding UTF8
}
if ($report.Status -cne 'PASS') { throw 'Не выполнены постусловия нативной проверки справки.' }
