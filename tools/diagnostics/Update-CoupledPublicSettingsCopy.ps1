# Переносит проверенные строки Config и Справки в отдельную копию пользовательской книги.
param([string]$Root='D:\CodexScratch\RC_Section_NDM_TQ\Gate1947ASDPublicIntegration_20261201')
$ErrorActionPreference='Stop'
$lab=(Resolve-Path -LiteralPath $Root).Path
if ($lab -ne 'D:\CodexScratch\RC_Section_NDM_TQ\Gate1947ASDPublicIntegration_20261201') {throw 'Неверный каталог частной сборки.'}
$compiled=Join-Path $lab 'docs\regression\Diagnostic.xlsm'
$output=Join-Path $lab 'workbook\output\RC_Section_NDM.xlsm'
$donor='D:\CodexScratch\RC_Section_NDM_TQ\Gate1932ASDPeakLinearization_20261130\docs\regression\Diagnostic.xlsm'
$proof=Get-Content -Raw -Encoding UTF8 (Join-Path $lab 'docs\regression\CodeUpdate.json')|ConvertFrom-Json
if ((Get-FileHash $compiled).Hash -cne $proof.WorkbookSHA256 -or (Get-FileHash $donor).Hash -cne '0BBDE87751F6D3ED7F2362874BAF93BDC707D0FD23A46DDB117948B36572BD2D') {throw 'Изменился исходник миграции.'}
if ((Get-FileHash $output).Hash -cne '1E6443C2CFDD0058FE5EA559D1D45A8E94CC5199A3ADE69149A06CD4265D8559') {throw 'Пользовательская копия уже была изменена.'}
$before=@(Get-Process Excel -ErrorAction SilentlyContinue|ForEach-Object Id)
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public class CoupledSettingsEditor{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
$app=$null;$book=$null;$template=$null;$ownedId=0;$ownedTicks=0;$finished=$false
$tempRoot=Join-Path $lab 'Temp'
$env:TEMP=$tempRoot;$env:TMP=$tempRoot
try {
    Copy-Item -LiteralPath $compiled -Destination $output -Force
    $app=New-Object -ComObject Excel.Application
    [uint32]$identity=0
    [void][CoupledSettingsEditor]::GetWindowThreadProcessId([IntPtr]$app.Hwnd,[ref]$identity)
    if (!$identity -or $before -contains [int]$identity) {throw 'Не определён отдельный процесс Excel.'}
    $ownedId=[int]$identity;$ownedTicks=(Get-Process -Id $ownedId).StartTime.ToUniversalTime().Ticks
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.EnableEvents=$false;$app.AutomationSecurity=3
    $book=$app.Workbooks.Open($output,0,$false)
    if ($book.ReadOnly) {throw 'Копия открылась только для чтения.'}
    $template=$app.Workbooks.Open($donor,0,$true)
    $c=$book.Worksheets.Item('Config');$g=$book.Worksheets.Item('Справка')
    $tc=$template.Worksheets.Item('Config');$tg=$template.Worksheets.Item('Справка')
    if ($app.WorksheetFunction.CountA($c.Range('A156:E162')) -or $app.WorksheetFunction.CountA($g.Range('A1908:F1925'))) {throw 'Область добавления занята.'}
    $tc.Range('A156:E162').Copy($c.Range('A156:E162'))
    $tg.Range('A1908:F1925').Copy($g.Range('A1908:F1925'))
    for($row=156;$row -le 162;$row++) {$c.Rows.Item($row).RowHeight=$tc.Rows.Item($row).RowHeight}
    for($row=1908;$row -le 1925;$row++) {$g.Rows.Item($row).RowHeight=$tg.Rows.Item($row).RowHeight}
    for($row=157;$row -le 162;$row++) {
        $dst=$c.Cells.Item($row,5);$src=$tc.Cells.Item($row,5)
        $target=[string]$src.Hyperlinks.Item(1).SubAddress
        if ($target -notmatch "^'?Справка'?!A19[0-9][0-9]$") {throw 'Неверная локальная ссылка справки.'}
        $dst.Hyperlinks.Delete()
        [void]$c.Hyperlinks.Add($dst,'',$target,[Type]::Missing,[string]$src.Value2)
    }
    $book.Names.Item('rngSystemSettings').RefersTo='=Config!$A$3:$E$162'
    $g.PageSetup.PrintArea='$A$1:$F$1925'
    $app.CutCopyMode=$false
    $template.Close($false);$template=$null
    $book.Save();$book.Close($false);$book=$null
    $finished=$true
} finally {
    if($template){$template.Close($false)}
    if($book){$book.Close($false)}
    foreach($part in @($src,$dst,$c,$g,$tc,$tg)){if($part){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($part)}}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
    if ($ownedId) {
        $deadline=[DateTime]::UtcNow.AddSeconds(12)
        do {
            $proc=Get-Process -Id $ownedId -ErrorAction SilentlyContinue
            if (!$proc -or $proc.StartTime.ToUniversalTime().Ticks -ne $ownedTicks) {break}
            Start-Sleep -Milliseconds 200
        } while ([DateTime]::UtcNow -lt $deadline)
        $absent=(!$proc -or $proc.StartTime.ToUniversalTime().Ticks -ne $ownedTicks)
        [ordered]@{Saved=$finished;PID=$ownedId;Ticks=[string]$ownedTicks;Absent=$absent;SHA256=(Get-FileHash $output).Hash}|ConvertTo-Json|Set-Content -Encoding utf8 -LiteralPath (Join-Path $lab 'SettingsMigrationClosure.json')
        if(!$absent){throw 'Ожидается закрытие собственного Excel после миграции.'}
    }
}
