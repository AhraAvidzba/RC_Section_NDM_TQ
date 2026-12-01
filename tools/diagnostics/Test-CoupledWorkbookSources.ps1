# -------------------- ДЛЯ ТЕСТОВ --------------------
# Сверяет фактические тела выбранных компонентов частной книги с исходниками.
# Открывает книгу только для чтения, не импортирует код и не запускает макросы.
param(
    [Parameter(Mandatory=$true)][string]$WorkbookPath,
    [Parameter(Mandatory=$true)][string]$OutputPath,
    [string[]]$ComponentNames=@('CCoupledConcreteResponse','CCoupledASDStrainLimits','CCoupledASDTangent')
)
$ErrorActionPreference='Stop'
# -------------------- ДЛЯ ТЕСТОВ --------------------
# Нормализует только регистр идентификаторов; строки и комментарии остаются точными.
function TestCanonicalCode([string]$text) {
    [regex]::Replace($text,'"(?:""|[^"])*"|''[^\r\n]*|\b[A-Za-z_][A-Za-z_0-9]*\b',{
        param($match)
        if ($match.Value.StartsWith('"') -or $match.Value.StartsWith("'")) {return $match.Value}
        return $match.Value.ToLowerInvariant()
    })
}
$root=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../..')).Path
$scratch=[IO.Path]::GetFullPath('D:/CodexScratch/RC_Section_NDM_TQ')+[IO.Path]::DirectorySeparatorChar
$source=(Resolve-Path -LiteralPath $WorkbookPath).Path
$output=[IO.Path]::GetFullPath($OutputPath)
if (-not $source.StartsWith($scratch,[StringComparison]::OrdinalIgnoreCase) -or
    -not $output.StartsWith($scratch,[StringComparison]::OrdinalIgnoreCase)) {
    throw 'Чтение и экспорт этой проверки разрешены только внутри собственного тестового каталога на D.'
}
if (Test-Path -LiteralPath $output) {throw 'Каталог доказательств уже существует.'}
[void][IO.Directory]::CreateDirectory($output)
$before=(Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
$excel=$null;$book=$null;$ownedPid=0;$ownedTicks=0;$records=@()
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public static class TestCoupledSourceWindow{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr hWnd,out uint id);}'
try {
    $excel=New-Object -ComObject Excel.Application
    $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.AutomationSecurity=3;$excel.EnableEvents=$false
    [uint32]$id=0;[void][TestCoupledSourceWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$id)
    $ownedPid=[int]$id;$ownedTicks=(Get-Process -Id $ownedPid).StartTime.ToUniversalTime().Ticks
    $book=$excel.Workbooks.Open($source,0,$true)
    if (-not $book.ReadOnly) {throw 'Не подтверждено открытие только для чтения.'}
    foreach ($name in $ComponentNames) {
        $files=@(Get-ChildItem -LiteralPath (Join-Path $root 'src') -Recurse -File -Filter ($name+'.*'))
        if ($files.Count -ne 1) {throw ('Ожидался один исходник компонента '+$name)}
        $module=$book.VBProject.VBComponents.Item($name).CodeModule
        $actual=$module.Lines(1,$module.CountOfLines).Replace("`r`n","`n").TrimEnd()
        $expected=[IO.File]::ReadAllText($files[0].FullName).Replace("`r`n","`n")
        $start=$expected.IndexOf('Option Explicit')
        if ($start -lt 0) {throw ('Не найдено начало тела '+$name)}
        $expected=$expected.Substring($start).TrimEnd()
        [IO.File]::WriteAllText((Join-Path $output ($name+'.Book.txt')),$actual,(New-Object Text.UTF8Encoding($false)))
        [IO.File]::WriteAllText((Join-Path $output ($name+'.Source.txt')),$expected,(New-Object Text.UTF8Encoding($false)))
        $records+=[pscustomobject]@{Component=$name;Equal=($actual -ceq $expected);
            EqualIdentifierCase=(TestCanonicalCode $actual) -ceq (TestCanonicalCode $expected);
            Source=$files[0].FullName;BookLines=$module.CountOfLines}
    }
    $book.Close($false);$book=$null
} finally {
    if ($book) {$book.Close($false)}
    if ($excel) {$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
    if ($ownedPid) {
        $owned=Get-Process -Id $ownedPid -ErrorAction SilentlyContinue
        if ($owned -and $owned.ProcessName -eq 'EXCEL' -and $owned.StartTime.ToUniversalTime().Ticks -eq $ownedTicks) {
            Stop-Process -Id $ownedPid -Force
        }
    }
}
$after=(Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
if ($after -ne $before) {throw 'Исходная книга изменилась во время чтения.'}
$proof=@{Workbook=$source;WorkbookSHA256=$after;SourceUnchanged=$true;OwnedPid=$ownedPid;OwnedStartTicks=$ownedTicks;Components=$records}
$proof | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $output 'Proof.json') -Encoding UTF8
$records | Format-Table Component,Equal,EqualIdentifierCase,BookLines
