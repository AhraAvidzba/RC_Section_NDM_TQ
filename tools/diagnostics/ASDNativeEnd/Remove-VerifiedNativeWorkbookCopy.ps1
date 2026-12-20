# ДЛЯ ТЕСТОВ. Удаляет закрытую копию источника, оставляя поля и протокол расчёта.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$SeriesRoot,
    [Parameter(Mandatory)][string]$CaseDirectory,
    [switch]$RecordedReplay
)

$ErrorActionPreference = 'Stop'
$root = Get-Item -LiteralPath (Resolve-Path -LiteralPath $SeriesRoot).Path
$case = Get-Item -LiteralPath (Resolve-Path -LiteralPath $CaseDirectory).Path
if (!$case.FullName.StartsWith($root.FullName + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Каталог расчёта находится вне серии.'
}
for ($directory = $case; $null -ne $directory -and $directory.FullName.Length -ge $root.FullName.Length; $directory = $directory.Parent) {
    if ($directory.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Путь к копии проходит через ссылку.' }
}
$copy = Get-Item -LiteralPath (Join-Path $case.FullName 'Route.xlsm')
if ($copy.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Копия книги является ссылкой.' }
$original = (Resolve-Path -LiteralPath $Source).Path
if ($copy.FullName -eq $original) { throw 'Выбран исходник вместо копии.' }
$evidence = if ($RecordedReplay) { 'TestReplayInput.bin', 'TestRecordedWorksheetFields.tsv' } else { 'TestAcceptedBranch.bin' }
foreach ($file in @($evidence) + 'RC_Section_NDM_execution_report.txt') {
    if (!(Test-Path -LiteralPath (Join-Path $case.FullName $file) -PathType Leaf)) { throw "Отсутствует результат $file." }
}
$owner = Get-Content -LiteralPath (Join-Path $case.FullName 'OwnedExcel.json') -Raw | ConvertFrom-Json
$run = Get-Content -LiteralPath (Join-Path $case.FullName 'NativeRun.json') -Raw | ConvertFrom-Json
if (!$run.ReadOnly -or $owner.Workbook -ne $copy.FullName -or $run.OwnerPID -ne $owner.PID) {
    throw 'Протоколы не подтверждают владение копией, открытой для чтения.'
}
if ($RecordedReplay) {
    $replayInput = Join-Path $case.FullName 'TestReplayInput.bin'
    if (!$run.ReplayInputSHA256 -or $run.ReplayInputSHA256 -ne (Get-FileHash -LiteralPath $replayInput).Hash) {
        throw 'Переданная история отличается от проверенной.'
    }
    $reader = [IO.BinaryReader]::new([IO.File]::OpenRead($replayInput))
    try { $count = $reader.ReadInt32() } finally { $reader.Dispose() }
    $table = Join-Path $case.FullName 'TestRecordedWorksheetFields.tsv'
    if ($count -le 0 -or [IO.File]::ReadAllLines($table).Length -ne $count + 1) {
        throw 'Не подтверждена проверка всей переданной истории.'
    }
}
$process = Get-Process -Id $owner.PID -ErrorAction SilentlyContinue
if ($process -and $process.ProcessName -ieq 'EXCEL') {
    try { Wait-Process -InputObject $process -Timeout 10 -ErrorAction Stop }
    catch {
        # Процесс может завершиться между получением объекта и началом ожидания.
        $process = Get-Process -Id $owner.PID -ErrorAction SilentlyContinue
        if ($process -and $process.ProcessName -ieq 'EXCEL') { throw }
    }
    $process = Get-Process -Id $owner.PID -ErrorAction SilentlyContinue
    if ($process -and $process.ProcessName -ieq 'EXCEL') { throw 'Процесс Excel ещё открыт.' }
}
$hash = (Get-FileHash -LiteralPath $original).Hash
if ($hash -ne $run.SourceSHA256 -or $hash -ne (Get-FileHash -LiteralPath $copy.FullName).Hash) {
    throw 'Копия книги отличается от источника.'
}
Remove-Item -LiteralPath $copy.FullName
