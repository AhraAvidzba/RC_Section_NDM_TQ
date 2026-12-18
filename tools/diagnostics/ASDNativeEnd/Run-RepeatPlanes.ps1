# ДЛЯ ТЕСТОВ. Сравнение двух вариантов на одних и тех же матрицах из сохранённого запуска.
param([ValidateSet("B","C","D")][string]$Variant, [Parameter(Mandatory)][string]$OutputName)
$ErrorActionPreference='Stop'
if ($OutputName -notmatch '^[A-Za-z0-9_]+$') {throw 'Нужно новое имя папки без разделителей.'}
$root=(Resolve-Path -LiteralPath 'D:\CodexScratch\RC_Section_NDM_TQ\ASDStandard035Steel025_20261217').Path
$folder=Join-Path $root 'PointedDualB20261218/Cases/full-59-1'
# Для варианта D оставляем в памяти предыдущий базис из B до окончания независимого решения.
$build=if ($Variant -eq 'D') {'B'} else {$Variant}
$source=Join-Path $root "PointedDual${build}20261218/docs/regression"
$info=Get-Content (Join-Path $source 'CodeUpdate.json') -Raw | ConvertFrom-Json
$workbook=Join-Path $source 'Test.xlsm'
if (!$info.Compiled -or $info.ProductionChanged -or (Get-FileHash $workbook).Hash -cne $info.WorkbookSHA256 -or
    $info.Modules -notcontains 'CCoupledMinimaxStep') {throw 'Нет проверенной книги линейного эксперимента.'}
$destination=Join-Path $root $OutputName
if (Test-Path -LiteralPath $destination) {throw 'Папка уже существует.'}
[void](New-Item -Path $destination -ItemType Directory)
$copy=Join-Path $destination 'Benchmark.xlsm'
Copy-Item -LiteralPath $workbook -Destination $copy
$env:TEMP=$destination
$env:TMP=$destination
$code=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'TestRepeatPlanes.txt'))
$readback=Join-Path $destination 'Pairs.tsv'
$excel=$null
$book=$null
try {
    $excel=New-Object -ComObject Excel.Application
    $excel.Visible=$false
    $excel.DisplayAlerts=$false
    $excel.EnableEvents=$false
    $excel.AutomationSecurity=1
    $book=$excel.Workbooks.Open($copy,0,$false)
    if ($book.FullName -ine $copy -or $book.ReadOnly) {throw 'Открылась другая книга.'}
    $component=$book.VBProject.VBComponents.Add(1)
    $component.Name='modTestExtendedPlanes'
    $component.CodeModule.AddFromString($code)
    $rows=$excel.Run("'Benchmark.xlsm'!modTestExtendedPlanes.TestRepeatPlanes",$folder,$readback,($Variant -eq 'D'))
    if ($rows -lt 1 -and (Test-Path -LiteralPath "$readback.failure.txt")) {throw (Get-Content -LiteralPath "$readback.failure.txt" -Raw)}
    if ($rows -ne @(Get-Content -LiteralPath $readback).Count -or $rows -lt 1) {throw 'Неверное число решений.'}
    Write-Output "Сопоставлено задач в VBA: $rows"
} finally {
    if ($null -ne $book) {$book.Close($false)}
    if ($null -ne $excel) {$excel.Quit()}
}
if ((Get-FileHash $workbook).Hash -cne $info.WorkbookSHA256 -or (Get-FileHash $copy).Hash -cne $info.WorkbookSHA256) {
    throw 'Содержимое контрольной книги изменилось.'
}
