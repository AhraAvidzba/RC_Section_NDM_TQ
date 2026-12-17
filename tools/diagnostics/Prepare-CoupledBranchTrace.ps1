# ДЛЯ ТЕСТОВ. Сохраняет полную принятую ветвь, включая состояния после опубликованного максимума.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SourceRoot,
    [Parameter(Mandatory)][string]$Destination,
    [switch]$RoutePlanarToASD
)
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath 'D:\CodexScratch\RC_Section_NDM_TQ').Path+'\'
$source=(Resolve-Path -LiteralPath $SourceRoot).Path
$target=[IO.Path]::GetFullPath($Destination)
foreach ($path in $source,$target) {
    if (-not $path.StartsWith($root,[StringComparison]::OrdinalIgnoreCase)) {throw 'Для испытаний нужен отдельный каталог проекта на D.'}
}
if (Test-Path -LiteralPath $target) {throw 'Выберите новый каталог для испытания.'}
$build=Get-Content -LiteralPath (Join-Path $source 'docs/regression/CodeUpdate.json') -Raw | ConvertFrom-Json
$book='docs/regression/Test.xlsm'
$hash=(Get-FileHash -LiteralPath (Join-Path $source $book) -Algorithm SHA256).Hash
if (-not $build.Compiled -or $build.ProductionChanged -or $build.WorkbookSHA256 -ne $hash) {throw 'Не подтверждена исходная сборка.'}
$module='CCoupledFieldPeakSearch'
if ($module -notin $build.Modules) {throw 'Для записи требуется версия класса из проверенной сборки.'}
$code=[IO.File]::ReadAllText((Join-Path $source "src/$module.cls"),[Text.Encoding]::UTF8)
$anchor='material = branch.ReadMaterialEnd(kind, point, side, use, materialError)'
if ($code.Split([string[]]@($anchor),[StringSplitOptions]::None).Length -ne 2) {throw 'Изменилась точка чтения принятой ветви.'}
$code=$code.Replace($anchor,$anchor+[Environment]::NewLine+'        TestWriteAcceptedBranch fields, trace')
$code+=[Environment]::NewLine+@'
' -------------------- ДЛЯ ТЕСТОВ --------------------
' Перезаписывает историю при уточнении спада. Данные не участвуют в выборе шага и приёмке равновесия.
Private Sub TestWriteAcceptedBranch(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace)
    Dim path As String, channel As Long, n As Long, k As Long, i As Long, count As Long
    Dim fraction As Double, factor As Double, field() As Double
    path = ThisWorkbook.Path & "\TestAcceptedBranch.bin"
    channel = FreeFile
    Open path For Output As #channel
    Close #channel
    Open path For Binary Access Write As #channel
    count = fields.Count: field = fields(1): n = UBound(field)
    Put #channel, , count: Put #channel, , n
    For k = 1 To count
        trace.ReadPoint k, fraction, factor
        field = fields(k)
        If UBound(field) <> n Or LBound(field) <> 1 Then Err.Raise 5, "TestWriteAcceptedBranch", "Изменился размер поля."
        Put #channel, , fraction: Put #channel, , factor
        For i = 1 To n: Put #channel, , field(i): Next i
    Next k
    Close #channel
End Sub
'@
foreach ($folder in 'docs/regression','src','tests','tools/build_workbook','workbook/output','Temp') {
    [void](New-Item -ItemType Directory -Path (Join-Path $target $folder) -Force)
}
foreach ($file in $book,'workbook/output/RC_Section_NDM.xlsm') {
    Copy-Item -LiteralPath (Join-Path $source $file) -Destination (Join-Path $target $file)
}
Get-ChildItem -LiteralPath (Join-Path $source 'tools/build_workbook') -File | Where-Object Extension -in '.ps1','.json' |
    ForEach-Object {Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $target 'tools/build_workbook')}
[IO.File]::WriteAllText((Join-Path $target "src/$module.cls"),$code+[Environment]::NewLine,[Text.UTF8Encoding]::new($true))
$compile=@'
$ErrorActionPreference='Stop'
& './tools/build_workbook/Update-PrivateWorkbookCode.ps1' -WorkbookPath 'docs/regression/Test.xlsm' -ModuleNames @('CCoupledFieldPeakSearch')
'@
if ($RoutePlanarToASD) {
    # В изолированной копии меняется только маршрутизация. Все нулевые компоненты остаются нулями.
    $batch=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../../src/Batch/CBatchSectionCalculator.cls')).Path
    $body=[IO.File]::ReadAllText($batch,[Text.Encoding]::UTF8)
    $route='HasSpatialLoads = (mInputs(index).torque <> 0# Or mInputs(index).qx <> 0# Or mInputs(index).qy <> 0#)'
    if ($body.Split([string[]]@($route),[StringSplitOptions]::None).Length -ne 2) {throw 'Не найдена единственная точка выбора решателя.'}
    $body=$body.Replace($route,"HasSpatialLoads = True ' ДЛЯ ТЕСТОВ. Все сочетания проходят через связанный расчёт.")
    [IO.File]::WriteAllText((Join-Path $target 'src/CBatchSectionCalculator.cls'),$body,[Text.UTF8Encoding]::new($true))
    $compile=$compile.Replace("@('CCoupledFieldPeakSearch')","@('CCoupledFieldPeakSearch','CBatchSectionCalculator')")
}
[IO.File]::WriteAllText((Join-Path $target 'Compile.ps1'),$compile,[Text.UTF8Encoding]::new($true))
$oldTemp=$env:TEMP
$oldTmp=$env:TMP
Push-Location -LiteralPath $target
try {
    $env:TEMP=Join-Path $target 'Temp'
    $env:TMP=$env:TEMP
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File './Compile.ps1'
    if ($LASTEXITCODE -ne 0) {throw 'Не удалось скомпилировать копию с записью ветви.'}
} finally {
    $env:TEMP=$oldTemp
    $env:TMP=$oldTmp
    Pop-Location
}
if ((Get-FileHash -LiteralPath (Join-Path $source $book) -Algorithm SHA256).Hash -ne $hash) {throw 'Изменилась исходная книга.'}
