# ДЛЯ ТЕСТОВ. Собирает расчётные модули из рабочей ветки без подмены начального шага и контрольных вставок.
param([Parameter(Mandatory)][string]$Destination,
      [ValidatePattern('^[0-9A-Fa-f]{7,40}$')][string]$SourceRevision,
      [switch]$UpdateMaterials,
      [ValidateSet('Reuse','Verify')][string]$ReserveLinearization,
      [switch]$BackboneFallback,
      [switch]$NormalizeFirstPostTarget,
      [ValidateSet('Circle','PointedSection','Rectangle','HollowRectangle','CompositeRectangles')][string]$Geometry,
      [ValidateRange(1,63)][int]$Mask,
      [ValidateSet('full','peak','both')][string]$Mode = 'full')
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path -LiteralPath 'D:\CodexScratch\RC_Section_NDM_TQ\ASDStandard035Steel025_20261217').Path
$target = [IO.Path]::GetFullPath($Destination)
if ([IO.Path]::GetDirectoryName($target) -ine $root -or (Test-Path -LiteralPath $target)) {throw 'Нужна новая отдельная папка серии.'}
$source = Join-Path $root 'HollowIncomingMaterialPeakPilot20261218'
$original = Join-Path $source 'docs/regression/Test.xlsm'
$production = 'workbook/output/RC_Section_NDM.xlsm'
$proof = Get-Content -LiteralPath (Join-Path $source 'docs/regression/CodeUpdate.json') -Raw | ConvertFrom-Json
$sentinel = Join-Path (Join-Path $root 'HollowAdaptiveTrialTolerance20261218') $production
if (!$proof.Compiled -or $proof.ProductionChanged -or (Get-FileHash -LiteralPath $original).Hash -cne $proof.WorkbookSHA256 -or
    (Get-FileHash -LiteralPath $sentinel).Hash -cne $proof.ProductionSHA256) {throw 'Нарушена контрольная сумма исходной книги.'}
$modules = @('CCoupledLoadContinuation','CCoupledSectionAnalysis','CCoupledFieldContinuation','CCoupledNewtonSolver','CCoupledHybridSolver','CCoupledFieldPeakSearch','CCoupledMinimaxStep')
$materialModules = @()
if ($UpdateMaterials) {
    $materialModules = @('CCoupledASDFlow','CCoupledConcreteBackbone','CCoupledConcreteResponse','CCoupledReinforcedResponse')
    $modules += $materialModules
}
$utf8 = [Text.UTF8Encoding]::new($true)
$sources = @{}
foreach ($module in $modules) {
    $directory = if ($module -in $materialModules) {'Materials'} else {'Solver'}
    $modulePath="src/$directory/$module.cls"
    if ($SourceRevision) {
        $lines=@(git show "${SourceRevision}:$modulePath")
        if ($LASTEXITCODE -ne 0 -or !$lines.Count) {throw "Не прочитан исходник $modulePath в $SourceRevision."}
        $sources[$module]=(($lines -join [Environment]::NewLine).TrimStart([char]0xFEFF))+[Environment]::NewLine
    } else {
        $sources[$module]=[IO.File]::ReadAllText((Resolve-Path -LiteralPath $modulePath).Path)
    }
}
if ($ReserveLinearization) {
    $probe = & (Join-Path $PSScriptRoot 'Add-ReserveLinearizationReuse.ps1') `
        -Hybrid $sources.CCoupledHybridSolver -Newton $sources.CCoupledNewtonSolver -Verify:($ReserveLinearization -eq 'Verify')
    $sources.CCoupledHybridSolver = $probe.Hybrid
    $sources.CCoupledNewtonSolver = $probe.Newton
}
if ($BackboneFallback) {
    $probe = & (Join-Path $PSScriptRoot 'Add-BackboneFallback.ps1') `
        -Continuation $sources.CCoupledFieldContinuation -Newton $sources.CCoupledNewtonSolver
    $sources.CCoupledFieldContinuation = $probe.Continuation
    $sources.CCoupledNewtonSolver = $probe.Newton
}
if ($NormalizeFirstPostTarget) {
    $sources.CCoupledSectionAnalysis = & (Join-Path $PSScriptRoot 'Add-NormalizedPostTargetStart.ps1') `
        -Source $sources.CCoupledSectionAnalysis
}
foreach ($directory in 'docs/regression','src','tests','tools/build_workbook','workbook/output','Temp') {
    [void](New-Item -ItemType Directory -Path (Join-Path $target $directory))
}
$book = Join-Path $target 'docs/regression/Test.xlsm'
Copy-Item -LiteralPath $original -Destination $book
Copy-Item -LiteralPath $sentinel -Destination (Join-Path $target $production)
foreach ($module in $modules) {[IO.File]::WriteAllText((Join-Path $target "src/$module.cls"),$sources[$module],$utf8)}
Get-ChildItem -LiteralPath (Join-Path $source 'tools/build_workbook') -File | Where-Object Extension -in '.ps1','.json' |
    ForEach-Object {Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $target 'tools/build_workbook')}
$compile = @"
`$ErrorActionPreference='Stop'
& './tools/build_workbook/Update-PrivateWorkbookCode.ps1' -WorkbookPath 'docs/regression/Test.xlsm' -ModuleNames @('$($modules -join "','")')
"@
[IO.File]::WriteAllText((Join-Path $target 'Compile.ps1'),$compile,$utf8)
$env:TEMP=Join-Path $target 'Temp'
$env:TMP=$env:TEMP
Push-Location -LiteralPath $target
try {
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File './Compile.ps1'
    if ($LASTEXITCODE -ne 0) {throw 'Не скомпилирована отдельная книга.'}
} finally {Pop-Location}
$built=Get-Content -LiteralPath (Join-Path $target 'docs/regression/CodeUpdate.json') -Raw | ConvertFrom-Json
if (!$built.Compiled -or $built.ProductionChanged -or $built.Modules.Count -ne $modules.Count -or
    (Get-FileHash -LiteralPath $book).Hash -ne $built.WorkbookSHA256 -or (Get-FileHash -LiteralPath $original).Hash -ne $proof.WorkbookSHA256) {throw 'Не подтверждена проверочная сборка.'}
python -B -X utf8 'tools/diagnostics/Run-CoupledWorksheetForcePointMatrix.py' --workbook $book --out (Join-Path $target 'Cases') --geometry $Geometry --mode $Mode --masks $Mask --workers 1 --points 100
exit $LASTEXITCODE
