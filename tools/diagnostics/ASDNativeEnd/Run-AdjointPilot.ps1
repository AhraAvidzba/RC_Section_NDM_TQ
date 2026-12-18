# ДЛЯ ТЕСТОВ. Записывает ход выбранного поиска из частной копии на D.
param([Parameter(Mandatory)][string]$Destination,
      [switch]$Replay,
      [switch]$ReuseResidual,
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
function Replace-SingleFragment([string]$text, [string]$before, [string]$after) {
    if ($text.Split([string[]]@($before),[StringSplitOptions]::None).Length -ne 2) {throw "Нет уникальной замены $before"}
    return $text.Replace($before,$after)
}
$modules = @('CCoupledLoadContinuation','CCoupledSectionAnalysis','CCoupledFieldContinuation','CCoupledNewtonSolver')
$utf8 = [Text.UTF8Encoding]::new($true)
$sources = @{}
foreach ($module in $modules) {
    $sources[$module] = [IO.File]::ReadAllText((Resolve-Path -LiteralPath "src/Solver/$module.cls").Path)
}
# Читаем исходники контрольной сборки J из проверенного архива. В холодном режиме численные поля не читаются.
Add-Type -AssemblyName System.IO.Compression.FileSystem
$fixture=(Resolve-Path -LiteralPath 'tests/fixtures/CoupledStandardNativeCone20261218.zip').Path
if ((Get-FileHash -LiteralPath $fixture).Hash -ine '428b36e73ff2c1fed694306ec21f892a413b088ac5ecbfa4120c61c7dc6a34f9'){throw 'Изменён исходный архив J.'}
function Read-FixtureText([string]$name) {
    $stream=[IO.StreamReader]::new($archive.GetEntry("Checks/Native/$name").Open())
    try {return $stream.ReadToEnd()} finally {$stream.Dispose()}
}
$archive=[IO.Compression.ZipFile]::OpenRead($fixture)
try {
    $extra=Read-FixtureText 'Trace-ASDRateEvents20261218.txt'
    $driver=Read-FixtureText 'Test-NativeConeContinuationJ20261218.txt'
    $newton=Read-FixtureText 'Test-NativeConeNewtonJ20261218.txt'
} finally {$archive.Dispose()}
$trial=$sources.CCoupledFieldContinuation
$start=@"
    If mTestConeMode Then
        If TestAdvanceCone(factor) Then AdvanceField = True: Exit Function
        mTestConeMode = False: mTestUseFaces = False
    End If
    If TryAdvanceToPathOrigin(factor) Then AdvanceField = True: Exit Function
"@
$trial=Replace-SingleFragment $trial '    If TryAdvanceToPathOrigin(factor) Then AdvanceField = True: Exit Function' $start
$trial=Replace-SingleFragment $trial 'Private mVariableStart As Long' ("Private mTestConeMode As Boolean, mTestUseFaces As Boolean"+[Environment]::NewLine+"Private mVariableStart As Long")
$site='                    If material Is Nothing And mDesignIndex > 0 And previousFraction = 1# And factor = mPeak And _'
$body=@"
                    If material Is Nothing And previousFraction = 1# And found < factor - mPolicy.PeakTolerance(factor) And use < bandFloor Then
                        If TestAbruptTurn(field, moved, h) Then
                            If TestAdvanceCone(factor) Then AdvanceField = True: Exit Function
                            If mBudget.IsExpired Then Exit Function
                            If Not mSolver.TryRestoreControlledTrial(mOffset, mDirection, phase, desiredCoordinate, found, field, mAbsolute, mRelative) Then GoTo RejectTrial
                        End If
                    End If
"@
$trial=Replace-SingleFragment $trial $site ($body+[Environment]::NewLine+$site)
$trial=Replace-SingleFragment $trial '        If Not mDesignBranch Is Nothing Then' ('        TestWriteAcceptedBranch mFields, mTrace'+[Environment]::NewLine+'        If Not mDesignBranch Is Nothing Then')
$old='                        If Not done Then done = TryRefineMaterialEvent(material, phase, target, factor, trial, nextFactor)'
$new='                        If Not done Then done = TestRefineAdjoint(material, phase, target, anchor, previous, factor, last, width, trial, nextFactor)'
$driver=Replace-SingleFragment $driver $old $new
if ($ReuseResidual) {
    # На поле после удачной коррекции оценка уже вычислена. Полная проверка поля при выходе сохраняется.
    $site='        If Not sameOrigin Then x = trial: score = nextScore'
    $reuse=@'
        If Not sameOrigin Then
            x = trial: score = nextScore
            If score <= 1# And iterations < 36 Then
                ' Оценка включает все механические строки и дополнительные условия.
                ' Если она целиком помещается в новый допуск, повторная касательная не нужна.
                proposed = mHybridSeed(size) + x(size) * mHybridScales(size)
                SetControlledLoad proposed, load
                actualTolerance = EquilibriumTolerance(absolute, relative)
                If score * tolerance <= actualTolerance Then
                    channel = FreeFile
                    Open ThisWorkbook.Path & "\TestReuse.tsv" For Append As #channel
                    Print #channel, last & vbTab & proposed & vbTab & score & vbTab & tolerance & vbTab & actualTolerance & vbTab & iterations
                    Close #channel
                    Exit For
                End If
            End If
        End If
'@
    $newton=Replace-SingleFragment $newton $site $reuse
}
if ($Replay) {
    if ($Geometry -ne 'PointedSection' -or $Mask -ne 59 -or $Mode -ne 'full'){throw 'История J относится только к своему испытанию.'}
    $site='    mLastTrialAboveMaximum = False'
    $trial=Replace-SingleFragment $trial $site ($site+[Environment]::NewLine+'    If mDesignIndex > 0 Then AdvanceField = TestLoadPrefix(factor): Exit Function')
    $driver+=[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ReplayPrefix.txt'))
}
$sources.CCoupledFieldContinuation=$trial+[Environment]::NewLine+$extra+[Environment]::NewLine+$driver+[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'AdjointContinuation.txt'))
$sources.CCoupledNewtonSolver+=[Environment]::NewLine+$newton+[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'AdjointNewton.txt'))
foreach ($directory in 'docs/regression','src','tests','tools/build_workbook','workbook/output','Temp') {
    [void](New-Item -ItemType Directory -Path (Join-Path $target $directory))
}
if ($Replay) {
    $archive=[IO.Compression.ZipFile]::OpenRead($fixture)
    try {
        $prefix=$archive.GetEntry('PointedNativeConeJ20261218/Cases/full-59-1/TestAcceptedBranch.bin')
        [IO.Compression.ZipFileExtensions]::ExtractToFile($prefix,(Join-Path $target 'docs/regression/Prefix.bin'))
    } finally {$archive.Dispose()}
}
$book = Join-Path $target 'docs/regression/Test.xlsm'
Copy-Item -LiteralPath $original -Destination $book
Copy-Item -LiteralPath $sentinel -Destination (Join-Path $target $production)
foreach ($module in $modules) {[IO.File]::WriteAllText((Join-Path $target "src/$module.cls"),$sources[$module],$utf8)}
Get-ChildItem -LiteralPath (Join-Path $source 'tools/build_workbook') -File | Where-Object Extension -in '.ps1','.json' |
    ForEach-Object {Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $target 'tools/build_workbook')}
$compile = @'
$ErrorActionPreference='Stop'
& './tools/build_workbook/Update-PrivateWorkbookCode.ps1' -WorkbookPath 'docs/regression/Test.xlsm' -ModuleNames @('CCoupledLoadContinuation','CCoupledSectionAnalysis','CCoupledFieldContinuation','CCoupledNewtonSolver')
'@
[IO.File]::WriteAllText((Join-Path $target 'Compile.ps1'),$compile,$utf8)

$env:TEMP=Join-Path $target 'Temp'
$env:TMP=$env:TEMP
Push-Location -LiteralPath $target
try {
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File './Compile.ps1'
    if ($LASTEXITCODE -ne 0) {throw 'Не скомпилирована отдельная книга.'}
} finally {Pop-Location}
$built=Get-Content -LiteralPath (Join-Path $target 'docs/regression/CodeUpdate.json') -Raw | ConvertFrom-Json
if (!$built.Compiled -or $built.ProductionChanged -or $built.Modules.Count -ne 4 -or
    (Get-FileHash -LiteralPath $book).Hash -ne $built.WorkbookSHA256 -or (Get-FileHash -LiteralPath $original).Hash -ne $proof.WorkbookSHA256) {throw 'Не подтверждена проверочная сборка.'}
python -B -X utf8 'tools/diagnostics/Run-CoupledWorksheetForcePointMatrix.py' --workbook $book --out (Join-Path $target 'Cases') --geometry $Geometry --mode $Mode --masks $Mask --workers 1 --points 100
exit $LASTEXITCODE
