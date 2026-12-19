# ДЛЯ ТЕСТОВ. Собирает локальный опыт на сохранённой истории либо холодный контроль.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SourceRoot,
    [Parameter(Mandatory)][string]$Destination,
    [Parameter(Mandatory)][string]$ProductionSentinel,
    [string]$PrefixSource,
    [ValidateRange(3,100000)][int]$PrefixCount = 3,
    [switch]$WidePhase,
    [switch]$DeferFrozenFloor,
    [switch]$AdvanceMaterialTarget,
    [switch]$CenterMaterialSlab,
    [switch]$ReuseMaterialBounds,
    [switch]$ProfileCompression,
    [switch]$ReuseCompressionBounds,
    [switch]$ProfileProjectedTrust,
    [switch]$DistributedPhase,
    [switch]$WarmMetricPhase,
    [ValidateRange(0,1)][double]$PhaseWidthShare = 0,
    [string]$DropSupportWitness,
    [switch]$ExactLinearPhase,
    [switch]$AdaptiveExactPhase
)

$ErrorActionPreference='Stop'
$repo=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../../..')).Path
$allowed=(Resolve-Path -LiteralPath 'D:/CodexScratch/RC_Section_NDM_TQ').Path+'\'
$source=(Resolve-Path -LiteralPath $SourceRoot).Path
$target=[IO.Path]::GetFullPath($Destination)
foreach($path in $source,$target) {
    if (!$path.StartsWith($allowed,[StringComparison]::OrdinalIgnoreCase)) {throw 'Для опыта нужен отдельный каталог проекта на D.'}
}
if (Test-Path -LiteralPath $target) {throw 'Для опыта нужен новый каталог.'}
if ($AdvanceMaterialTarget -and $DeferFrozenFloor) {throw 'Нижняя оценка для фиксированной деформации требует фиксированной материальной координаты.'}
if ($CenterMaterialSlab -and ($AdvanceMaterialTarget -or $DeferFrozenFloor)) {throw 'Полоса цели проверяется отдельно от других поправок.'}
if ($WarmMetricPhase -and (!$ProfileCompression -or $DistributedPhase)) {throw 'Передача полевой поправки проверяется с отдельным профилем обычной фазы.'}
if ($PhaseWidthShare -and ((!$PrefixSource -and !$AdaptiveExactPhase) -or !$ProfileCompression -or $WidePhase -or $DistributedPhase -or $WarmMetricPhase)) {
    throw 'Фиксированная ширина фазы проверяется после восстановления истории или в холодном опыте с автоматическим включением.'
}
if ($DropSupportWitness -and (!$PrefixSource -or $PhaseWidthShare -or $WidePhase -or $DistributedPhase -or $WarmMetricPhase)) {
    throw 'Готовую опору спада проверяют отдельным повтором принятой истории.'
}
if ($ExactLinearPhase -and (!$PhaseWidthShare -or $DropSupportWitness)) {
    throw 'Точное исключение линейных неизвестных проверяется отдельно на фазе заданной ширины.'
}
if ($AdaptiveExactPhase -and (!$ExactLinearPhase -or $PrefixSource)) {
    throw 'Автоматическое включение точной поправки проверяется только на холодной истории.'
}
$testBook='docs/regression/Test.xlsm'
$build=Get-Content -Raw -LiteralPath (Join-Path $source 'docs/regression/CodeUpdate.json') | ConvertFrom-Json
if (!$build.Compiled -or $build.ProductionChanged -or (Get-FileHash -LiteralPath (Join-Path $source $testBook)).Hash -cne $build.WorkbookSHA256) {
    throw 'Не подтверждена исходная книга.'
}
if ((Get-FileHash -LiteralPath $ProductionSentinel).Hash -cne $build.ProductionSHA256) {throw 'Контрольный образ рабочей книги изменился.'}

foreach($folder in 'docs/regression','src','tests','tools/build_workbook','workbook/output','Temp') {
    [void](New-Item -ItemType Directory -Path (Join-Path $target $folder) -Force)
}
Copy-Item -LiteralPath (Join-Path $source $testBook) -Destination (Join-Path $target $testBook)
Copy-Item -LiteralPath $ProductionSentinel -Destination (Join-Path $target 'workbook/output/RC_Section_NDM.xlsm')
if ($DropSupportWitness) {
    Copy-Item -LiteralPath $DropSupportWitness -Destination (Join-Path $target 'docs/regression/DropSupportWitness.bin')
}
Get-ChildItem -LiteralPath (Join-Path $repo 'tools/build_workbook') -File | Where-Object Extension -in '.ps1','.json' |
    ForEach-Object {Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $target 'tools/build_workbook')}

if ($PrefixSource) {
    $stream=[IO.File]::OpenRead((Resolve-Path -LiteralPath $PrefixSource).Path)
    try {
        $reader=[IO.BinaryReader]::new($stream)
        $count=$reader.ReadInt32();$degrees=$reader.ReadInt32()
        $rowBytes=8*($degrees+2)
        if ($degrees -le 0 -or $count -lt $PrefixCount -or $stream.Length -ne (8+$rowBytes*$count)) {throw 'Неверный размер истории.'}
        $payload=$reader.ReadBytes($rowBytes*$PrefixCount)
        $prefix=[IO.File]::Open((Join-Path $target 'docs/regression/CondensedPrefix.bin'),[IO.FileMode]::CreateNew)
        try {
            $writer=[IO.BinaryWriter]::new($prefix)
            $writer.Write($PrefixCount); $writer.Write($degrees); $writer.Write($payload); $writer.Flush()
        } finally {$prefix.Dispose()}
    } finally {$stream.Dispose()}
}

$modules=@('CCoupledFieldContinuation','CCoupledNewtonSolver')
if($ReuseMaterialBounds -or $ReuseCompressionBounds) { $modules+='CCoupledMinimaxStep' }
if($DropSupportWitness) { $modules+='CCoupledFieldPeakSearch' }
foreach($module in $modules) {
    $original=Join-Path $repo "src/Solver/$module.cls"
    $sourceModule=Join-Path $source "src/$module.cls"
    # Модуль минимакса целиком заменяется этой пробной сборкой. В исходной книге он может быть встроен без отдельного файла.
    if ($module -ne 'CCoupledMinimaxStep' -or (Test-Path -LiteralPath $sourceModule)) {
        if ((Get-FileHash -LiteralPath $original).Hash -cne (Get-FileHash -LiteralPath $sourceModule).Hash) {
            throw "Исходник $module отличается от исходной книги."
        }
    }
    $text=[IO.File]::ReadAllText($original)
    if ($module -eq 'CCoupledFieldPeakSearch') {
        $text=& (Join-Path $PSScriptRoot 'Add-RecordedDropSupport.ps1') -Source $text
        [IO.File]::WriteAllText((Join-Path $target "src/$module.cls"),$text+[Environment]::NewLine,[Text.UTF8Encoding]::new($true))
        continue
    }
    if (($module -eq 'CCoupledFieldContinuation' -and ($WidePhase -or $ProfileCompression -or $ReuseCompressionBounds)) -or
        ($module -eq 'CCoupledNewtonSolver' -and ($ProfileCompression -or $ReuseCompressionBounds))) {
        $text=& (Join-Path $PSScriptRoot 'Add-CompressionContinuationProfile.ps1') -Source $text -Module $module `
            -ProbeWiderPhase:$WidePhase -ReuseCompressionBounds:$ReuseCompressionBounds
    }
    if($module -eq 'CCoupledNewtonSolver' -and $ProfileProjectedTrust) {
        $text=& (Join-Path $PSScriptRoot 'Add-ProjectedTrustProfile.ps1') -Source $text
    }
    if($module -eq 'CCoupledFieldContinuation' -and $DistributedPhase) {
        $text=& (Join-Path $PSScriptRoot 'Add-DistributedPhaseContinuation.ps1') -Source $text
    }
    if($module -ne 'CCoupledMinimaxStep' -and $WarmMetricPhase) {
        $text=& (Join-Path $PSScriptRoot 'Add-WarmMetricPhase.ps1') -Source $text -Module $module
    }
    if($module -eq 'CCoupledFieldContinuation' -and $PhaseWidthShare) {
        $text=& (Join-Path $PSScriptRoot 'Add-FixedPhaseWidth.ps1') -Source $text -Share $PhaseWidthShare
    }
    if($module -ne 'CCoupledMinimaxStep' -and $ExactLinearPhase) {
        $text=& (Join-Path $PSScriptRoot 'Add-ExactLinearPhase.ps1') -Source $text -Module $module -Adaptive:$AdaptiveExactPhase
    }
    $text=& (Join-Path $PSScriptRoot 'Add-MaterialCertificateProfile.ps1') -Source $text -Module $module `
        -ReplayPhase:([bool]$PrefixSource) -ResumeWidePhase:$WidePhase -DeferFrozenFloor:$DeferFrozenFloor `
        -AdvanceMaterialTarget:$AdvanceMaterialTarget -CenterMaterialSlab:$CenterMaterialSlab `
        -ReuseMaterialBounds:$ReuseMaterialBounds -ReuseCompressionBounds:$ReuseCompressionBounds
    [IO.File]::WriteAllText((Join-Path $target "src/$module.cls"),$text+[Environment]::NewLine,[Text.UTF8Encoding]::new($true))
}
$env:TEMP=Join-Path $target 'Temp';$env:TMP=$env:TEMP
Push-Location -LiteralPath $target
try {
    & './tools/build_workbook/Update-PrivateWorkbookCode.ps1' -WorkbookPath $testBook -ModuleNames $modules
} finally {Pop-Location}
