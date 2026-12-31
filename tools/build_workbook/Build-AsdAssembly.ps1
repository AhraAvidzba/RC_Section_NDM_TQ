# Собирает проверяемые библиотеки ASD для Windows x86 и x64 рядом с выбранной книгой.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$CompilerDirectory,
    [Parameter(Mandatory)][string]$OutputDirectory
)

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../..')).Path
$compilerRoot = (Resolve-Path -LiteralPath $CompilerDirectory).Path
$destination = if ([IO.Path]::IsPathRooted($OutputDirectory)) {
    [IO.Path]::GetFullPath($OutputDirectory)
} else {
    [IO.Path]::GetFullPath((Join-Path (Get-Location).Path $OutputDirectory))
}
$source = Join-Path $root 'native/asd/ndm_flat_assembly.c'
$projection = Join-Path $root 'native/asd/ndm_project_equations.c'
$spectral = Join-Path $root 'native/asd/ndm_spectral_tangent.c'
$pointStrain = Join-Path $root 'native/asd/ndm_point_strain.c'
$projectors = Join-Path $root 'native/asd/ndm_spectral_projectors.c'
$loader = Get-Content -Raw -Encoding utf8 -LiteralPath (Join-Path $root 'src/Solver/CCoupledFlatAssemblyKernel.cls')
$releases = @(
    @{Name = 'NdmAsdKernel32V4.dll'; Compiler = 'tcc.exe'; HashKey = 'KERNEL_V4_SHA256_32'; Sources = @($source, $projection, $spectral, $pointStrain, $projectors)},
    @{Name = 'NdmAsdKernel32V3.dll'; Compiler = 'tcc.exe'; HashKey = 'KERNEL_V3_SHA256_32'; Sources = @($source, $projection, $spectral, $pointStrain)},
    @{Name = 'NdmAsdKernel32V2.dll'; Compiler = 'tcc.exe'; HashKey = 'KERNEL_V2_SHA256_32'; Sources = @($source, $projection, $spectral)},
    @{Name = 'NdmAsdKernel32.dll'; Compiler = 'tcc.exe'; HashKey = 'KERNEL_SHA256_32'; Sources = @($source, $projection)},
    @{Name = 'NdmAsdAssembly32.dll'; Compiler = 'tcc.exe'; HashKey = 'PACK_SHA256_32'; Sources = @($source)},
    @{Name = 'NdmAsdAssembly64.dll'; Compiler = 'x86_64-win32-tcc.exe'; HashKey = 'PACK_SHA256_64'; Sources = @($source)}
)
$packages = foreach ($release in $releases) {
    $name = $release.Name
    $match = [regex]::Match($loader, ($release.HashKey + ' As String = "([0-9A-F]{64})"'))
    if (!$match.Success) { throw "В загрузчике не задана проверенная сумма для $name." }
    $compiler = (Resolve-Path -LiteralPath (Join-Path $compilerRoot $release.Compiler)).Path
    $target = Join-Path $destination $name
    if (Test-Path -LiteralPath $target) {
        $hash = (Get-FileHash -LiteralPath $target).Hash
        if ($hash -cne $match.Groups[1].Value) { throw "Путь уже занят другим файлом $target." }
    }
    [pscustomobject]@{ Compiler = $compiler; Name = $name; Target = $target; Hash = $match.Groups[1].Value; Sources = $release.Sources }
}

[void][IO.Directory]::CreateDirectory($destination)
$staging = Join-Path $destination ('.asd-build-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($staging)
try {
    foreach ($package in $packages) {
        $binary = Join-Path $staging $package.Name
        $inputs = $package.Sources
        & $package.Compiler -shared -o $binary @inputs
        if ($LASTEXITCODE -ne 0) { throw "Не удалось собрать $($package.Name)." }
        if ((Get-FileHash -LiteralPath $binary).Hash -cne $package.Hash) {
            throw "Сумма $($package.Name) отличается от проверенного выпуска. Требуется контроль указанного компилятора."
        }
    }
    foreach ($package in $packages) {
        if (!(Test-Path -LiteralPath $package.Target)) {
            [IO.File]::Move((Join-Path $staging $package.Name), $package.Target)
        } elseif ((Get-FileHash -LiteralPath $package.Target).Hash -cne $package.Hash) {
            throw "Во время сборки изменился файл $($package.Target)."
        }
        Get-Item -LiteralPath $package.Target
    }
} finally {
    foreach ($package in $packages) {
        [IO.File]::Delete((Join-Path $staging $package.Name))
        [IO.File]::Delete((Join-Path $staging ([IO.Path]::ChangeExtension($package.Name, '.def'))))
    }
    [IO.Directory]::Delete($staging)
}
