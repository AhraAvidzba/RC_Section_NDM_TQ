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
$loader = Get-Content -Raw -Encoding utf8 -LiteralPath (Join-Path $root 'src/Solver/CCoupledFlatAssemblyKernel.cls')
$compilers = [ordered]@{
    '32' = 'tcc.exe'
    '64' = 'x86_64-win32-tcc.exe'
}
$packages = foreach ($architecture in $compilers.Keys) {
    $match = [regex]::Match($loader, ('PACK_SHA256_' + $architecture + ' As String = "([0-9A-F]{64})"'))
    if (!$match.Success) { throw "В загрузчике не задана проверенная сумма ASD $architecture." }
    $compiler = (Resolve-Path -LiteralPath (Join-Path $compilerRoot $compilers[$architecture])).Path
    $name = "NdmAsdAssembly$architecture.dll"
    $target = Join-Path $destination $name
    if (Test-Path -LiteralPath $target) {
        $hash = (Get-FileHash -LiteralPath $target).Hash
        if ($hash -cne $match.Groups[1].Value) { throw "Путь уже занят другим файлом $target." }
    }
    [pscustomobject]@{ Compiler = $compiler; Name = $name; Target = $target; Hash = $match.Groups[1].Value }
}

[void][IO.Directory]::CreateDirectory($destination)
$staging = Join-Path $destination ('.asd-build-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($staging)
try {
    foreach ($package in $packages) {
        $binary = Join-Path $staging $package.Name
        & $package.Compiler -shared -o $binary $source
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
