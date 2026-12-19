param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Reference,
    [Parameter(Mandatory)][string]$Output,
    [switch]$SaveCandidate,
    [ValidatePattern('^[0-9a-f]{7,40}$')][string]$BaselineCommit
)

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../../..')).Path
$Source = (Resolve-Path -LiteralPath $Source).Path
$Reference = (Resolve-Path -LiteralPath $Reference).Path
if (Test-Path -LiteralPath $Output) { throw 'Для проверки укажите новый каталог доказательств.' }
$Output = [IO.Directory]::CreateDirectory($Output).FullName
foreach ($file in 'default.csv', 'ndm_uniaxial.csv', 'History.csv') {
    Copy-Item -LiteralPath (Join-Path $Reference $file) -Destination (Join-Path $Output $file)
}
$original = (Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash
if (-not ('BackboneAuditWindow' -as [type])) {
    Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class BackboneAuditWindow { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr handle, out uint pid); }'
}

$prior = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = New-Object -ComObject Excel.Application
$own = $false
$book = $null
try {
    [uint32]$owner = 0
    [void][BackboneAuditWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$owner)
    if (!$owner -or $owner -in $prior -or (Get-Process -Id $owner).ProcessName -ine 'EXCEL') {
        throw 'Не подтверждён отдельный процесс Excel.'
    }
    $own = $true
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($Source, 0, $true)
    if (!$book.ReadOnly) { throw 'Книга испытаний должна быть открыта только для чтения.' }
    $project = $book.VBProject
    $components = $project.VBComponents
    $sourcePaths = @(
        'src/Materials/CCoupledConcreteBackbone.cls',
        'src/Materials/CCoupledASDFlow.cls',
        'src/Materials/CCoupledConcreteResponse.cls',
        'src/Solver/CCoupledNewtonSolver.cls',
        'src/Solver/CCoupledFieldContinuation.cls',
        'tests/modTestCoupledASDMaterial.bas',
        'tests/modTestCoupledASDTangent.bas'
    )
    $updates = foreach ($path in $sourcePaths) {
        $file = Join-Path $root $path
        $name = [IO.Path]::GetFileNameWithoutExtension($path)
        if ($BaselineCommit) {
            $text = (git -C $root show "$($BaselineCommit):$path") -join [Environment]::NewLine
            if ($LASTEXITCODE -ne 0) { throw "Нет базового модуля $name." }
            $digest = (git -C $root rev-parse "$($BaselineCommit):$path").Trim()
        } else {
            $text = Get-Content -LiteralPath $file -Encoding UTF8 -Raw
            $digest = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash
        }
        $start = $text.IndexOf('Option Explicit', [StringComparison]::Ordinal)
        if ($start -lt 0) { throw "Нет тела модуля $name." }
        $present = @($components | Where-Object Name -eq $name)
        if ($present.Count) {
            $module = $components.Item($name)
        } elseif ($path.EndsWith('.bas')) {
            $module = $components.Add(1)
            $module.Name = $name
        } else {
            throw "В книге отсутствует класс $name."
        }
        $code = $module.CodeModule
        if ($code.CountOfLines) { $code.DeleteLines(1, $code.CountOfLines) }
        $code.AddFromString($text.Substring($start))
        [pscustomobject]@{ Module = $name; Digest = $digest }
    }
    # У изолированной исходной книги мог остаться адаптер прежней опытной фазы.
    if (@($components | Where-Object Name -eq 'CTestMaterialPhaseEquations').Count) {
        $components.Remove($components.Item('CTestMaterialPhaseEquations'))
    }
    $prefix = "'" + $book.Name.Replace("'", "''") + "'!modTestCoupledASDTangent."
    $results = [ordered]@{}
    if (!$BaselineCommit) {
        $results['Backbone'] = $excel.Run($prefix + 'RunTestCoupledASDBackboneBranches')
    }
    $results['Tangent'] = $excel.Run($prefix + 'RunTestCoupledASDTangent', $Output)
    $results['Cache'] = $excel.Run($prefix + 'RunTestCoupledASDResponseCache', $Output)
    foreach ($result in $results.GetEnumerator()) {
        $summary = ($result.Value -split '\r?\n')[-1]
        Write-Output $summary
        if ($summary -notmatch '^TOTAL_\w+: passed=[1-9]\d*; failed=0$') {
            throw "Проверка $($result.Key) выявила ошибку."
        }
    }
    $build = [ordered]@{ SourceSHA256 = $original; ReadOnly = $true; OwnerPID = $owner; Modules = @($updates); Results = $results }
    if ($BaselineCommit) { $build['BaselineCommit'] = $BaselineCommit }
    if ($SaveCandidate) {
        $candidate = Join-Path $Output 'Candidate.xlsm'
        $book.SaveAs($candidate, 52)
        $book.Close($false)
        $book = $null
        $build['CandidateSHA256'] = (Get-FileHash -LiteralPath $candidate -Algorithm SHA256).Hash
    }
    $build | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $Output 'NativeRun.json') -Encoding UTF8
} finally {
    try {
        if ($book) { $book.Close($false) }
    } finally {
        try {
            if ($own) { $excel.Quit() }
        } finally {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
        }
    }
}
if ((Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash -ne $original) {
    throw 'Исходная книга изменилась во время опыта.'
}
