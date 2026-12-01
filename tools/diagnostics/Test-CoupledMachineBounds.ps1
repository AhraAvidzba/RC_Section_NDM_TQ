# ДЛЯ ТЕСТОВ. Сверяет машинные защиты фактического VBA с независимыми двоичными границами .NET.
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$SourceBook,
    [Parameter(Mandatory=$true)][string]$OutputDirectory
)
$ErrorActionPreference = 'Stop'
$source = (Resolve-Path -LiteralPath $SourceBook).Path
$folder = [IO.Path]::GetFullPath($OutputDirectory)
$scratch = [IO.Path]::GetFullPath('D:\CodexScratch\RC_Section_NDM_TQ') + '\'
if (!$folder.StartsWith($scratch, [StringComparison]::OrdinalIgnoreCase) -or (Test-Path -LiteralPath $folder)) {
    throw 'Для этого опыта нужна отдельная новая папка проекта на D.'
}
$memory = Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
if ($memory.AvailableMBytes -lt 7000 -or ($memory.CommitLimit-$memory.CommittedBytes)/1GB -lt 9.5) {
    throw 'Недостаточно свободной памяти для ещё одного Excel.'
}
$null = [IO.Directory]::CreateDirectory($folder)
$bookPath = Join-Path $folder 'BoundsCopy.xlsm'
$rawPath = Join-Path $folder 'Inputs.bin'
$encoder = [Text.UTF8Encoding]::new($false)
$sourceHash = (Get-FileHash -LiteralPath $source).Hash
Copy-Item -LiteralPath $source -Destination $bookPath
$scriptFile = Join-Path $PSScriptRoot 'Test-CoupledMachineBounds.bas.txt'
Copy-Item -LiteralPath $scriptFile -Destination $folder
Copy-Item -LiteralPath $PSCommandPath -Destination $folder
$below = [BitConverter]::Int64BitsToDouble(([BitConverter]::DoubleToInt64Bits([double]::MaxValue) - 1))
$values = [double[]]@(0, -1, 1, [double]::Epsilon, $below, [double]::MaxValue, -[double]::MaxValue,
                      [double]::PositiveInfinity, [double]::NegativeInfinity, [double]::NaN)
$writer = [IO.BinaryWriter]::new([IO.File]::Create($rawPath))
try { foreach ($value in $values) { $writer.Write($value) } } finally { $writer.Dispose() }

Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public class NdmMachineCheckWindow { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr window,out uint process); }'
$existing = @{}
foreach ($other in @(Get-Process Excel -ErrorAction SilentlyContinue)) { $existing[$other.Id] = $other.StartTime.ToUniversalTime().Ticks }
$excel = $null
$book = $null
$ownedId = 0
$ownedTicks = 0L
$closed = $false
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$owner = 0
    $null = [NdmMachineCheckWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$owner)
    $worker = Get-Process -Id $owner
    if ($worker.ProcessName -ne 'EXCEL' -or ($existing.ContainsKey([int]$owner) -and $existing[[int]$owner] -eq $worker.StartTime.ToUniversalTime().Ticks)) {
        throw 'Не подтверждён отдельный экземпляр Excel.'
    }
    $ownedId = [int]$owner
    $ownedTicks = $worker.StartTime.ToUniversalTime().Ticks
    Write-Output ('OWNED_EXCEL: id=' + $ownedId + '; utcStartTicks=' + $ownedTicks)
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($bookPath,0,$false)
    $project = $book.VBProject
    # Обёртки внутри частной копии вызывают рабочие закрытые методы и читают их фактические константы.
    $wrappers = @{
        CCoupledHybridSolver = 'TestMachineConstant() As Double|TestMachineConstant = MACHINE_EPSILON';
        CDiscreteForceIntegrator = 'TestMachineConstant() As Double|TestMachineConstant = ROUNDING_GUARD';
        CCoupledConcreteReturn = 'TestMachineConstant() As Double|TestMachineConstant = ROUNDING_LIMIT';
        CLoadMultiplierSearch = 'TestMachineFinite(ByVal value As Double) As Boolean|TestMachineFinite = IsFiniteNumber(value)';
        CUltimateStrainSearch = 'TestMachineFinite(ByVal value As Double) As Boolean|TestMachineFinite = IsFiniteNumber(value)'
    }
    foreach ($key in $wrappers.Keys) {
        $parts = $wrappers[$key].Split('|')
        $code = $project.VBComponents.Item($key).CodeModule
        $code.InsertLines($code.CountOfLines + 1,("' -------------------- ДЛЯ ТЕСТОВ --------------------`r`nFriend Function " + $parts[0] + "`r`n    " + $parts[1] + "`r`nEnd Function"))
    }
    $code = $project.VBComponents.Item('CStabilityCalculator').CodeModule
    $code.InsertLines($code.CountOfLines + 1,"' -------------------- ДЛЯ ТЕСТОВ --------------------`r`nFriend Sub TestMachineLength(ByVal value As Double)`r`n    ValidateEffectiveLengthRange value, 1#, ""Stability.MuX"", Nothing`r`nEnd Sub")
    $module = $project.VBComponents.Add(1)
    $module.Name = 'modTestMachineBounds'
    $module.CodeModule.AddFromString([IO.File]::ReadAllText($scriptFile))
    $macro = "'" + $book.Name + "'!modTestMachineBounds.TestRunMachineBounds"
    $outcome = [string]$excel.Run($macro,$folder)
    [IO.File]::WriteAllText((Join-Path $folder 'NativeCases.csv'),$outcome,$encoder)
    $polygons = [string]$excel.Run(("'" + $book.Name + "'!modTestPolygonSpec.RunPolygonSpecTests"))
    [IO.File]::WriteAllText((Join-Path $folder 'PolygonRegression.txt'),$polygons,$encoder)
} finally {
    if ($book) { $book.Close($false) }
    if ($excel -and $ownedId) { $excel.Quit() }
    foreach ($item in @($module,$code,$project,$book,$excel)) {
        if ($null -ne $item -and [Runtime.InteropServices.Marshal]::IsComObject($item)) { $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($item) }
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($ownedId) {
        $waitEnd = [DateTime]::UtcNow.AddSeconds(8)
        do {
            $worker = Get-Process -Id $ownedId -ErrorAction SilentlyContinue
            if (!$worker -or $worker.StartTime.ToUniversalTime().Ticks -ne $ownedTicks) { $closed = $true; break }
            Start-Sleep -Milliseconds 100
        } while ([DateTime]::UtcNow -lt $waitEnd)
        if (!$closed -and $worker.ProcessName -eq 'EXCEL' -and $worker.StartTime.ToUniversalTime().Ticks -eq $ownedTicks) {
            $worker.Kill()
            $closed = $worker.WaitForExit(5000)
        }
    }
    [IO.File]::WriteAllText((Join-Path $folder 'Closure.json'),(@{OwnExcelAbsent=$closed;PID=$ownedId;UTCStartTicks=[string]$ownedTicks}|ConvertTo-Json),$encoder)
}

$expected = [Collections.Generic.List[string]]::new()
for ($i=0; $i -lt $values.Length; $i++) {
    $valid = -not ([double]::IsNaN($values[$i]) -or [double]::IsInfinity($values[$i]))
    $inputValid = $valid -and $values[$i] -gt 0
    $expected.Add(('{0},{1},{1},{2},{1}' -f ($i+1),[int]$valid,[int]$inputValid))
}
foreach ($sign in @(-1,1)) { foreach ($s in @(0,15,16,17,18)) { $expected.Add(('moment,{0},{1},{2}' -f $sign,$s,[int]($s -le 16))) } }
foreach ($power in @(-540,-500,0,511,512)) { $expected.Add(('length,{0},{1}' -f $power,[int]($power -gt -540 -and $power -lt 512))) }
$actual = @($outcome.TrimEnd().Split("`n") | ForEach-Object { $_.TrimEnd("`r") })
$differences = @(Compare-Object -ReferenceObject $expected.ToArray() -DifferenceObject $actual -SyncWindow 0)
$constants = [IO.File]::ReadAllBytes((Join-Path $folder 'NativeBounds.bin'))
$power = [math]::Pow(2,-52)
$reference = [double[]]@($power,(16*$power),(32*$power),[double]::MaxValue)
$bits = for ($i=0; $i -lt $reference.Length; $i++) {
    $native = [BitConverter]::ToInt64($constants,$i*8)
    $target = [BitConverter]::DoubleToInt64Bits($reference[$i])
    [ordered]@{native_hex=$native.ToString('X16');expected_hex=$target.ToString('X16');equal=($native -eq $target)}
}
$identical = (Get-FileHash -LiteralPath $bookPath).Hash -ceq $sourceHash -and (Get-FileHash -LiteralPath $source).Hash -ceq $sourceHash
$polygonPassed = $polygons -match 'TOTAL POLYGON SPEC: passed=(\d+); failed=0' -and [int]$Matches[1] -gt 0
$good = $closed -and $identical -and $polygonPassed -and $differences.Count -eq 0 -and $constants.Length -eq 32 -and @($bits | Where-Object {!$_.equal}).Count -eq 0
$report = [ordered]@{verified=$good;book_sha256=$sourceHash;source_and_private_copy_preserved=$identical;own_excel_closed=$closed;
    checks=$actual.Length;native_cases=$actual;differences=$differences;binary64_constants=$bits;polygon_regression_passed=$polygonPassed;input_sha256=(Get-FileHash -LiteralPath $rawPath).Hash}
[IO.File]::WriteAllText((Join-Path $folder 'MachineBounds.json'),($report | ConvertTo-Json -Depth 6),$encoder)
Write-Output ('Numerical boundaries verified=' + $good + ', native cases=' + $actual.Length + ', differing rows=' + $differences.Count)
if (!$good) { exit 1 }
