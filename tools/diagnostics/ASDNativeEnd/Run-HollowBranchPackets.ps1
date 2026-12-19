param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Packets,
    [switch]$DelayedRows
)

$ErrorActionPreference = 'Stop'
$Source = (Resolve-Path -LiteralPath $Source).Path
$Packets = (Resolve-Path -LiteralPath $Packets).Path
$testModule = Join-Path $PSScriptRoot '../../../tests/modTestCoupledMinimax.bas'
$testCode = (Get-Content -LiteralPath $testModule -Raw -Encoding UTF8) -replace '(?m)^Attribute VB_Name = .*\r?\n', ''
$sourceHash = (Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash
$cases = @(Get-ChildItem -LiteralPath $Packets -Directory | Sort-Object Name)
if (!$cases.Count -or @($cases | Where-Object { Test-Path -LiteralPath (Join-Path $_.FullName 'Step.bin') }).Count) {
    throw 'Для проверки нужны новые пакеты без ранее записанных поправок.'
}
if (-not ('HollowPacketOwner' -as [type])) {
    Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class HollowPacketOwner { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr handle, out uint pid); }'
}

$prior = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = New-Object -ComObject Excel.Application
$own = $false
$book = $null
try {
    [uint32]$owner = 0
    [void][HollowPacketOwner]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$owner)
    if (!$owner -or $owner -in $prior -or (Get-Process -Id $owner).ProcessName -ine 'EXCEL') {
        throw 'Не подтверждён отдельный процесс Excel.'
    }
    $own = $true
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($Source, 0, $true)
    if (!$book.ReadOnly) { throw 'Тестовый источник должен быть открыт только для чтения.' }
    $module = $book.VBProject.VBComponents.Add(1)
    $module.Name = 'modTestHollowBranchPackets'
    $module.CodeModule.AddFromString($testCode)
    $procedure = "'" + $book.Name.Replace("'", "''") + "'!modTestHollowBranchPackets.TestMinimaxPacket"
    $results = foreach ($case in $cases) {
        $result = $excel.Run($procedure, $case.FullName, $false, [bool]$DelayedRows)
        [pscustomobject]@{ Case = $case.Name; Result = $result }
    }
    $results | Format-Table -AutoSize | Out-Host
    [ordered]@{
        SourceSHA256 = $sourceHash
        ReadOnly = $true
        DelayedRows = [bool]$DelayedRows
        OwnerPID = $owner
        Results = @($results)
    } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $Packets 'NativeRun.json') -Encoding UTF8
    if (@($results | Where-Object { $_.Result -ne 'TOTAL_MINIMAX: passed=1; failed=0' }).Count) {
        throw 'VBA отклонил линейную поправку.'
    }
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
if ((Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash -ne $sourceHash) {
    throw 'Исходная книга изменилась во время опыта.'
}
