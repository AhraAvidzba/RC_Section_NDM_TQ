# ==========================================================================
# ДЛЯ ТЕСТОВ. Выполняет один холодный поиск ASD на контрольном контуре.
# Использует копию доверенной сборки и проверяет владельца процесса Excel.
# ==========================================================================
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$SourceSha256,
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][ValidateSet('Circle','Ring','TwoHoles')][string]$Shape,
    [ValidateRange(25,100000)][int]$ForcePointTarget=25,
    [switch]$UseSlices,
    [switch]$Full,
    [ValidateRange(1,240)][double]$Seconds=120,
    [string]$LoadPath='LambdaAll6'
)
$ErrorActionPreference='Stop'
$testRoot='D:\CodexScratch\RC_Section_NDM_TQ'
$path=[IO.Path]::GetFullPath($Folder)
if (-not $path.StartsWith($testRoot+'\',[StringComparison]::OrdinalIgnoreCase)) {throw 'Укажите каталог опыта внутри папки проекта на D.'}
if (Test-Path -LiteralPath $path) {throw 'Укажите новый каталог испытания.'}
$original=(Resolve-Path -LiteralPath $Source).Path
$digest=(Get-FileHash -LiteralPath $original -Algorithm SHA256).Hash
if ($digest -ine $SourceSha256) {throw 'Хеш исходной книги отличается от проверенной сборки.'}
[void][IO.Directory]::CreateDirectory($path)
$route=Join-Path $path 'Route.xlsm'
Copy-Item -LiteralPath $original -Destination $route
$excel=$null
$book=$null
$ownerId=0
$ownerStart=0
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class ContourASDExcel { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr handle, out uint id); }'
try {
    $prior=@(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object {
        [pscustomobject]@{ID=$_.Id;UtcTicks=$_.StartTime.ToUniversalTime().Ticks}
    })
    $excel=New-Object -ComObject Excel.Application
    [uint32]$id=0
    [void][ContourASDExcel]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$id)
    $process=Get-Process -Id $id
    $ticks=$process.StartTime.ToUniversalTime().Ticks
    if (@($prior | Where-Object {$_.ID -eq $id -and $_.UtcTicks -eq $ticks}).Count -or $process.ProcessName -ne 'EXCEL') {
        throw 'COM вернул уже открытый сеанс Excel. Он останется открытым.'
    }
    $ownerId=[int]$id
    $ownerStart=$ticks
    [ordered]@{PID=$ownerId;UtcTicks=$ownerStart;Prior=$prior;Source=$digest} |
        ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $path 'OwnedExcel.json') -Encoding UTF8
    $excel.Visible=$false
    $excel.DisplayAlerts=$false
    $excel.EnableEvents=$false
    $excel.AutomationSecurity=1
    $book=$excel.Workbooks.Open($route,0,$true)
    if (-not $book.ReadOnly) {throw 'Книга опыта должна открываться только для чтения.'}
    $result=[string]$excel.Run("'Route.xlsm'!modTestContourQuadrature.TestContourASD",$Shape,[bool]$UseSlices,[int]$ForcePointTarget,[bool]$Full,$Seconds,$LoadPath)
    [IO.File]::WriteAllText((Join-Path $path 'Trace.txt'),$result,[Text.UTF8Encoding]::new($true))
    if ($result.StartsWith('EXCEPTION')) {throw $result}
    $result -split '\r?\n' | Where-Object {$_ -match '^(Shape|Slices|Full|ForceTarget|Path|SetupSeconds|ElapsedSeconds|Direct|Capacity|Reason|Lambda)='}
} finally {
    try {
        if ($null -ne $book) {
            try {$book.Close($false)} finally {[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}
        }
    } finally {
        if ($null -ne $excel) {
            try {
                if ($ownerId -gt 0) {
                    $current=Get-Process -Id $ownerId -ErrorAction SilentlyContinue
                    if ($null -ne $current -and $current.ProcessName -eq 'EXCEL' -and
                        $current.StartTime.ToUniversalTime().Ticks -eq $ownerStart) {$excel.Quit()}
                }
            } finally {[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
        }
    }
}
if ((Get-FileHash -LiteralPath $route -Algorithm SHA256).Hash -ine $digest -or
    (Get-FileHash -LiteralPath $original -Algorithm SHA256).Hash -ine $digest) {throw 'Книга изменилась во время опыта.'}
