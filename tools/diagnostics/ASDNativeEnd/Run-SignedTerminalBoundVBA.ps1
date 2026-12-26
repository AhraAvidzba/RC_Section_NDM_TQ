# -------------------- ДЛЯ ТЕСТОВ --------------------
# Компилирует точный исходный код проверки в отдельном экземпляре Excel и запускает двоичный стенд.
param(
    [Parameter(Mandatory)][string]$InputPath,
    [Parameter(Mandatory)][string]$OutputPath
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../../..')).Path
$inputFile = (Resolve-Path -LiteralPath $InputPath).Path
$registered = [IO.Path]::GetFullPath('D:/CodexScratch/RC_Section_NDM_TQ') + [IO.Path]::DirectorySeparatorChar
$results = [IO.Path]::GetFullPath($OutputPath)
if (!$results.StartsWith($registered, [StringComparison]::OrdinalIgnoreCase) -or (Test-Path -LiteralPath $results)) {
    throw 'Для проверки нужен новый каталог внутри папки тестов проекта на диске D.'
}
if ((Get-PSDrive -Name D).Free -lt 5000000000) { throw 'На диске D осталось менее 5 ГБ.' }
[void][IO.Directory]::CreateDirectory($results)
$existing = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Threading;
using System.Runtime.InteropServices;
public static class SignedBoundTestWindow {
    public delegate bool Visit(IntPtr hwnd, IntPtr context);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr handle, out uint pid);
    [DllImport("user32.dll")] private static extern bool EnumWindows(Visit callback, IntPtr context);
    [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr handle, Visit callback, IntPtr context);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetWindowText(IntPtr handle, StringBuilder value, int capacity);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetClassName(IntPtr handle, StringBuilder value, int capacity);
    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr handle, uint message, IntPtr wparam, IntPtr lparam);
    public static Timer Watch(uint pid) {
        return new Timer(unused => {
            EnumWindows((handle, context) => {
                uint owner;
                GetWindowThreadProcessId(handle, out owner);
                if (owner != pid) return true;
                var name = new StringBuilder(128);
                GetClassName(handle, name, name.Capacity);
                if (name.ToString() != "#32770") return true;
                var title = new StringBuilder(128);
                GetWindowText(handle, title, title.Capacity);
                if (!title.ToString().Contains("Visual Basic")) return true;
                EnumChildWindows(handle, (child, more) => {
                    var message = new StringBuilder(512);
                    GetWindowText(child, message, message.Capacity);
                    var value = message.ToString();
                    if (value.Contains("Compile error") || value.Contains("\u041e\u0448\u0438\u0431\u043a\u0430 \u043a\u043e\u043c\u043f\u0438\u043b\u044f\u0446\u0438\u0438")) {
                        PostMessage(handle, 0x111, new IntPtr(1), IntPtr.Zero);
                        return false;
                    }
                    return true;
                }, IntPtr.Zero);
                return true;
            }, IntPtr.Zero);
        }, null, 250, 250);
    }
}
'@

# -------------------- ДЛЯ ТЕСТОВ --------------------
# Импортирует тело UTF-8 исходника прямо в модуль, сохраняя Unicode комментарии в редакторе Excel.
function TestAddCode($project, [string]$name, [int]$kind, [string]$body) {
    $component = $project.VBComponents.Add($kind)
    $component.Name = $name
    $component.CodeModule.AddFromString($body)
}

$excel = $null
$book = $null
$ownedPid = 0
$ownedTicks = 0L
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$owner = 0
    [void][SignedBoundTestWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$owner)
    if (!$owner -or $existing -contains [int]$owner) { throw 'Не удалось получить отдельный экземпляр Excel для теста.' }
    $ownedPid = [int]$owner
    $ownedTicks = (Get-Process -Id $ownedPid).StartTime.ToUniversalTime().Ticks
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Add()
    $project = $book.VBProject

    $names = @('CCoupledHybridFactorization','CCoupledLinearSystem','CCoupledNullSpace',
        'CCoupledMinimaxStep','CCoupledSignedTerminalBound')
    $hashes = [ordered]@{}
    foreach ($name in $names) {
        $file = Join-Path $root "src/Solver/$name.cls"
        $source = [IO.File]::ReadAllText($file)
        $offset = $source.IndexOf('Option Explicit', [StringComparison]::Ordinal)
        if ($offset -lt 0) { throw "Не распознано начало модуля $name." }
        TestAddCode $project $name 2 $source.Substring($offset)
        $hashes[$name] = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash
    }
    $geometry = Join-Path $root 'src/Common/modGeometryTypes.bas'
    $source = [IO.File]::ReadAllText($geometry)
    $parts = @('Option Explicit')
    foreach ($name in @('TDoubleValue','TDoubleWords')) {
        $match = [regex]::Match($source, "(?ms)^Private Type $name\b.*?^End Type\b")
        if (!$match.Success) { throw "Не найден геометрический тип $name." }
        $parts += $match.Value
    }
    foreach ($name in @('IsFiniteDouble','GeomMax','GeomMin')) {
        $match = [regex]::Match($source, "(?ms)^Public Function $name\b.*?^End Function\b")
        if (!$match.Success) { throw "Не найдена геометрическая функция $name." }
        $parts += $match.Value
    }
    TestAddCode $project 'modGeometryTypes' 1 ($parts -join "`n`n")
    $hashes['modGeometryTypes'] = (Get-FileHash -LiteralPath $geometry -Algorithm SHA256).Hash
    $failureTypes = Join-Path $root 'src/Common/modResultStatus.bas'
    $enum = [regex]::Match([IO.File]::ReadAllText($failureTypes), '(?ms)^Public Enum ESolverFailureCode\b.*?^End Enum\b')
    if (!$enum.Success) { throw 'Не найдено объявление кодов отказа решателя.' }
    TestAddCode $project 'modResultStatus' 1 ("Option Explicit`n`n" + $enum.Value)
    $hashes['modResultStatus'] = (Get-FileHash -LiteralPath $failureTypes -Algorithm SHA256).Hash
    $bench = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'TestSignedTerminalBound.bas'))
    TestAddCode $project 'modTestSignedTerminalBound' 1 $bench.Substring($bench.IndexOf('Option Explicit'))

    $excel.VBE.ActiveVBProject = $project
    $compile = $excel.VBE.CommandBars.FindControl(1, 578)
    if (!$compile) { throw 'Недоступна компиляция VBA.' }
    $watch = [SignedBoundTestWindow]::Watch($owner)
    try { if ($compile.Enabled) { $compile.Execute() } } finally { $watch.Dispose() }
    if ($compile.Enabled) {
        $pane = $excel.VBE.ActiveCodePane
        [int]$line = 0; [int]$column = 0; [int]$last = 0; [int]$endColumn = 0
        $pane.GetSelection([ref]$line, [ref]$column, [ref]$last, [ref]$endColumn)
        throw "Ошибка компиляции $($pane.CodeModule.Parent.Name), строка ${line}: $($pane.CodeModule.Lines($line, 1))"
    }
    $file = Join-Path $results 'Bounds.tsv'
    $result = $excel.Run("'$($book.Name)'!modTestSignedTerminalBound.TestRunSignedTerminalBound", $inputFile, $file)
    if ($result -ne 'OK' -or !(Test-Path -LiteralPath $file -PathType Leaf)) { throw 'Стенд не закончил проверки.' }
    [ordered]@{ ExcelVersion = $excel.Version; OwnerStartTicks = $ownedTicks; Sources = $hashes;
        InputSHA256 = (Get-FileHash -LiteralPath $inputFile -Algorithm SHA256).Hash } |
        ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $results 'NativeRun.json') -Encoding UTF8
    Get-Content -LiteralPath $file
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) {
        if ($ownedPid) { $excel.Quit() }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    if ($ownedPid) {
        $owned = Get-Process -Id $ownedPid -ErrorAction SilentlyContinue
        if ($owned -and $owned.ProcessName -eq 'EXCEL' -and $owned.StartTime.ToUniversalTime().Ticks -eq $ownedTicks) {
            Stop-Process -InputObject $owned
        }
    }
}
