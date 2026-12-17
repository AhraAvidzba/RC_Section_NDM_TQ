# ДЛЯ ТЕСТОВ. Сверяет вывод силовых точек из повторно открытого расчётного файла.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Folder,
    [ValidateRange(1,100000)][int]$ExpectedPoints = 100,
    [switch]$AutoCAD
)
$ErrorActionPreference = 'Stop'
$root = 'D:\CodexScratch\RC_Section_NDM_TQ\'
$folderPath = [IO.Path]::GetFullPath($Folder)
if (-not $folderPath.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) -or
    (Test-Path -LiteralPath $folderPath)) {
    throw 'Укажите новый каталог проверки на диске D.'
}
[void][IO.Directory]::CreateDirectory($folderPath)
$Source = (Resolve-Path -LiteralPath $Source).Path
$bookPath = Join-Path $folderPath 'Display.xlsm'
Copy-Item -LiteralPath $Source -Destination $bookPath
$sourceSnapshot = Join-Path (Split-Path -Parent $Source) 'NDM_Snapshot.ndm'
if (Test-Path -LiteralPath $sourceSnapshot) { Copy-Item -LiteralPath $sourceSnapshot -Destination $folderPath }
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class ForcePointDisplayOwner { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p); }'

# Идентифицирует собственный Windows-процесс до любых изменений.
function Get-OfficeOwner([IntPtr]$Window, [int[]]$Previous) {
    [uint32]$id = 0
    [void][ForcePointDisplayOwner]::GetWindowThreadProcessId($Window,[ref]$id)
    if ($id -eq 0 -or $id -in $Previous) { throw 'Запущен уже существующий экземпляр приложения.' }
    Get-Process -Id $id
}
# Сверяет время запуска перед закрытием экземпляра, чтобы исключить повторное использование PID.
function Test-SameOfficeOwner($Owner) {
    if ($null -eq $Owner) { return $false }
    $process = Get-Process -Id $Owner.Id -ErrorAction SilentlyContinue
    return ($null -ne $process -and $process.StartTime -eq $Owner.StartTime)
}

$excel = $null; $book = $null; $excelOwner = $null
$acad = $null; $cadOwner = $null; $document = $null
$proof = [ordered]@{}
try {
    $previous = @(Get-Process Excel -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $excel = New-Object -ComObject Excel.Application
    $excelOwner = Get-OfficeOwner ([IntPtr]$excel.Hwnd) $previous
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($bookPath,0,$false)
    $settings = $book.Names.Item('rngSystemSettings').RefersToRange
    $inputs = $settings.Value2
    $cells = @{}
    for ($i=2; $i -le $inputs.GetLength(0); $i++) {
        $key = [string]$inputs.GetValue($i,1)
        if ($key) { $cells[$key] = $i }
    }
    $header = $cells['[Силовые точки]']
    if ($header -ne ($cells['Mesh.BoundarySubdivisions'] + 2)) { throw 'Подблок должен идти сразу за настройками сетки.' }
    $expectedKeys = 'Coupled.IntegrationMode','Coupled.ForcePointTarget','Coupled.BoundaryPointTarget','Output.ForcePoints'
    for ($i=0; $i -lt $expectedKeys.Count; $i++) {
        if ($cells[$expectedKeys[$i]] -ne ($header+$i+1)) { throw "Нарушена раскладка ключа $($expectedKeys[$i])." }
    }
    $display = $settings.Cells.Item($cells['Output.ForcePoints'],2)
    if ($display.Value2 -ne 'No' -or $display.Validation.Type -ne 3) { throw 'Нет выключенного переключателя вывода по умолчанию.' }
    $list = [string]$display.Validation.Formula1
    $choices = $list -split '[,;]'
    if (($choices -join ',') -cne 'Yes,No' -or -not $display.Validation.InCellDropdown) {
        throw "Неверные пункты проверки Excel: $list"
    }
    $proof['Dropdown'] = $list
    $proof['ConfigRows'] = $settings.Cells.Item($header,1).Row.ToString() + '–' + $display.Row
    $storage = [string]$inputs.GetValue($cells['Results.SnapshotStorage'],2)
    $proof['Storage'] = $storage
    $profiles = $book.Names.Item('rngCalculationProfiles').RefersToRange
    $profileValues = $profiles.Value2
    $state = $null
    for ($i=2; $i -le $profileValues.GetLength(0); $i++) {
        if ($profileValues.GetValue($i,2) -eq 'Visualization.State') { $state = $profiles.Cells.Item($i,3); break }
    }
    if ($null -eq $state) { throw 'Не найдена настройка Visualization.State профиля PR1.' }
    $chart = $book.Worksheets.Item('Расчет').ChartObjects().Item('chtNDMSectionPlot').Chart
    $prefix = "'Display.xlsm'!"
    foreach ($case in @('StrengthState','CapacityState')) {
        $state.Value2 = $case
        foreach ($choice in @('Yes','No')) {
            $display.Value2 = $choice
            if (-not $display.Validation.Value) { throw "Вариант $choice отклонён проверкой Excel." }
            [void]$excel.Run($prefix+'modWorkbookCalculation.UpdateSectionPlotForWorkbook',$book)
            $count = 0
            foreach ($shape in $chart.Shapes) {
                if ($shape.Name -like 'NDMPlot_ForcePoint*') {
                    if ($shape.Line.ForeColor.RGB -ne 255 -or [Math]::Abs($shape.Line.Weight-2.0) -gt 0.00001) {
                        throw 'Excel построил маркер с неверным цветом или толщиной.'
                    }
                    $count++
                }
            }
            $expected = if ($choice -eq 'Yes') { 2*$ExpectedPoints } else { 0 }
            if ($count -ne $expected) { throw "Для $case и $choice Excel получил $count штрихов вместо $expected." }
            $proof["Excel $case $choice"] = $count
        }
    }
    $display.Value2 = 'Yes,No'
    if ($display.Validation.Value) { throw 'Склеенные варианты ошибочно проходят проверку.' }
    $display.Value2 = 'AutoCAD'
    if ($display.Validation.Value) { throw 'Постороннее значение ошибочно прошло проверку.' }
    $display.Value2 = 'No'
    $state.Value2 = 'StrengthState'
    if ($AutoCAD) {
        $previousCad = @(Get-Process acad -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
        $acad = New-Object -ComObject AutoCAD.Application.24.2
        $cadOwner = Get-OfficeOwner ([IntPtr][long]$acad.HWND) $previousCad
        $acad.Visible = $false
        $document = $acad.Documents.Add()
        foreach ($choice in @('No','Yes')) {
            $display.Value2=$choice
            [void]$excel.Run($prefix+'modAutoCADStressExport.Audit03ExportAutoCADDocumentForTests',$document)
            $count = 0
            foreach ($entity in $document.ModelSpace) {
                if ($entity.Layer -eq 'RC_NDM_ForcePoints') {
                    if ($entity.ObjectName -ne 'AcDbPolyline' -or $entity.Color -ne 1 -or $entity.ConstantWidth -le 0) {
                        throw 'AutoCAD построил маркер с неверным типом, цветом или шириной.'
                    }
                    $count++
                }
            }
            $expected = if ($choice -eq 'Yes') { 2*$ExpectedPoints } else { 0 }
            if ($count -ne $expected) { throw "AutoCAD получил $count штрихов вместо $expected." }
            $proof["AutoCAD $choice"] = $count
        }
    }
    $proof['Status'] = 'PASS'
}
finally {
    if (Test-SameOfficeOwner $cadOwner) {
        if ($null -ne $document) { $document.Close($false) }
        $acad.Quit()
    }
    if (Test-SameOfficeOwner $excelOwner) {
        if ($null -ne $book) { $book.Close($false) }
        $excel.Quit()
    }
    $proof | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $folderPath 'DisplayVerification.json') -Encoding UTF8
}
