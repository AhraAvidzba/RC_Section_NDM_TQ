# Проверяет путь от числового поля Config до сохранённой сводки и усилий Results в настоящем Excel.
param(
    [Parameter(Mandatory=$true)][string]$SourceWorkbook,
    [Parameter(Mandatory=$true)][string]$Folder,
    [Parameter(Mandatory=$true)][double]$Seconds,
    [switch]$Automatic,
    [switch]$Sequential,
    [switch]$VerifyCalculationBudget,
    [ValidateSet('Empty','Reached','Physical')][string]$Expected='Reached',
    [ValidateSet('Compression','Tension')][string]$AxialSign='Compression'
)
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../..')).Path
$source=(Resolve-Path -LiteralPath $SourceWorkbook).Path
$folderPath=[IO.Path]::GetFullPath($Folder)
if (!$folderPath.StartsWith('D:\CodexScratch\RC_Section_NDM_TQ\',[StringComparison]::OrdinalIgnoreCase)) {throw 'Укажите отдельную папку проверки на диске D.'}
New-Item -ItemType Directory -Path $folderPath -ErrorAction Stop | Out-Null
$path=Join-Path $folderPath 'RC_Section_NDM_Test.xlsm'
Copy-Item -LiteralPath $source -Destination $path
Add-Type -AssemblyName System.IO.Compression.FileSystem
$archive=[IO.Compression.ZipFile]::OpenRead((Join-Path $root 'docs/reports/Coupled6DFullMaterialDemo_2026-12-01.zip'))
try {
    $reader=[IO.StreamReader]::new($archive.GetEntry('Trial01/Input.json').Open())
    try {$plan=$reader.ReadToEnd() | ConvertFrom-Json} finally {$reader.Dispose()}
} finally {$archive.Dispose()}
function Put-Value($Cell,$Value) {
    [void]$Cell.GetType().InvokeMember('Value2',[Reflection.BindingFlags]::SetProperty,$null,$Cell,([object[]]@($Value)))
}
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public class TimeLimitOwner { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr window,out uint processId); }'
$excel=$null
$book=$null
try {
    $excel=New-Object -ComObject Excel.Application
    $excel.Visible=$false
    $excel.DisplayAlerts=$false
    $excel.EnableEvents=$false
    $excel.AutomationSecurity=1
    [uint32]$owner=0
    [void][TimeLimitOwner]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$owner)
    $ticks=(Get-Process -Id $owner).StartTime.ToUniversalTime().Ticks
    @{PID=$owner;StartTicksUTC=[string]$ticks} | ConvertTo-Json | Set-Content (Join-Path $folderPath 'Owner.json')
    $book=$excel.Workbooks.Open($path,0,$false)
    $contract=$excel.Run("'"+$book.Name+"'!modTestCapacityTimeLimit.TestCapacityTimeLimitContract")
    if ($contract -notmatch 'passed=1; failed=0') {throw $contract}
    $cfg=$book.Worksheets.Item('Config')
    $criteria=$book.Names.Item('rngCapacityCriteria').RefersToRange
    $settings=$book.Names.Item('rngSystemSettings').RefersToRange
    $settingKeys=$settings.Columns.Item(1).Value2
    $settingAddresses=@{}
    for ($i=2; $i -le $settingKeys.GetLength(0); $i++) {
        $key=[string]$settingKeys.GetValue($i,1)
        if ($key) {$settingAddresses[$key]='B'+($settings.Row+$i-1)}
    }
    # Архив опыта содержит прежние адреса. Настройки, перемещённые на Config, восстанавливаем по ключам.
    $archivedSettings=@{
        B39='Solver.MaxIterations'; B50='Capacity.SolverMaxIterations'; B54='Capacity.MaxLambda'
        B56='Capacity.InitialLambda'; B57='Capacity.ToleranceLambda'; B157='Coupled.BoundaryPointTarget'
        B160='Capacity.CoupledRelativeTolerancePercent'; B161='Coupled.IntegrationMode'; B162='Coupled.ForcePointTarget'
    }
    if ($criteria.Rows.Count -ne 7 -or $criteria.Cells(7,2).Value2 -ne 240) {throw 'Неверный начальный лимит времени в собранной книге.'}
    if ($VerifyCalculationBudget) {
        . (Join-Path $root 'tools/build_workbook/SettingsCatalog.ps1')
        Add-CapacityTimeCriterion $book $criteria
    }
    $cfg.Range('H71:V100').ClearContents()
    $loadColumnFromArchive=@{N71='M71';O71='N71';P71='O71';Q71='P71'}
    foreach ($sheet in $plan.cells.PSObject.Properties) {
        $ws=$book.Worksheets.Item($sheet.Name)
        foreach ($entry in $sheet.Value.PSObject.Properties) {
            $address=$entry.Name
            if ($sheet.Name -eq 'Config') {
                if ($address -in 'B158','B159','I132','M71') {continue}
                if ($archivedSettings.ContainsKey($address)) {$address=$settingAddresses[$archivedSettings[$address]]}
                if ($loadColumnFromArchive.ContainsKey($address)) {$address=$loadColumnFromArchive[$address]}
                if ($address -eq 'I131') {$address='I149'}
                if ($address -eq 'I22') {$address='I146'}
                if ($address -eq 'J22') {$address='J146'}
                if ($address -match '^([H-N])(135|136)$') {$address=$Matches[1]+([int]$Matches[2]+19)}
            }
            $cell=$ws.Range($address)
            $value=$entry.Value[1]
            switch ($entry.Value[0]) {
                'formula' {$cell.Formula='='+$value}
                'n' {Put-Value $cell ([Convert]::ToDouble($value,[Globalization.CultureInfo]::InvariantCulture))}
                default {Put-Value $cell ([string]$value)}
            }
        }
    }
    Put-Value $cfg.Range('I13') $AxialSign
    Put-Value $cfg.Range($settingAddresses['Coupled.ForcePointTarget']) ([double]25)
    if ($Automatic) {Put-Value $cfg.Range($settingAddresses['Coupled.IntegrationMode']) 'Auto'}
    $criteria.Cells(6,2).ClearContents()
    Put-Value $criteria.Cells(7,2) $Seconds
    if ($Expected -eq 'Physical') {
        $cfg.Range('O71:P71').ClearContents()
        foreach ($column in 'Q','R','S','T','U','V') {$cfg.Range($column+'71').Formula='=1'}
        $action=if ($AxialSign -eq 'Compression') {'растяжение'} else {'сжатие'}
        Put-Value $cfg.Range('M71') ("N — "+$action+" 500 кН, Mx = −50, My = +15, T = +5 кН·м.")
    } else {
        # Для отдельного пути должна успеть целиком приложиться постоянная нагрузка.
        $baseLoads=@{I71=-100;J71=-8;K71=3;N71=1;O71=12;P71=-9}
        foreach ($address in $baseLoads.Keys) {Put-Value $cfg.Range($address) ([double]$baseLoads[$address]/9.80665)}
        $cfg.Range('U71').Formula='=1'
    }
    if ($VerifyCalculationBudget) {
        $settings=$book.Names.Item('rngSystemSettings').RefersToRange
        $reportIndex=$excel.WorksheetFunction.Match('General.ExecutionReportEnabled',$settings.Columns.Item(1),0)
        $settings.Cells.Item([int]$reportIndex,2).Value2='Yes'
    }
    $excel.Calculate()
    if ([Math]::Abs($cfg.Range('I22').Value2-0.018) -gt 1e-12 -or [Math]::Abs($cfg.Range('J22').Value2-0.025) -gt 1e-12) {
        throw 'Входные пределы деформаций стали не соответствуют примеру.'
    }
    $macro="'"+$book.Name+"'!modWorkbookCalculation."
    $geometry=$excel.Run($macro+'FormSectionForWorkbook',$book)
    if ($geometry -notmatch 'сформирован|построен|элементов бетона') {throw $geometry}
    $watch=[Diagnostics.Stopwatch]::StartNew()
    $notice=$excel.Run($macro+'RunSectionCalculationForWorkbook',$book,$false)
    $watch.Stop()
    $book.Save()
    $book.Close($false)
    $book=$excel.Workbooks.Open($path,0,$true)
    $row=$book.Names.Item('rngStrengthSummaryAnchor').RefersToRange.Resize(1,65).Value2
    $props=$book.Names.Item('rngNDMSectionProperties').RefersToRange.Cells(1,1).Resize(5000,6).Value2
    $states=@{}
    for ($i=2;$i -le $props.GetLength(0);$i++) {
        $key=[string]$props[$i,3]
        if ($key -like 'Coupled.Capacity.*') {$states[$key]=$props[$i,4]}
    }
    if ($book.Worksheets.Item('Config').Range('I13').Value2 -cne $AxialSign) {throw 'Изменилось правило знака продольной силы.'}
    $result=[ordered]@{seconds=$Seconds;total_seconds=$watch.Elapsed.TotalSeconds;expected=$Expected;axial_sign=$AxialSign;contract=$contract;comment=$row[1,2];overall=$row[1,3];capacity=$row[1,52];lambda=$row[1,38];properties=$states;notice=$notice}
    if ($VerifyCalculationBudget) {
        $report=Get-Content -LiteralPath (Join-Path $folderPath 'RC_Section_NDM_execution_report.txt') -Raw
        $direct=[regex]::Match($report,'Расчётное время прямого связанного НДС: ([0-9.]+) с')
        $combined=[regex]::Match($report,'Расчётное время связанного сочетания: ([0-9.]+) с из ([0-9.]+) с')
        if (!$direct.Success -or !$combined.Success) {throw 'Отчёт не содержит длительности обоих этапов связанного расчёта.'}
        $result.direct_seconds=[double]$direct.Groups[1].Value
        $result.calculation_seconds=[double]$combined.Groups[1].Value
        $result.calculation_limit_seconds=[double]$combined.Groups[2].Value
        $expectedLimit=if ($Automatic) {600} else {[Math]::Min(600,$Seconds)}
        if ($result.calculation_limit_seconds -ne $expectedLimit -or $result.direct_seconds -le 0 -or
                $result.calculation_seconds -lt $result.direct_seconds -or $result.calculation_seconds -ge $result.total_seconds) {
            throw 'Неверные границы таймера связанного расчёта.'
        }
        if ($Expected -ne 'Physical' -and !$Automatic -and $result.calculation_seconds -lt $expectedLimit) {
            throw 'Остановка TimeOut произошла до истечения единого расчётного срока.'
        }
        if ($book.Names.Item('rngCapacityCriteria').RefersToRange.Cells.Item(7,1).Value2 -cne 'Время расчёта, с') {
            throw 'Подпись общего таймера не сохранилась после повторного открытия книги.'
        }
    }
    $result | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $folderPath 'Results.json') -Encoding UTF8
    if ($Expected -eq 'Physical') {
        if ($row[1,52] -notin 'OK','FAIL' -or [double]$row[1,38] -le 0) {throw "Материальный предел не подтверждён: $notice"}
        if ($AxialSign -eq 'Compression') {
            # Отрицательный ввод означает растяжение; эталон сохранён в CoupledCapacityTimeLimit_2026-12-02.zip.
            $factor = [double]$row[1,38]
            if ($row[1,52] -cne 'FAIL' -or [Math]::Abs($factor / 0.671861654170832 - 1) -gt 0.02) {
                throw 'Смешанный путь с продольным растяжением вышел за пределы численной регрессии.'
            }
        } elseif ($row[1,52] -cne 'OK' -or [double]$row[1,38] -lt 1) {
            throw 'В контрольном примере с продольным сжатием потеряно равновесие при заданной нагрузке.'
        }
    } else {
        if ($row[1,52] -cne 'TimeOut' -or $states['Coupled.Capacity.ResultCode'] -cne 'TIME_LIMIT_REACHED') {throw "Неверная причина остановки: $notice"}
        foreach ($column in 38..44+51) {if ($null -ne $row[1,$column]) {throw "Ложное предельное значение в столбце $column."}}
        $hasBound=$states.ContainsKey('Coupled.Capacity.LowerLambda')
        if ($hasBound -ne ($Expected -eq 'Reached')) {throw 'Неверное наличие подтверждённой точки пути.'}
        $loadValues=$book.Worksheets.Item('Config').Range('H71:P71').Value2
        $k=0
        foreach ($component in 'N','Mx','My','T','Qx','Qy') {
            $key='Coupled.Capacity.Reached.'+$component
            if ($states.ContainsKey($key) -ne $hasBound) {throw "Неверное наличие $key."}
            if ($hasBound) {
                $index=@(2,3,4,7,8,9)[$k]
                $expectedValue=[double]$loadValues[1,$index]
                if ($component -eq 'Qx') {$expectedValue *= $states['Coupled.Capacity.LowerLambda']}
                if ([Math]::Abs($states[$key]-$expectedValue) -gt 1e-8*(1+[Math]::Abs($expectedValue))) {throw "Усилие $component не соответствует пути Qx и точке приложения."}
            }
            $k++
        }
    }
    Write-Output ("PASS {0}: {1}, {2:F2} с. {3}" -f $Expected,$row[1,52],$watch.Elapsed.TotalSeconds,$row[1,2])
} finally {
    if ($book) {$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}
    if ($excel) {$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
    Remove-Variable cfg,criteria,ws,cell -ErrorAction SilentlyContinue
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
    if ($owner) {
        $process=Get-Process -Id $owner -ErrorAction SilentlyContinue
        if ($process -and $process.StartTime.ToUniversalTime().Ticks -eq $ticks) {
            if (!$process.WaitForExit(5000)) {throw "Процесс проверочного Excel $owner не завершился."}
        }
    }
}
