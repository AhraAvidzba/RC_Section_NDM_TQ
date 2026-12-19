# ДЛЯ ТЕСТОВ. Прямоугольник 300×500, шесть ненулевых усилий и выбранные признаки масштабирования.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Folder,
    [ValidateRange(1,63)][int]$Mask = 52,
    [ValidateRange(2,100000)][int]$MaxLambda = 100,
    [switch]$Full,
    [switch]$VerifyPriorPeak,
    [switch]$VerifyRecoveredCompression,
    [switch]$VerifyDepartureRetry,
    [switch]$VerifySpatialHandoff,
    [switch]$VerifyShortenedDecline,
    [switch]$VerifyMixedQx,
    [switch]$VerifyMixedQy,
    [switch]$VerifyMixedQxy,
    [switch]$All6Fixture,
    [switch]$All6HalfShear,
    [switch]$DirectSingles,
    [switch]$PlanarSingles,
    [ValidateSet('Ignore','UseDiagram')][string]$PlanarTension = 'Ignore',
    [ValidateSet('Rectangle','CompositeRectangles','Circle','PointedSection','HollowRectangle','Annulus')][string]$GeometryFixture = 'Rectangle',
    [ValidateSet('Original','QuarterTurn','MirrorX')][string]$Orientation,
    [Alias('SoleComponentLoad')][double]$SoleSpatialLoad,
    [switch]$ReverseMy,
    [ValidateSet('User','Auto')][string]$IntegrationMode = 'User',
    [ValidateSet('Excel','File')][string]$SnapshotStorage = 'Excel',
    [ValidateRange(25,100000)][int]$ForcePointTarget = 25,
    [ValidateScript({$_ -gt 0 -and -not [double]::IsInfinity($_)})][double]$CompressionLimit = 0.0035,
    [switch]$LegacySteelLimits,
    [ValidateScript({$_ -gt 0 -and -not [double]::IsInfinity($_)})][double]$HoopSpacing = 37.5,
    [ValidateRange(1,86399)][int]$SearchSeconds,
    [switch]$UseExactYieldRatio,
    [switch]$MatrixCase,
    [switch]$ExpectTimeOut,
    [switch]$ExpectDescendingNumFail,
    [switch]$ExpectPathOrigin,
    [switch]$ExpectSearchBound
)
$ErrorActionPreference = 'Stop'

# Находит строку по блоку и ключу, включая обе круговые семьи с одинаковыми ключами рядов.
function Get-FixtureGeometryRow([object]$Range, [string]$Block, [string]$Key) {
    $values=$Range.Value2
    $active=''
    for ($i=1; $i -le $values.GetLength(0); $i++) {
        if ($i+2 -le $values.GetLength(0) -and $values.GetValue($i+2,1) -eq 'key') {
            $active=[string]$values.GetValue($i,1)
        }
        if ($active -eq $Block -and $values.GetValue($i,1) -eq $Key) {return ([int]$Range.Row+$i-1)}
    }
    return 0
}

# Ранее записанные специальные испытания сохраняют собственную асимметричную сталь.
if ($VerifyPriorPeak -or $VerifyRecoveredCompression -or $VerifyDepartureRetry -or $VerifySpatialHandoff -or
    $VerifyShortenedDecline -or $VerifyMixedQx -or $VerifyMixedQy -or $VerifyMixedQxy) {
    if (-not $PSBoundParameters.ContainsKey('CompressionLimit')) { $CompressionLimit=0.001 }
    $LegacySteelLimits=$true
}
if ($All6Fixture) { $LegacySteelLimits=$true }

# Читает адреса настроек по ключам. Прогоны поддерживают прежнюю и текущую раскладки Config.
function Get-ConfigValueAddresses([object]$Book) {
    $settings = $Book.Names.Item('rngSystemSettings').RefersToRange
    $data = $settings.Value2
    $addresses = @{}
    for ($i = 2; $i -le $data.GetLength(0); $i++) {
        $key = [string]$data.GetValue($i, 1)
        if ($key -and $key.Contains('.') -and -not $key.StartsWith('[')) {
            $addresses[$key] = 'B' + ($settings.Row + $i - 1)
        }
    }
    return $addresses
}
$invariantCulture = [Globalization.CultureInfo]::InvariantCulture
if ($GeometryFixture -ne 'Rectangle' -and (-not $MatrixCase -or $IntegrationMode -ne 'User' -or
    $DirectSingles -or $All6Fixture -or $VerifyPriorPeak -or $VerifyRecoveredCompression -or $VerifyDepartureRetry -or
    $VerifySpatialHandoff -or $VerifyShortenedDecline -or $VerifyMixedQx -or $VerifyMixedQy -or $VerifyMixedQxy)) {
    throw 'Для рецепта сечения используйте матричную проверку User по выбранному пути без прямоугольных эталонов.'
}
if ($IntegrationMode -eq 'Auto' -and ($PSBoundParameters.ContainsKey('ForcePointTarget') -or
    $VerifyDepartureRetry -or $VerifySpatialHandoff -or $VerifyShortenedDecline -or
    $VerifyMixedQx -or $VerifyMixedQy -or $VerifyMixedQxy)) {
    throw 'Для проверки Auto оставьте ручную цель силовой квадратуры пустой.'
}
$single = $PSBoundParameters.ContainsKey('SoleSpatialLoad')
if ($PSBoundParameters.ContainsKey('PlanarTension') -and -not $PlanarSingles) {
    throw 'Режим растянутого бетона для сравнения относится только к серии -PlanarSingles.'
}
if ($PlanarSingles -and ($single -or $DirectSingles -or $All6Fixture -or $Orientation -or $ReverseMy -or
    -not $MatrixCase -or -not $Full -or $IntegrationMode -ne 'User' -or $SnapshotStorage -ne 'Excel')) {
    throw 'Для штатной проверки N и изгиба используйте отдельную серию -MatrixCase -Full с выводом в Excel.'
}
if ($Orientation) {
    $circleCase = $GeometryFixture -eq 'Circle' -and $Mask -eq 63 -and $Orientation -ne 'MirrorX'
    $hollowCase = $GeometryFixture -eq 'HollowRectangle' -and $Mask -eq 32 -and $Orientation -ne 'QuarterTurn'
    if ($single -or $ReverseMy -or -not ($circleCase -or $hollowCase)) {
        throw 'Для поворота круга выберите Circle и All6. Для отражения полого сечения выберите HollowRectangle и Qy.'
    }
}
if ($ReverseMy -and ($single -or $All6Fixture -or $DirectSingles -or -not $MatrixCase)) {
    throw 'Обратный знак My применяется к смешанному сочетанию без эталона отдельной нагрузки.'
}
if ($single -and ($DirectSingles -or $Mask -notin 1,2,4,8,16,32 -or $SoleSpatialLoad -eq 0.0 -or
    [double]::IsNaN($SoleSpatialLoad) -or [double]::IsInfinity($SoleSpatialLoad))) {
    throw 'Для одиночной нагрузки выберите одну из шести компонент и конечную ненулевую величину.'
}
if ($All6HalfShear -and (-not $All6Fixture -or $HoopSpacing -ne 37.5)) {
    throw 'Для All6 с половинными поперечными силами задайте -All6Fixture и шаг хомута 37,5 мм.'
}
if ($All6Fixture) {
    if ($single -or $DirectSingles -or $Mask -ne 63 -or -not $Full -or $IntegrationMode -ne 'User' -or
        $ForcePointTarget -ne 225 -or $CompressionLimit -ne 0.0035 -or $HoopSpacing -notin 37.5,150 -or -not $UseExactYieldRatio) {
        throw 'Для тяжёлого All6 задайте -Mask 63 -Full -ForcePointTarget 225 -CompressionLimit 0.0035 -UseExactYieldRatio и шаг хомута 37,5 или 150 мм.'
    }
    $catalog = Get-Content -LiteralPath (Join-Path $PSScriptRoot '../../tests/fixtures/ConcreteCapacityPaths.json') -Raw | ConvertFrom-Json
    $fixture = if ($All6HalfShear) { $catalog.cases.All6Q50 } elseif ($HoopSpacing -eq 150) { $catalog.cases.All6Hoop } else { $catalog.cases.All6 }
}
if ($ExpectSearchBound -and (-not $Full -or -not $MatrixCase -or $ExpectTimeOut -or $DirectSingles -or $VerifyPriorPeak)) {
    throw 'Границу поиска проверяйте в полном матричном расчёте без проверки других причин остановки.'
}
if ($ExpectTimeOut -and (-not $PSBoundParameters.ContainsKey('SearchSeconds') -or $DirectSingles -or $VerifyPriorPeak)) {
    throw 'Для проверки причины TimeOut задайте бюджет одного поиска предела.'
}
if ($ExpectDescendingNumFail -and ($ExpectTimeOut -or $ExpectSearchBound -or $DirectSingles -or $VerifyPriorPeak)) {
    throw 'Для проверки несходимости выберите один ожидаемый исход поиска.'
}
if ($ExpectPathOrigin -and (-not $Full -or $ExpectTimeOut -or $ExpectSearchBound -or $ExpectDescendingNumFail -or
    $DirectSingles -or $VerifyPriorPeak -or $VerifyRecoveredCompression -or $VerifyDepartureRetry -or
    $VerifySpatialHandoff -or $VerifyShortenedDecline -or $VerifyMixedQx -or $VerifyMixedQy -or $VerifyMixedQxy)) {
    throw 'Для проверки нулевой переменной нагрузки запустите обычный полный поиск.'
}
if ($VerifyPriorPeak -and ($Mask -ne 50 -or -not $Full -or $DirectSingles)) {
    throw 'Для проверки максимума перед предельным сжатием выберите полный путь Mx+Qx+Qy.'
}
if ($VerifyRecoveredCompression -and ($Mask -ne 50 -or -not $Full -or $DirectSingles -or $VerifyPriorPeak -or $ExpectTimeOut -or $ExpectDescendingNumFail)) {
    throw 'Для проверки восстановления сжатия выберите полный Mx+Qx+Qy с ожидаемым материальным окончанием.'
}
if ($VerifyDepartureRetry -and ($Mask -ne 38 -or -not $Full -or $DirectSingles -or $ExpectTimeOut -or $ExpectDescendingNumFail -or
    $CompressionLimit -ne 0.001 -or $HoopSpacing -ne 37.5 -or $ForcePointTarget -ne 25 -or -not $UseExactYieldRatio)) {
    throw 'Для проверки повторного поиска используйте полный контрольный Mx+My+Qy с точным коэффициентом ASD.'
}
if ($VerifySpatialHandoff -and ($Mask -ne 62 -or -not $Full -or $DirectSingles -or $ExpectTimeOut -or $ExpectDescendingNumFail -or
    $CompressionLimit -ne 0.001 -or $HoopSpacing -ne 37.5 -or $ForcePointTarget -ne 100 -or -not $UseExactYieldRatio)) {
    throw 'Для проверки перехода используйте полный Mx+My+T+Qx+Qy на 100 точках с точным коэффициентом ASD.'
}
if ($VerifyShortenedDecline -and ($Mask -ne 56 -or -not $Full -or $DirectSingles -or $ExpectTimeOut -or $ExpectDescendingNumFail -or
    $CompressionLimit -ne 0.001 -or $HoopSpacing -ne 37.5 -or $ForcePointTarget -ne 100 -or -not $UseExactYieldRatio)) {
    throw 'Для проверки смены меры на спаде используйте полный T+Qx+Qy на 100 точках с точным коэффициентом ASD.'
}
if ($VerifyMixedQx -and ($Mask -ne 16 -or $DirectSingles -or $single -or $ExpectTimeOut -or $ExpectDescendingNumFail -or
    $CompressionLimit -ne 0.001 -or $HoopSpacing -ne 37.5 -or $ForcePointTarget -ne 225 -or
    $SearchSeconds -ne $(if ($Full) { 240 } else { 120 }))) {
    throw 'Для проверки смешанного Qx используйте 225 точек и штатный бюджет выбранного режима.'
}
if ($VerifyMixedQy -and ($Mask -ne 32 -or -not $Full -or $DirectSingles -or $single -or $ExpectTimeOut -or $ExpectDescendingNumFail -or
    $CompressionLimit -ne 0.001 -or $HoopSpacing -ne 37.5 -or $ForcePointTarget -ne 100 -or $SearchSeconds -ne 240 -or -not $UseExactYieldRatio)) {
    throw 'Для проверки смешанного Qy используйте полный контрольный путь на 100 точках с точным коэффициентом ASD.'
}
if ($VerifyMixedQxy -and ($Mask -ne 48 -or -not $Full -or $DirectSingles -or $single -or $ExpectTimeOut -or $ExpectDescendingNumFail -or
    $CompressionLimit -ne 0.001 -or $HoopSpacing -ne 37.5 -or $ForcePointTarget -notin 100,225 -or $SearchSeconds -ne 240 -or -not $UseExactYieldRatio)) {
    throw 'Для проверки Qx+Qy используйте полный контрольный путь на 100 или 225 точках с точным коэффициентом ASD.'
}
Import-Module (Join-Path $PSHOME 'Modules/Microsoft.PowerShell.Utility/Microsoft.PowerShell.Utility.psd1') -Global -ErrorAction Stop
$Source = (Resolve-Path -LiteralPath $Source).Path
$sourceHash = (Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash
if (Test-Path -LiteralPath $Folder) { throw "Для сохранения опыта укажите новый каталог: $Folder" }
$Folder = [IO.Directory]::CreateDirectory($Folder).FullName
$testBook=Join-Path $Folder 'Route.xlsm'
Copy-Item -LiteralPath $Source -Destination $testBook
if(-not ('CoupledWorksheetOwner' -as [type])){
 Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public static class CoupledWorksheetOwner{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
}
$prior=@(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object {
    [pscustomobject]@{PID=$_.Id;UtcStartTicks=$_.StartTime.ToUniversalTime().Ticks}
})
$excel=New-Object -ComObject Excel.Application
$verifiedOwner=$false
$book=$null
try {
 [uint32]$ownedExcelID=0
 [void][CoupledWorksheetOwner]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$ownedExcelID)
 $ownedExcelProcess=Get-Process -Id ([int]$ownedExcelID) -ErrorAction Stop
 $ownedTicks=$ownedExcelProcess.StartTime.ToUniversalTime().Ticks
 if($ownedExcelProcess.ProcessName -ine 'EXCEL' -or @($prior | Where-Object {$_.PID -eq $ownedExcelID -and $_.UtcStartTicks -eq $ownedTicks}).Count){
    throw 'Собственный процесс Excel не подтверждён. Существующий экземпляр оставлен без изменений.'
 }
 $verifiedOwner=$true
 [ordered]@{PID=[int]$ownedExcelID;UtcStartTicks=$ownedTicks;Workbook=$testBook;PriorProcesses=$prior;NewOwnerVerified=$true}|ConvertTo-Json -Depth 3|Set-Content -LiteralPath (Join-Path $Folder 'OwnedExcel.json') -Encoding UTF8
 $excel.Visible=$false
 $excel.DisplayAlerts=$false
 $excel.EnableEvents=$false
 $excel.AutomationSecurity=1
 $book=$excel.Workbooks.Open($testBook,0,$false)
 $config=$book.Worksheets.Item('Config')
 $addresses=Get-ConfigValueAddresses $book
 $geometry=$book.Worksheets.Item('Сечения')
 $config.Range($addresses['Results.SnapshotStorage']).Value2=$SnapshotStorage
 $config.Range('B5').Value2='Yes'
 $config.Range('B25').Value2='Generated'
 $recipe = switch ($GeometryFixture) {
    {$_ -in 'Rectangle','CompositeRectangles'} {'Rectangles'}
    'Annulus' {'Circle'}
    default {$_}
 }
 $config.Range('B26').Value2=$recipe
 $config.Range('B31').Value2='User'
 $config.Range('B32').Value2=30.0
 $config.Range('B33').Value2=50.0
 $config.Range('B21').Value2=0.0005
 $config.Range('B22').Value2='No'
 $config.Range($addresses['Solver.MaxIterations']).Value2=30.0
 $config.Range($addresses['Capacity.SolverMaxIterations']).Value2=30.0
 $config.Range($addresses['Capacity.MaxLambda']).Formula=$MaxLambda.ToString($invariantCulture)
 $config.Range($addresses['Capacity.ToleranceLambda']).Value2=0.1
 $config.Range('I27:I28').Value2=30.0
 $config.Range('J27:J28').Value2=3.0
 $config.Range('I29').Value2=15.0
 $config.Range('I30:J30').Value2=30000.0
 $config.Range('J19').Value2=400.0
 $config.Range('I19').Value2=350.0
 if ($LegacySteelLimits) {
    $config.Range('I146').Value2=0.018
    $config.Range('J146').Value2=0.025
 }
 $criteria=$book.Names.Item('rngCapacityCriteria').RefersToRange
 $esc=$criteria.Cells.Item(2,2).Value2
 $est=$criteria.Cells.Item(2,3).Value2
 if ($esc -le 0 -or $est -le 0) {throw 'Проверьте пределы сжатия и растяжения TwoLine на Config.'}
 $config.Range('K6').Value2='kN'
 $config.Range('K7').Value2='kN*m'
 $config.Range($addresses['Plot.Enabled']).Value2='Yes'
 $config.Range('J45').Value2='No'
 $config.Range('J44').Value2='No'
 $config.Range('B13').Value2=15.0
 $config.Range('B14').Value2=-20.0
 $config.Range($addresses['Coupled.IntegrationMode']).Value2=$IntegrationMode
 if ($IntegrationMode -eq 'Auto') { [void]$config.Range($addresses['Coupled.ForcePointTarget']).ClearContents() }
 else { $config.Range($addresses['Coupled.ForcePointTarget']).Value2=[double]$ForcePointTarget }
 $config.Range('I130').Value2='ASD'
 $config.Range('I124').Value2=0.12
 $config.Range('I125').Value2=80.0
 $config.Range('I126').Value2=125.0
 if ($UseExactYieldRatio) { $config.Range('I127').Formula='=16/30' }
 else { $config.Range('I127').Value2=(16.0/30.0) }
 $config.Range('I128').Value2=0.002
 $config.Range('I129').Value2='Rebar'
 $config.Range('I149').Formula='=' + $CompressionLimit.ToString('R',$invariantCulture)
 if ($PSBoundParameters.ContainsKey('SearchSeconds')) {
    $book.Names.Item('rngCapacityCriteria').RefersToRange.Cells.Item(7,2).Value2=[double]$SearchSeconds
 }
 if ($Full) { [void]$config.Range('I150').ClearContents() } else { $config.Range('I150').Value2=5.0 }
 if ($PlanarSingles) { $config.Range('J51').Value2=$PlanarTension }
 else { $config.Range('J51').Value2='UseDiagram' }
 $geometryNames=@{Rectangles='rngRectanglesGeometry';Circle='rngCircleGeometry';PointedSection='rngPointedSectionGeometry';HollowRectangle='rngHollowRectangleGeometry'}
 $shapeInput=$book.Names.Item($geometryNames[$recipe]).RefersToRange
 $oldStart=@{Rectangles=30;Circle=3;PointedSection=77;HollowRectangle=118}[$recipe]
 $rowShift=[int]$shapeInput.Row-$oldStart
 $hoopRow=Get-FixtureGeometryRow $shapeInput 'Transverse' 'Group1'
 if ($hoopRow -le 0) {throw 'В таблице сечения отсутствует первая группа поперечной арматуры.'}
 $geometry.Range("B$hoopRow").Value2='Контур'
 $geometry.Range("C$hoopRow").Value2=8.0
 $geometry.Range("D$hoopRow").Formula='=' + $HoopSpacing.ToString('R',$invariantCulture)
 $geometry.Range("E$hoopRow").Value2=30.0
 $geometry.Range("F$hoopRow").Value2='A240'
 if ($recipe -eq 'Circle') {
    $diameterRow=Get-FixtureGeometryRow $shapeInput 'General' 'D'
    $holeRow=Get-FixtureGeometryRow $shapeInput 'General' 'Do'
    $mainRow=Get-FixtureGeometryRow $shapeInput 'Main' 'Circle'
    $extraRow=Get-FixtureGeometryRow $shapeInput 'Extra' 'Circle'
    if ($holeRow -gt 0) {$geometry.Range("C$holeRow").Value2=0.0}
 }
 if ($GeometryFixture -eq 'Annulus') {
    if ($holeRow -le 0) {throw 'Для серии Annulus нужна таблица круга с диаметром отверстия Do.'}
    $geometry.Range("C$diameterRow").Value2=900.0
    $geometry.Range("C$holeRow").Value2=500.0
    foreach ($key in 'Xo','Yo') {
        $row=Get-FixtureGeometryRow $shapeInput 'General' $key
        $geometry.Range("C$row").Value2=0.0
    }
    $geometry.Range("C$mainRow").Value2=50.0
    $geometry.Range("D$mainRow").Value2=22.0
    $geometry.Range("E$mainRow").Value2=16.0
    $geometry.Range("F${mainRow}:G$mainRow").Value2=0.0
    $geometry.Range("H$mainRow").Value2='IncludeStart'
    $innerMain=Get-FixtureGeometryRow $shapeInput 'Main' 'OpeningCircle'
    $innerExtra=Get-FixtureGeometryRow $shapeInput 'Extra' 'OpeningCircle'
    $geometry.Range("C$innerMain").Value2=50.0
    $geometry.Range("D$innerMain").Value2=16.0
    foreach ($row in $extraRow,$innerExtra) {
        $geometry.Range("C$row").Value2=0.0
        $geometry.Range("G$row").Value2=0.0
    }
    $innerHoop=Get-FixtureGeometryRow $shapeInput 'Transverse' 'Group2'
    $geometry.Range("G$hoopRow").Value2='OUTER'
    $geometry.Range("B$innerHoop").Value2='Контур'
    $geometry.Range("C$innerHoop").Value2=8.0
    $geometry.Range("D$innerHoop").Formula='=' + $HoopSpacing.ToString('R',$invariantCulture)
    $geometry.Range("E$innerHoop").Value2=30.0
    $geometry.Range("F$innerHoop").Value2='A240'
    $geometry.Range("G$innerHoop").Value2='OPENING'
 }
 if ($Orientation -and $GeometryFixture -eq 'Circle') {
    # Восемь равномерно распределённых стержней сохраняют геометрию при повороте на 90 градусов.
    $geometry.Range("C$diameterRow").Value2=500.0
    $geometry.Range("C$mainRow").Value2=50.0
    $geometry.Range("D$mainRow").Value2=22.0
    $geometry.Range("E$mainRow").Value2=8.0
    $geometry.Range("F${mainRow}:G$mainRow").Value2=0.0
    $geometry.Range("H$mainRow").Value2='IncludeStart'
    $geometry.Range("C$extraRow").Value2=0.0
    $geometry.Range("G$extraRow").Value2=0.0
    $config.Range('B33').Value2=30.0
 }
 if ($GeometryFixture -eq 'HollowRectangle') {
    # В оформленной книге размеры могут ссылаться на пустые поля листа «Расчет».
    $dimensions = @(500,800,60,200,500,30,0,0)
    for ($i=0; $i -lt $dimensions.Count; $i++) {
        $geometry.Range('C'+(121+$rowShift+$i)).Formula=$dimensions[$i].ToString($invariantCulture)
    }
    $internal=Get-FixtureGeometryRow $shapeInput 'Transverse' 'Group2'
    $geometry.Range("B$internal").Value2='Контур'
    $geometry.Range("C$internal").Value2=8.0
    $geometry.Range("D$internal").Formula='=' + $HoopSpacing.ToString('R',$invariantCulture)
    $geometry.Range("E$internal").Value2=30.0
    $geometry.Range("F$internal").Value2='A240'
    $geometry.Range("G$internal").Value2='OPENING'
 }
 $config.Range('H154').Value2='A240'
 $config.Range('I154').Value2='ULS(I)'
 $config.Range('J154').Value2=200000.0
 $config.Range('K154:L154').Value2=240.0
 $hoopCompression=if ($LegacySteelLimits) {0.02} else {$esc}
 $hoopTension=if ($LegacySteelLimits) {0.02} else {$est}
 $config.Range('M154').Value2=[double]$hoopCompression
 $config.Range('N154').Value2=[double]$hoopTension
 $config.Range('I6').Value2='kN'
 $config.Range('I7').Value2='kN*m'
 $config.Range('I13').Value2='Tension'
 if ($recipe -eq 'Rectangles') {
    $geometry.Range('C'+(33+$rowShift)).Value2=500.0
    $geometry.Range('C'+(34+$rowShift)).Value2=300.0
    $geometry.Range(('C{0}:C{1}' -f (35+$rowShift),(38+$rowShift))).Value2=0.0
    [void]$geometry.Range(('C{0}:G{1}' -f (45+$rowShift),(52+$rowShift))).ClearContents()
    [void]$geometry.Range(('C{0}:J{1}' -f (58+$rowShift),(65+$rowShift))).ClearContents()
    $longitudinalRows=@{45=2.0;46=2.0}
    if ($GeometryFixture -eq 'CompositeRectangles') {
        $geometry.Range('C'+(33+$rowShift)).Formula='350'
        $geometry.Range('C'+(34+$rowShift)).Formula='220'
        $geometry.Range('C'+(35+$rowShift)).Formula='150'
        $geometry.Range('C'+(36+$rowShift)).Formula='450'
        $geometry.Range('C'+(38+$rowShift)).Formula='-115'
        $longitudinalRows=@{45=2.0;50=3.0}
    }
    foreach ($originalRow in ($longitudinalRows.Keys | Sort-Object)) {
        $row=$originalRow+$rowShift
        $geometry.Range("C$row").Value2=48.0
        $geometry.Range("D$row").Value2=20.0
        $geometry.Range("E$row").Formula=$longitudinalRows[$originalRow].ToString('R',$invariantCulture)
        $geometry.Range("F$row").Value2=48.0
        $geometry.Range("G$row").Value2=48.0
    }
 }
 $data=$config.Range('H71:V100')
 [void]$data.ClearContents()
 $config.Range('H71').Value2='Coupled71'
 $config.Range('L71').Value2='PR1'
 $componentNames = @('N', 'Mx', 'My', 'T', 'Qx', 'Qy')
 $expected = @(-100.0, -8.0, 3.0, 1.0, 12.0, -9.0)
 if ($Orientation -eq 'QuarterTurn') {
    # НДМ хранит моменты как интегралы по y и x. Вектор (My,Mx) вращается так же, как (Qx,Qy).
    $expected=@($expected[0], $expected[2], (-$expected[1]), $expected[3], (-$expected[5]), $expected[4])
    $config.Range('B13').Value2=20.0
    $config.Range('B14').Value2=15.0
 } elseif ($Orientation -eq 'MirrorX') {
    # Отражение x в -x меняет знаки My, T, Qx и смещения вдоль X.
    $expected=@($expected[0], $expected[1], (-$expected[2]), (-$expected[3]), (-$expected[4]), $expected[5])
    $config.Range('B13').Value2=-15.0
 }
 if ($ReverseMy) { $expected[2] = -$expected[2] }
 $columns=@(2,3,4,7,8,9)
 if ($single -or $All6Fixture) {
    $config.Range('B13:B14').Value2=0.0
    for ($i=0; $i -lt 6; $i++) {
        if ($All6Fixture) {
            $scale=if ($i -in 1,2,3) {1.0e6} else {1.0e3}
            $expected[$i]=[double]$fixture.loads[$i]/$scale
        } else {
            $expected[$i]=if ($Mask -eq (1 -shl $i)) { $SoleSpatialLoad } else {0.0}
        }
    }
 }
 for ($i=0; $i -lt 6; $i++) {
    $data.Cells.Item(1,$columns[$i]).Value2=[double]$expected[$i]
 }
 $selected = @()
 for ($i = 0; $i -lt $componentNames.Count; $i++) {
    if ($Mask -band (1 -shl $i)) {
        $data.Cells.Item(1, 10 + $i).Value2 = 1.0
        $selected += $componentNames[$i]
    }
 }
 if ($PlanarSingles) {
    # ДЛЯ ТЕСТОВ. В одной книге проверяем штатный выбор плоского решателя по всем трём направлениям.
    $config.Range('B13:B14').Value2=0.0
    [void]$data.ClearContents()
    $values=@(100.0,-100.0,8.0,-8.0,3.0,-3.0)
    $ids=@('Nplus','Nminus','Mxplus','Mxminus','Myplus','Myminus')
    for ($i=0; $i -lt 6; $i++) {
        $axis=[int][Math]::Floor($i/2)
        $data.Cells.Item($i+1,1).Value2=$ids[$i]
        $data.Cells.Item($i+1,5).Value2='PR1'
        foreach ($column in $columns) { $data.Cells.Item($i+1,$column).Value2=0.0 }
        $data.Cells.Item($i+1,$columns[$axis]).Value2=[double]$values[$i]
        $data.Cells.Item($i+1,$axis+10).Value2=1.0
    }
 }
 if ($DirectSingles) {
    $config.Range('B13:B14').Value2=0.0
    $config.Range('M51').Value2='UseDiagram'
    [void]$data.ClearContents()
    $values=@(-100.0,8.0,3.0,1.0,12.0,9.0)
    for ($i=0; $i -lt 6; $i++) {
        $row = 71 + $i
        $id = 'Single' + $componentNames[$i]
        $config.Range("H$row").Formula = $id
        $config.Range("L$row").Formula = 'PR4'
        foreach ($column in $columns) { $data.Cells.Item($i+1,$column).Value2 = 0.0 }
        $data.Cells.Item($i+1,$columns[$i]).Value2 = [double]$values[$i]
        $data.Cells.Item($i+1,$i+10).Value2 = 1.0
        if ($config.Range("H$row").Value2 -cne $id -or $config.Range("L$row").Value2 -cne 'PR4') {
            throw "Excel не записал сочетание $id с профилем прямого НДС."
        }
    }
 }
 $excel.Calculate()
 $form=$excel.Run("'Route.xlsm'!modWorkbookCalculation.FormSectionForWorkbook",$book)
 [IO.File]::WriteAllText((Join-Path $Folder 'Formation.txt'),[string]$form)
 $geometryMatrix=$book.Names.Item('rngNDMSectionGeometry').RefersToRange
 $sample=$geometryMatrix.Cells.Item(1,1).Resize(130,20).Value2
 $outline=@()
 for($r=1;$r -le 130;$r++) {
  $rowValues=@()
  for($c=1;$c -le 20;$c++) {$rowValues+= $sample.GetValue($r,$c)}
  $outline+= ,$rowValues
 }
 ConvertTo-Json -InputObject $outline -Depth 4 | Set-Content -LiteralPath (Join-Path $Folder 'GeometryReadback.json') -Encoding UTF8
 $timer=[Diagnostics.Stopwatch]::StartNew()
 $calc=$excel.Run("'Route.xlsm'!modWorkbookCalculation.RunSectionCalculationForWorkbook",$book,$false)
 $timer.Stop()
 # Снимок хранит именно выведенные результаты. Повторное открытие проверяет сохранённые ячейки.
 $book.Save()
 $book.Close($false)
 $book=$excel.Workbooks.Open($testBook,0,$true)
 $summaryRange=$book.Names.Item('rngBatchSummary').RefersToRange.Cells.Item(1,1).Resize(18,32)
 $strengthRowCount=if ($PlanarSingles) {8} else {4}
 $strengthRange=$book.Names.Item('rngStrengthSummaryAnchor').RefersToRange.Cells.Item(1,1).Offset(-2,0).Resize($strengthRowCount,55)
 $summary=$summaryRange.Value2
 $strength=$strengthRange.Value2
 if ($summary -isnot [Array] -or $summary.Rank -ne 2 -or $strength -isnot [Array] -or $strength.Rank -ne 2) {
    throw "Не удалось прочитать таблицы сводки и прочности в сохранённой копии $testBook."
 }
 $fields=@()
 for ($i=0; $i -lt $strengthRowCount; $i++) {
  $vals=@()
  for ($j=0; $j -lt 55; $j++) { $vals+= $strength.GetValue($i+1,$j+1) }
  $fields+= ,$vals
 }
 $results=@()
 $outputRows=if ($DirectSingles -or $PlanarSingles) {13..18} else {13}
 foreach ($row in $outputRows) {
  $line=@()
  for ($col=1; $col -le 32; $col++) {$line+= $summary.GetValue($row,$col)}
  $results+= ,$line
 }
 $savedConfig=$book.Worksheets.Item('Config')
 $savedAddresses=Get-ConfigValueAddresses $book
 $savedMode=$savedConfig.Range($savedAddresses['Coupled.IntegrationMode']).Value2
 $savedForcePointTarget=$savedConfig.Range($savedAddresses['Coupled.ForcePointTarget']).Value2
 if ($savedMode -ne $IntegrationMode -or ($IntegrationMode -eq 'User' -and $savedForcePointTarget -ne $ForcePointTarget) -or
     ($IntegrationMode -eq 'Auto' -and $null -ne $savedForcePointTarget)) {
    throw 'После открытия книги изменились настройки силовой квадратуры.'
 }
 $savedCompressionLimit=$savedConfig.Range('I149').Value2
 $savedHoopSpacing=$book.Worksheets.Item('Сечения').Range("D$hoopRow").Value2
 if ($savedCompressionLimit -ne $CompressionLimit -or $savedHoopSpacing -ne $HoopSpacing) {
    throw 'После открытия книги изменился предел сжатия бетона или шаг хомута.'
 }
 $savedMaxLambda=$savedConfig.Range($savedAddresses['Capacity.MaxLambda']).Value2
 if ($savedMaxLambda -ne $MaxLambda) {throw 'После сохранения изменилась заданная граница поиска λ.'}
 $proof=[ordered]@{source=$sourceHash;mask=$Mask;maxLambda=$savedMaxLambda;full=[bool]$Full;directSingles=[bool]$DirectSingles;duration=$timer.Elapsed.TotalSeconds;message=[string]$calc;batch=$results;strength=$fields;integrationMode=$savedMode;forcePointTarget=$savedForcePointTarget;compressionLimit=$savedCompressionLimit;hoopSpacing=$savedHoopSpacing}
 $proof['steelLimits']=@(foreach ($cell in 'I146','J146','M154','N154') { $savedConfig.Range($cell).Value2 })
 $proof['planarCompressionLimit']=$savedConfig.Range('I148').Value2
 $steelExpected=@($esc,$est,$hoopCompression,$hoopTension)
 for ($i=0; $i -lt 4; $i++) {
    if ($proof.steelLimits[$i] -ne $steelExpected[$i]) {throw 'После открытия книги изменился предел деформации арматуры.'}
 }
 if ($PlanarSingles) {
    $inputRows=$book.Names.Item('rngLoadCombinations').RefersToRange.Cells.Item(2,1).Resize(6,15).Value2
    $proof.Remove('mask')
    $proof['planarTension']=$savedConfig.Range('J51').Value2
    if ($proof.planarTension -cne $PlanarTension) {throw 'Изменился режим работы растянутого бетона.'}
    $proof['geometryFixture']=$GeometryFixture
    $proof['recipe']=$savedConfig.Range('B26').Value2
    $proof['offset']=@($savedConfig.Range('B13').Value2,$savedConfig.Range('B14').Value2)
    # При UltimateStrain сохранены интегралы фактического НДС. Нулевая цель имеет абсолютный допуск Config.
    $proof['tolerances']=@(foreach ($key in 'Solver.ToleranceN','Solver.ToleranceMx','Solver.ToleranceMy') {
        $tolerance=$savedConfig.Range($savedAddresses[$key]).Value2
        if ($tolerance -le 0.0) {throw "В сохранённой книге отсутствует допуск $key."}
        [double]$tolerance
    })
    $proof['inputs']=@(for ($i=1; $i -le 6; $i++) { ,@(foreach ($j in 1..15) {$inputRows.GetValue($i,$j)}) })
    $proof | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $Folder 'InputToResults.json') -Encoding UTF8
    if ($proof.recipe -ne $recipe -or $proof.offset[0] -ne 0 -or $proof.offset[1] -ne 0) {throw 'Изменилась геометрия или точка приложения.'}
    for ($i=0; $i -lt 6; $i++) {
        $axis=[int][Math]::Floor($i/2)
        $row=$fields[$i+2]
        if ($proof.inputs[$i][0] -cne $ids[$i] -or $proof.inputs[$i][4] -cne 'PR1' -or $results[$i][0] -cne $ids[$i] -or
            $row[0] -cne $ids[$i] -or $row[36] -notin 'LoadMultiplier','UltimateStrain' -or
            $row[29] -ne 'OK' -or $row[51] -ne 'OK' -or $row[37] -le 0.0) {throw "Проверьте плоское НДС и предел $($ids[$i])."}
        for ($j=0; $j -lt 6; $j++) {
            $flag=[int]($j -eq $axis)
            $v=$inputRows.GetValue($i+1,$columns[$j])
            if ($null -eq $v -or $v -ne $flag*$values[$i] -or [double]$inputRows.GetValue($i+1,10+$j) -ne $flag) {
                throw "Изменилась нагрузка $($ids[$i]) или её маска."
            }
            $allowed=if ($j -lt 3 -and $j -ne $axis) {$proof.tolerances[$j]} else {1.0e-8}
            if ($null -eq $row[38+$j] -or [Math]::Abs([double]$row[38+$j]-$v*$row[37]) -gt $allowed) {
                throw "В плоском результате $($ids[$i]) неверное усилие $($componentNames[$j])."
            }
        }
        Write-Output "$($ids[$i]) $($row[36]) $($row[38+$axis])"
    }
    return
 }
 if ($GeometryFixture -ne 'Rectangle' -or ($MatrixCase -and $IntegrationMode -eq 'User' -and -not $DirectSingles)) {
    if ($savedConfig.Range('B26').Value2 -ne $recipe) {throw 'После сохранения изменился рецепт сечения.'}
    $contourAnchor=$book.Names.Item('rngNDMSectionContours').RefersToRange.Cells.Item(1,1)
    $contours=$contourAnchor.Resize(48,17).Value2
    $savedContours=@(for ($i=1; $i -le $contours.GetLength(0) -and $null -ne $contours.GetValue($i,1); $i++) {
        ,@(for ($j=1; $j -le $contours.GetLength(1); $j++) { $contours.GetValue($i,$j) })
    })
    $proof['geometryFixture']=$GeometryFixture
    $proof['recipe']=$recipe
    $proof['contours']=$savedContours
    if ($GeometryFixture -eq 'Annulus') {
        $outer=@($savedContours | Where-Object {$_[4] -eq 'Outer' -and $_[5] -eq 'CONTOUR_CIRCLE'})
        $opening=@($savedContours | Where-Object {$_[4] -eq 'Opening' -and $_[5] -eq 'CONTOUR_CIRCLE'})
        if ($savedContours.Count -ne 3 -or $outer.Count -ne 1 -or $opening.Count -ne 1 -or
            $outer[0][12] -ne 450 -or $opening[0][12] -ne 250 -or $opening[0][6] -ne 0 -or $opening[0][7] -ne 0) {
            throw 'В сохранённой геометрии кольца нужны два концентрических контура с радиусами 450 и 250 мм.'
        }
    }
    $proof['loadsAtPoint']=$expected.Clone()
    $proof['offset']=@($savedConfig.Range('B13').Value2,$savedConfig.Range('B14').Value2)
    if ($Orientation) {
        $proof['orientation']=$Orientation
        $inputRange=$book.Names.Item('rngLoadCombinations').RefersToRange.Cells.Item(2,1).Resize(1,15).Value2
        for ($i=0; $i -lt 6; $i++) {
            $flag = ($Mask -shr $i) -band 1
            if ($inputRange.GetValue(1,$columns[$i]) -ne $expected[$i] -or [double]$inputRange.GetValue(1,10+$i) -ne $flag) {
                throw 'После открытия книги изменились усилия или путь расчёта при проверке симметрии.'
            }
        }
    }
    $proof['directStatus']=$results[0][5]
    if ($proof.directStatus -ne 'OK') {throw 'Прямое НДС для выбранного рецепта не подтверждено.'}
    $reportPath=Join-Path $Folder 'RC_Section_NDM_execution_report.txt'
    $diagnostics=Get-Content -LiteralPath $reportPath -Raw
    $pattern='Силовая квадратура: User; заданная цель (\d+); фактически силовых точек (\d+)'
    $counts=@([regex]::Matches($diagnostics,$pattern) | ForEach-Object {
        if ([int]$_.Groups[1].Value -ne $ForcePointTarget) {throw 'В отчёте указана другая цель квадратуры.'}
        [int]$_.Groups[2].Value
    } | Select-Object -Unique)
    if ($counts.Count -ne 1 -or $counts[0] -lt 0.8*$ForcePointTarget -or $counts[0] -gt 1.2*$ForcePointTarget) {
        throw 'В отчёте отсутствует единый фактический размер рабочего плана вблизи заданного числа точек.'
    }
    $proof['actualForcePointCount']=$counts[0]
 }
 if ($MatrixCase) {
    $proof['dropPercent']=$savedConfig.Range('I150').Value2
    $proof['searchSeconds']=$book.Names.Item('rngCapacityCriteria').RefersToRange.Cells.Item(7,2).Value2
    if (($Full -and $null -ne $proof.dropPercent) -or (-not $Full -and $proof.dropPercent -ne 5.0) -or $proof.searchSeconds -ne $SearchSeconds) {
        throw 'После открытия книги изменился критерий или бюджет поиска предела.'
    }
 }
 if ($single -or $All6Fixture) {
    $inputRow=$book.Names.Item('rngLoadCombinations').RefersToRange.Cells.Item(2,1).Resize(1,15).Value2
    $proof['loads']=@(foreach ($col in $columns) {$inputRow.GetValue(1,$col)})
    $proof['offset']=@($savedConfig.Range('B13').Value2,$savedConfig.Range('B14').Value2)
    if ($proof.offset[0] -ne 0 -or $proof.offset[1] -ne 0) { throw 'Изменилась точка приложения нагрузки.' }
    for ($i=0; $i -lt 6; $i++) {
        if ($null -eq $proof.loads[$i] -or $proof.loads[$i] -ne $expected[$i]) { throw 'После открытия книги изменились исходные усилия.' }
        if ($single -and [double]$inputRow.GetValue(1,10+$i) -ne (($Mask -shr $i) -band 1)) {throw 'При одиночной нагрузке изменился путь поиска.'}
        if ($All6Fixture -and $inputRow.GetValue(1,10+$i) -ne 1.0) { throw 'В тяжёлом All6 изменился признак масштабирования.' }
    }
 }
 if ($DirectSingles) {
    $input=$book.Names.Item('rngLoadCombinations').RefersToRange.Cells.Item(2,1).Resize(6,15).Value2
    $proof['loads']=@(for ($i=1; $i -le 6; $i++) { ,@(foreach($col in $columns){$input.GetValue($i,$col)}) })
 }
 $proof | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $Folder 'InputToResults.json') -Encoding UTF8
 $results | ForEach-Object { Write-Output ($_ -join ' | ') }
 if ($DirectSingles) {
    for ($i=0; $i -lt 6; $i++) {
        if ($results[$i][0] -cne ('Single'+$componentNames[$i]) -or $results[$i][5] -cne 'OK') {
            throw "В сохранённой таблице нет подтверждённого НДС для $($componentNames[$i])."
        }
        for ($j=0; $j -lt 6; $j++) {
            $expected=if ($j -eq $i) {$values[$i]} else {0.0}
            if ($null -eq $proof.loads[$i][$j] -or $proof.loads[$i][$j] -ne $expected) {
                throw "Сочетание $($componentNames[$i]) содержит неправильную компоненту $($componentNames[$j])."
            }
        }
    }
    return
 }
 # На листе предельные усилия относятся к точке приложения и сохраняют заданные единицы.
 $row = $fields[2]
 if ($All6Fixture -and $results[0][5] -cne 'OK') {throw 'НДС исходного сочетания All6 не подтверждено.'}
 if ($ExpectTimeOut -or $ExpectDescendingNumFail -or $ExpectPathOrigin -or $ExpectSearchBound) {
    $failureStatus=if ($ExpectTimeOut) {'TimeOut'} else {'NumFail'}
    $resultComment=if ($ExpectTimeOut -or $ExpectSearchBound -or $ExpectPathOrigin) {$row[34]} else {$row[1]}
    $matchesReason=if ($ExpectTimeOut) {
        $resultComment -like 'Лимит*с*' -and $row[1].Contains($resultComment)
    } elseif ($ExpectSearchBound) {
        $reachedBound = "Достигнута техническая граница поиска λ = $MaxLambda. Предел не подтверждён."
        ($resultComment -eq $reachedBound -and $row[1].Contains($reachedBound)) -or
            ($resultComment -like "NumFail*Последняя проба выше границы поиска λ = $MaxLambda." -and
             $row[1] -like "*Последняя проба выше границы поиска λ = $MaxLambda.*")
    } elseif ($ExpectPathOrigin) {
        $resultComment -like 'Достигнуто λ = 0 при постоянной нагрузке*: предел деформаций не достигнут.' -and
            $row[1].Contains($resultComment) -and $row[29] -ceq 'OK'
    } else {
        $resultComment -match '^NumFail.*(нисходящ|пика|спада)'
    }
    if ($results[0][6] -cne $failureStatus -or $row[51] -cne $failureStatus -or -not $matchesReason -or $resultComment -like '*Исходная строка*') {
        throw "В сводке отсутствует короткая причина $failureStatus. $resultComment"
    }
    foreach ($column in 37,38,39,40,41,42,43,50) {
        if ($null -ne $row[$column] -and [string]$row[$column] -ne '') { throw "После $failureStatus в предельных усилиях или запасе выведено число." }
    }
    return
 }
 if ($results[0][6] -ne 'OK' -or $row[51] -ne 'OK') {throw "Предел не подтверждён. $($row[1])"}
 $pathName = if ($selected.Count -eq 1) { $selected[0] } else { '(' + ($selected -join '+') + ')' }
 if ($Mask -eq 6) { $pathName = 'Mxy' }
 if ($Mask -eq 7) { $pathName = 'NMxy' }
 if ($Mask -eq 63) { $pathName = 'All6' }
 if ($row[35] -cne ('λ*' + $pathName)) {throw "В Results выведен другой путь масштабирования: $($row[35])"}
 if ($row[36] -cnotin @('CoupledContinuation', 'CoupledDeformationControl')) {throw "Ожидался связанный метод расчёта: $($row[36])"}
 $factor = [double]$row[37]
 if ($factor -le 0 -or [double]::IsNaN($factor) -or [double]::IsInfinity($factor)) {throw 'Некорректный предельный множитель.'}
 if ($All6Fixture) {
    $referenceFactor=[double]$fixture.baseline
    if ([Math]::Abs($factor/$referenceFactor - 1.0) -gt [double]$catalog.relative_capacity_tolerance) {
        throw "Расхождение предела тяжёлого All6 превышает допуск каталога. Получено $factor, эталон $referenceFactor."
    }
    $diagnostics=Get-Content -LiteralPath (Join-Path $Folder 'RC_Section_NDM_execution_report.txt') -Raw
    if ($HoopSpacing -eq 150) {
        if ($diagnostics -notmatch 'предел деформации хомута|предельная деформация поперечной арматуры') {
            throw 'В полном поиске All6 с шагом хомута 150 мм журнал не подтверждает окончание по хомуту.'
        }
    } else {
        $pattern=if ($All6HalfShear) {
            'фактическое отношение деформации к пределу=(?<use>[0-9.,]+); оценка нагрузки=\[(?<low>[0-9.,Ee+-]+), (?<high>[0-9.,Ee+-]+)\]'
        } else {
            'использование сжатия (?<use>[0-9.,]+), оценка погрешности множителя (?<error>[0-9.,Ee+-]+), состояний'
        }
        $certificate=[regex]::Match($diagnostics, $pattern)
        if (-not $certificate.Success -or $diagnostics -notmatch 'предел деформации бетона при сжатии\.') {
            throw 'Журнал тяжёлого All6 не подтверждает остановку по предельному сжатию бетона.'
        }
        $use=[double]::Parse($certificate.Groups['use'].Value.Replace(',','.'),$invariantCulture)
        if ($All6HalfShear) {
            $low=[double]::Parse($certificate.Groups['low'].Value.Replace(',','.'),$invariantCulture)
            $high=[double]::Parse($certificate.Groups['high'].Value.Replace(',','.'),$invariantCulture)
            if ($low -gt $factor -or $high -lt $factor) { throw 'Результат находится вне материального интервала.' }
            $estimate=[Math]::Max($factor-$low,$high-$factor)
        } else {
            $estimate=[double]::Parse($certificate.Groups['error'].Value.Replace(',','.'),$invariantCulture)
        }
        if ($use -lt 0.99 -or $use -gt 1.0 -or $estimate -lt 0.0 -or $estimate -gt $catalog.relative_capacity_tolerance * $factor) {
            throw 'Материальное окончание тяжёлого All6 находится вне допуска по деформации или множителю.'
        }
    }
 }
 if ($VerifyMixedQx -or $VerifyMixedQy -or $VerifyMixedQxy) {
    $axis = if ($VerifyMixedQxy) { 'Qx+Qy' } elseif ($VerifyMixedQy) { 'Qy' } else { 'Qx' }
    $referenceFactor = if ($VerifyMixedQxy -and $ForcePointTarget -eq 100) { 51.5919059614 }
        elseif ($VerifyMixedQxy) { 50.11559619217018 }
        elseif ($VerifyMixedQy) { 84.951059428677 }
        elseif ($Full) { 36.460012269036156 }
        else { 26.89332366219736 }
    if ([Math]::Abs($factor / $referenceFactor - 1.0) -gt 0.02) {
        throw "Предел смешанного $axis отличается от проверенного значения более чем на 2%: $factor"
    }
    $diagnostics = Get-Content -LiteralPath (Join-Path $Folder 'RC_Section_NDM_execution_report.txt') -Raw
    if ($VerifyMixedQxy) {
        $pattern = '(?m)^[^\r\n]*Поиск подтверждён за [^\r\n]*Силовая квадратура: User; заданная цель {0}; фактически силовых точек {0}\b[^\r\n]*' -f $ForcePointTarget
        $finalReport = [regex]::Match($diagnostics, $pattern)
        if (-not $finalReport.Success) {
            throw "Журнал не подтверждает фактическую силовую квадратуру на $ForcePointTarget точках."
        }
        $diagnostics = $finalReport.Value
    }
    $culture = [Globalization.CultureInfo]::InvariantCulture
    $elapsed = [regex]::Match($diagnostics, 'Поиск подтверждён за ([0-9.,]+) с')
    if (-not $elapsed.Success -or [double]::Parse($elapsed.Groups[1].Value.Replace(',','.'),$culture) -gt $SearchSeconds) {
        throw "Поиск смешанного $axis не подтверждён в штатном бюджете."
    }
    if ($Full) {
        $certificate = [regex]::Match($diagnostics, 'использование сжатия (?<use>[0-9.,]+), оценка погрешности множителя (?<error>[0-9.,Ee+-]+), состояний')
        if ($row[34] -notmatch 'предельная деформация (сжатия бетона|бетона при сжатии)' -or -not $certificate.Success) {
            throw "В полном смешанном $axis ожидается подтверждённое предельное сжатие бетона."
        }
        $use = [double]::Parse($certificate.Groups['use'].Value.Replace(',','.'),$culture)
        $estimate = [double]::Parse($certificate.Groups['error'].Value.Replace(',','.'),$culture)
        if ($use -lt 0.99 -or $use -gt 1.0 -or $estimate -le 0 -or $estimate -gt 0.02 * $factor) {
            throw "Материальное окончание смешанного $axis не удовлетворяет контролю деформации и точности 2%."
        }
    } elseif ($row[34] -notlike '*первый максимум*спадом*5%*') {
        throw 'Быстрый смешанный Qx должен завершиться после подтверждённого спада на 5%.'
    }
 }
 $reference = @{28 = 12.83224423; 52 = 13.57608; 54 = 8.29074757}
 if (-not $MatrixCase -and -not $Full -and $reference.ContainsKey($Mask)) {
    if ($row[36] -cne 'CoupledDeformationControl') {throw 'Ожидалось подтверждение вершины по ветви деформационного управления.'}
    if ([Math]::Abs($factor / $reference[$Mask] - 1.0) -gt 0.02) {throw "Множитель отличается от контрольной вершины более чем на 2%: $factor"}
    if ($row[34] -notlike '*5%*') {throw 'Таблица не указывает подтверждённый спад на 5%.'}
 }
 if (-not $MatrixCase -and $Full -and $Mask -eq 10) {
    if ($row[36] -cne 'CoupledDeformationControl' -or $row[1] -notlike '*пик ветви*бетона при сжатии*') { throw 'Для Mx+T ожидался пик, подтверждённый продолжением до предельного сжатия бетона.' }
    if ([Math]::Abs($factor / 15.926710179304049 - 1.0) -gt 0.02) { throw "Результат Mx+T расходится с независимо проверенной вершиной более чем на 2%: $factor" }
 }
 if ($VerifyDepartureRetry) {
    $referenceFactor = 12.027146711656586
    if ([Math]::Abs($factor / $referenceFactor - 1.0) -gt 0.02) { throw "Предел Mx+My+Qy отличается от расчёта с уточнённым начальным шагом более чем на 2%: $factor" }
    $diagnostics = Get-Content -LiteralPath (Join-Path $Folder 'RC_Section_NDM_execution_report.txt') -Raw
    if (-not $diagnostics.Contains('После принятия знакового перехода не подтверждено направление выхода.') -or
        -not $diagnostics.Contains('Предел деформации бетона при сжатии.')) {
        throw 'Журнал не подтверждает причину независимого повтора и материальное окончание.'
    }
    $certificate = [regex]::Match($diagnostics, 'фактическое отношение деформации к пределу=(?<use>[^;]+);[^;]+; секущая оценка неопределённости lambda=(?<error>[^;]+); допуск lambda=(?<tolerance>[^;]+)')
    if (-not $certificate.Success) { throw 'Журнал не содержит оценки точности материального предела.' }
    $culture = [Globalization.CultureInfo]::InvariantCulture
    $use = [double]::Parse($certificate.Groups['use'].Value.Replace(',','.'),$culture)
    $estimate = [double]::Parse($certificate.Groups['error'].Value.Replace(',','.'),$culture)
    $tolerance = [double]::Parse($certificate.Groups['tolerance'].Value.Replace(',','.'),$culture)
    if ($use -lt 0.99 -or $use -gt 1.0 -or $estimate -le 0 -or $estimate -gt $tolerance -or $estimate -gt 0.02 * $factor) {
        throw 'Оценка из журнала не подтверждает сжатие бетона с точностью нагрузки 2%.'
    }
 }
 if ($VerifySpatialHandoff -or $VerifyShortenedDecline) {
    $referenceFactor = if ($VerifyShortenedDecline) { 23.903142914898268 } else { 10.785295091590076 }
    if ([Math]::Abs($factor / $referenceFactor - 1.0) -gt 0.02) {
        throw "Предел отличается от контрольной траектории более чем на 2%: $factor"
    }
    $diagnostics = Get-Content -LiteralPath (Join-Path $Folder 'RC_Section_NDM_execution_report.txt') -Raw
    $certificate = [regex]::Match($diagnostics, 'использование сжатия (?<use>[0-9.,]+), оценка погрешности множителя (?<error>[0-9.,Ee+-]+), состояний')
    if (-not $certificate.Success -or -not $diagnostics.Contains('Предел деформации бетона при сжатии.')) {
        throw 'Журнал не подтверждает материальное окончание и его точность.'
    }
    if ($VerifyShortenedDecline -and $diagnostics -notmatch 'проб по мере сжатия после отказа дуги: [1-9]\d*; принято полей: [1-9]\d*') {
        throw 'Журнал не подтверждает принятие промежуточного состояния по сжатию.'
    }
    $culture = [Globalization.CultureInfo]::InvariantCulture
    $use = [double]::Parse($certificate.Groups['use'].Value.Replace(',','.'),$culture)
    $estimate = [double]::Parse($certificate.Groups['error'].Value.Replace(',','.'),$culture)
    if ($use -lt 0.99 -or $use -gt 1.0 -or $estimate -le 0 -or $estimate -gt 0.02 * $factor) {
        throw 'Материальное окончание не удовлетворяет контролю деформации и точности нагрузки 2%.'
    }
 }
 if (($Full -and $Mask -eq 50) -and (-not $MatrixCase -or $VerifyPriorPeak -or $VerifyRecoveredCompression)) {
    if ($VerifyPriorPeak -or (-not $VerifyRecoveredCompression -and $row[36] -ceq 'CoupledDeformationControl')) {
       if ($row[36] -cne 'CoupledDeformationControl' -or $row[1] -notlike '*пик ветви*бетона при сжатии*' -or $row[34] -notlike '*максимум нагрузки*') {
           throw "Для Mx+Qx+Qy ожидался максимум с последующим достижением предельного сжатия бетона. $($row[1])"
       }
       $referenceFactor = 12.162592097118827
    } else {
       if ($row[36] -cne 'CoupledContinuation' -or $row[34] -notlike '*бетона*сжати*') { throw "Для Mx+Qx+Qy ожидался предел сжатия бетона. $($row[34])" }
       $referenceFactor = 12.19817715764196
       if ($VerifyRecoveredCompression) {
           $diagnostics = Get-Content -LiteralPath (Join-Path $Folder 'RC_Section_NDM_execution_report.txt') -Raw
           if (-not $diagnostics.Contains('Повтор ASD с нулевой историей от исходной нагрузки.')) {
               throw 'Журнал не подтверждает повтор полного поиска от исходной нагрузки.'
           }
           $certificate = [regex]::Match($diagnostics, 'использование сжатия (?<use>[0-9.,]+), оценка погрешности множителя (?<error>[0-9.,Ee+-]+), состояний')
           if (-not $certificate.Success) { throw 'Журнал не содержит использования сжатия и оценки нагрузки.' }
           $culture = [Globalization.CultureInfo]::InvariantCulture
           $use = [double]::Parse($certificate.Groups['use'].Value.Replace(',','.'),$culture)
           $peakError = [double]::Parse($certificate.Groups['error'].Value.Replace(',','.'),$culture)
           if ($use -lt 0.99 -or $use -gt 1.0 -or $peakError -le 0 -or $peakError -gt 0.02 * $factor) {
               throw 'Оценка из журнала не подтверждает допустимое материальное окончание при точности нагрузки 2%.'
           }
           $referenceFactor = 12.163418026513623
       }
    }
    if ([Math]::Abs($factor / $referenceFactor - 1.0) -gt 0.02) { throw "Расхождение с независимо проверенной предельной нагрузкой превышает 2%: $factor" }
 }
 for ($i = 0; $i -lt $expected.Count; $i++) {
    if ($Mask -band (1 -shl $i)) { $expected[$i] *= $factor }
    if ($null -eq $row[38 + $i] -or [Math]::Abs([double]$row[38 + $i] - $expected[$i]) -gt 1.0e-9) {
        throw "Предельная компонента $($i + 1) расходится с выбранной траекторией."
    }
 }
} finally {
 try {
    if ($book) {$book.Close($false)}
 } finally {
    try {if ($verifiedOwner) {$excel.Quit()}}
    finally {[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
 }
}
