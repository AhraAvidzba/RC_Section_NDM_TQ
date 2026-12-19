# Добавляет строки отверстия в отдельную копию книги, сохраняя исходные вводы и формулы.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Destination
)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'SettingsCatalog.ps1')
. (Join-Path $PSScriptRoot 'GeometryTables.ps1')
. (Join-Path $PSScriptRoot 'SectionIllustrations.ps1')
$sourcePath=(Resolve-Path -LiteralPath $Source).Path
$copyPath=[IO.Path]::GetFullPath($Destination)
if (Test-Path -LiteralPath $copyPath) {throw 'Для обновления выберите новое имя копии книги.'}
$before=(Get-FileHash -LiteralPath $sourcePath).Hash
$definition=Get-GeometrySettingsCatalog | Where-Object Type -eq 'Circle'
$helpEntry=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'HelpSettingsDescriptions.json') -Raw -Encoding UTF8 |
    ConvertFrom-Json | Where-Object Key -eq 'CircleGeometry'

function Add-CircleOpeningRows([object]$Workbook,[object]$Sheet,[string]$Block,[string]$After,[string[]]$Keys) {
    $range=$Workbook.Names.Item('rngCircleGeometry').RefersToRange
    $catalog=@($definition.Blocks | Where-Object Key -eq $Block)[0]
    $existing=Get-GeometryTableCell $range $Block $After 'key'
    $start=[int]$existing.Row+1
    $last=$start+$Keys.Count-1
    $rows=$Sheet.Range("A${start}:A$last").EntireRow
    [void]$rows.Insert(-4121,0)
    $Sheet.Range("A${start}:A$last").EntireRow.RowHeight=$existing.RowHeight
    $rowAt=$start
    foreach ($key in $Keys) {
        $values=$null
        foreach ($candidate in $catalog.Rows) {if ($candidate[0] -eq $key) {$values=$candidate;break}}
        if ($null -eq $values) {throw "Отсутствует строка $key в каталоге $Block."}
        $matrix=New-Object 'object[,]' 1,($values.Count)
        for ($col=0;$col -lt $values.Count;$col++) {$matrix[0,$col]=$values[$col]}
        Set-GeometryTableMatrix ($Sheet.Cells.Item($rowAt,1).Resize(1,$values.Count)) $matrix
        if ($Block -eq 'General') {Set-InputUnitCell ($Sheet.Cells.Item($rowAt,4)) 'мм'}
        $rowAt++
    }
}

Copy-Item -LiteralPath $sourcePath -Destination $copyPath
$excel=$null;$book=$null
try {
    $excel=New-Object -ComObject Excel.Application
    $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=3
    $book=$excel.Workbooks.Open($copyPath,0,$false)
    if ($book.ReadOnly) {throw 'Копия книги открыта только для чтения.'}
    $sheet=$book.Worksheets.Item('Сечения')
    $range=$book.Names.Item('rngCircleGeometry').RefersToRange
    $alreadyUpdated=$false
    $general=@(Get-GeometryTableBlocks $range | Where-Object Key -eq 'General')[0]
    for ($i=$general.FirstRow;$i -le $general.LastRow;$i++) {
        if ($range.Cells.Item($i,1).Value2 -eq 'Do') {$alreadyUpdated=$true;break}
    }
    if (!$alreadyUpdated) {
        $rectangles=$book.Names.Item('rngRectanglesGeometry')
        $previousTop=[double]$rectangles.RefersToRange.Top
        $illustrations=@{}
        foreach ($name in 'Rectangles','PointedSection','HollowRectangle') {
            $illustrations[$name]=[double]$sheet.Shapes.Item($name).Top
        }
        Add-CircleOpeningRows $book $sheet 'Extra' 'Circle' @('OpeningCircle')
        Add-CircleOpeningRows $book $sheet 'Main' 'Circle' @('OpeningCircle')
        Add-CircleOpeningRows $book $sheet 'General' 'D' @('Do','Xo','Yo')
        $sectionShift=[double]$rectangles.RefersToRange.Top-$previousTop
        foreach ($name in $illustrations.Keys) {$sheet.Shapes.Item($name).Top=$illustrations[$name]+$sectionShift}
    }
    $range=$book.Names.Item('rngCircleGeometry').RefersToRange
    foreach ($key in 'Do','Xo','Yo') {[void](Get-GeometryTableCell $range 'General' $key)}
    foreach ($block in 'Main','Extra') {[void](Get-GeometryTableCell $range $block 'OpeningCircle' 'key')}
    $note=Get-GeometryTableCell $range 'Transverse' 'Group1' 'note'
    $transverse=@($definition.Blocks | Where-Object Key -eq 'Transverse')[0]
    $note.Value2=[string]$transverse.Rows[0][-1]
    Set-GeometryEditableCellFormat $range
    Add-GeometryTableValidation $range
    $help=$book.Worksheets.Item('Справка').UsedRange.Find('Для круглого сечения выберите Geometry.Type = Circle.',[Type]::Missing,-4163,2,1,1,$false)
    if ($help) {$help.Value2=[string]$helpEntry.Lines[0]}
    $excel.Calculate()
    $book.Save()
} finally {
    if ($book) {$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}
    if ($excel) {$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
}
Save-SectionIllustrationImageBytes $copyPath
if ((Get-FileHash -LiteralPath $sourcePath).Hash -cne $before) {throw 'Исходная книга изменилась во время сборки копии.'}
Write-Output $copyPath
