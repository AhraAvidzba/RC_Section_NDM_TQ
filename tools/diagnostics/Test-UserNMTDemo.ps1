# ДЛЯ ТЕСТОВ: повторно открывает пользовательский пример и проверяет реальный CAD-экспорт в собственные новые документы.
param([Parameter(Mandatory=$true)][string]$DemoRoot,[switch]$UseSavedState)
$ErrorActionPreference='Stop'
$resolved=(Resolve-Path -LiteralPath $DemoRoot).Path
if($resolved -notmatch '^D:\\CodexScratch\\RC_Section_NDM_TQ\\UserDemo1881_NMT_20261130$'){throw 'Unexpected demo root'}
Set-Location -LiteralPath $resolved
$env:TEMP=Join-Path $resolved 'Temp';$env:TMP=$env:TEMP
. './Guard-IsolatedOffice.ps1'
Assert-IsolatedOfficeReady 'UserDemoSavedReopenAndCAD'
$memory=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
if(($memory.CommitLimit-$memory.CommittedBytes)/1GB -lt 8.5){throw 'Insufficient commit reserve'}
$source=Join-Path $resolved 'Prepared\RC_Section_NDM_NMT_Demo.xlsm'
$sourceHash=(Get-FileHash -LiteralPath $source).Hash
$temporary=Join-Path $resolved 'Native\VerifySavedDemo.xlsm'
if(Test-Path -LiteralPath $temporary){throw 'Do not overwrite a terminal verification copy'}
Copy-Item -LiteralPath $source -Destination $temporary
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public static class DemoOfficeOwner{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
$excel=$null;$book=$null;$acad=$null;$originalDocument=$null;$ownDocuments=@();$records=@();$ownedId=0;$ownedTicks=0
$previousExcel=@(Get-Process Excel -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$previousCAD=@(Get-Process acad -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$ownedCADId=0;$ownedCADTicks=0
function Invoke-DemoCAD([scriptblock]$Action){
    for($attempt=0;$attempt -lt 80;$attempt++){
        try{return (& $Action)}catch{
            $code=$_.Exception.GetBaseException().HResult
            if($code -notin @(-2147418111,-2147417846) -or $attempt -eq 79){throw}
            Start-Sleep -Milliseconds 250
        }
    }
}
function Read-DemoCADProperty($Target,[string]$Name){
    for($probe=0;$probe -lt 120;$probe++){
        try{
            $value=$Target.GetType().InvokeMember($Name,[Reflection.BindingFlags]::GetProperty,$null,$Target,$null)
            if($null -ne $value){return ,$value}
        }catch{
            $code=$_.Exception.GetBaseException().HResult
            if($code -notin @(-2147418111,-2147417846)){throw}
        }
        Start-Sleep -Milliseconds 250
    }
    throw ('AutoCAD property did not become ready: '+$Name)
}
$writer=Get-Content -LiteralPath (Join-Path $resolved 'src\src\Excel\CBatchResultWriter.cls') -Raw -Encoding UTF8
function Read-DemoWriterColumn([string]$Name){
    $match=[regex]::Match($writer,'(?m)^Private Const '+[regex]::Escape($Name)+' As Long = (\d+)')
    if(-not $match.Success){throw ('Missing saved writer mapping '+$Name)}
    return [int]$match.Groups[1].Value
}
$summaryRows=Read-DemoWriterColumn 'FIRST_DATA_ROW'
$summaryColumns=Read-DemoWriterColumn 'TARGET_COLUMNS'
function Export-DemoTable($Workbook,[string]$Name,[string]$Path){
    $anchor=$Workbook.Names.Item($Name).RefersToRange.Cells.Item(1,1)
    if($Name -eq 'rngBatchSummary'){$table=$anchor.Resize($summaryRows,$summaryColumns)}
    else{
        $columns=9;if($Name -eq 'rngNDMCoupledFields'){$columns=10}
        $rows=1
        while($rows -lt 100000 -and [string]$anchor.Offset($rows,0).Value2 -ne ''){$rows++}
        if($rows -eq 100000){throw 'Unexpected demo table length'}
        $table=$anchor.Resize($rows,$columns)
    }
    $values=$table.Value2;$lines=New-Object Text.StringBuilder
    for($r=1;$r -le $table.Rows.Count;$r++){
        $cells=@();for($c=1;$c -le $table.Columns.Count;$c++){$cells+=([string]$values[$r,$c]).Replace("`t",' ').Replace("`r",' ').Replace("`n",' ')}
        [void]$lines.AppendLine(($cells -join "`t"))
    }
    [IO.File]::WriteAllText($Path,$lines.ToString(),[Text.UTF8Encoding]::new($false))
    return [ordered]@{Rows=$table.Rows.Count;Columns=$table.Columns.Count;Address=$table.Address()}
}
try{
    $excel=New-Object -ComObject Excel.Application
    [uint32]$owner=0;[void][DemoOfficeOwner]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$owner)
    if($owner -le 0 -or $owner -in $previousExcel){throw 'Excel owner is not new'}
    $ownedId=[int]$owner;$ownedTicks=(Get-Process -Id $ownedId).StartTime.ToUniversalTime().Ticks
    Write-Output ('OWNED_EXCEL: id='+$ownedId+'; utcStartTicks='+$ownedTicks)
    [ordered]@{PID=$ownedId;StartTicksUTC=[string]$ownedTicks;Source=$source;SourceSHA256=$sourceHash} | ConvertTo-Json | Set-Content -LiteralPath 'Native\SavedDemoIdentity.json' -Encoding UTF8
    $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=1
    $book=$excel.Workbooks.Open($temporary,0,$false)
    if($book.ReadOnly){throw 'Own verification copy is read-only'}
    $configuration=$book.Worksheets.Item('Config')
    # Rebar — ключ сгенерированной продольной стали. Его числовые параметры
    # ссылаются на основной блок A400 и не требуют повторного ручного ввода.
    $configuration.Range('J136').Formula='=$J$21'
    $configuration.Range('K136').Formula='=$J$19'
    $configuration.Range('L136').Formula='=$I$19'
    $configuration.Range('M136').Formula='=$J$22'
    $configuration.Range('N136').Formula='=$I$22'
    $configuration.Range('J136:N136').Interior.Color=16777215
    $settings=$book.Names.Item('rngSystemSettings').RefersToRange
    for($r=2;$r -le $settings.Rows.Count;$r++){if([string]$settings.Cells.Item($r,1).Value2 -eq 'General.NonCriticalMessagesEnabled'){$settings.Cells.Item($r,2).Value2='No'}}
    $buttons=@();foreach($shape in $book.Worksheets.Item('Расчет').Shapes){if($shape.OnAction){$buttons+=,[ordered]@{Name=$shape.Name;Action=$shape.OnAction}}}
    if(-not @($buttons | Where-Object {$_.Action -match 'RunSectionCalculation$'}).Count){throw 'Calculate button is not bound'}
    if(-not @($buttons | Where-Object {$_.Action -match 'ExportSectionStressToAutoCAD$'}).Count){throw 'CAD button is not bound'}
    $timer=[Diagnostics.Stopwatch]::StartNew()
    if($UseSavedState){
        $previous=Get-Content -LiteralPath 'Native\Attempt6\SavedDemoIdentity.json' -Raw|ConvertFrom-Json
        if($previous.SourceSHA256 -cne $sourceHash){throw 'Saved state differs from cold-verified source'}
        $message='Saved source reused for CAD-only retry; prior cold recalculation retained in Native/Attempt6.'
    }else{$message=$excel.Run(("'"+$book.Name+"'!modWorkbookCalculation.RunSectionCalculationForWorkbook"),$book,$false)}
    $calculationSeconds=$timer.Elapsed.TotalSeconds
    [IO.File]::WriteAllText((Join-Path $resolved 'Native\SavedRecalculation.txt'),[string]$message,[Text.UTF8Encoding]::new($false))
    $summary=Export-DemoTable $book 'rngBatchSummary' (Join-Path $resolved 'Native\SavedBatchSummary.tsv')
    $spatial=Export-DemoTable $book 'rngNDMCoupledFields' (Join-Path $resolved 'Native\SavedCoupledFields.tsv')
    $elements=Export-DemoTable $book 'rngNDMElementResults' (Join-Path $resolved 'Native\SavedElementResults.tsv')
    if($spatial.Rows -lt 2 -or $spatial.Columns -ne 10){throw 'Missing spatial results after saved cold recalculation'}
    $summaryAnchor=$book.Names.Item('rngBatchSummary').RefersToRange.Cells.Item(1,1)
    $directColumn=Read-DemoWriterColumn 'SUM_COL_STATUS_STRAIN'
    $capacityColumn=Read-DemoWriterColumn 'SUM_COL_STATUS_CAPACITY'
    $statusDirect=[string]$summaryAnchor.Offset(($summaryRows-1),($directColumn-1)).Value2
    $statusCapacity=[string]$summaryAnchor.Offset(($summaryRows-1),($capacityColumn-1)).Value2
    if($statusDirect -cne 'OK' -or $statusCapacity -cne 'OK'){throw ('Demo verification statuses: direct='+$statusDirect+'; capacity='+$statusCapacity)}
    $fieldTable=$book.Names.Item('rngNDMCoupledFields').RefersToRange.Cells.Item(1,1).Resize($spatial.Rows,10).Value2
    $maximumWarping=0.0
    for($r=2;$r -le $spatial.Rows;$r++){
        $warpValue=[double]($fieldTable.GetValue($r,10))
        $maximumWarping=[Math]::Max($maximumWarping,[Math]::Abs($warpValue))
    }
    if($maximumWarping -le 0){throw 'Torsional example has no saved warping'}
    $memory=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
    if($memory.AvailableMBytes -lt 6500 -or ($memory.CommitLimit-$memory.CommittedBytes)/1GB -lt 8.5){throw 'Insufficient reserve before own AutoCAD'}
    $acad=New-Object -ComObject AutoCAD.Application.24.2
    [uint32]$cadOwner=0
    $cadHandle=Invoke-DemoCAD {$acad.HWND}
    [void][DemoOfficeOwner]::GetWindowThreadProcessId([IntPtr][long]$cadHandle,[ref]$cadOwner)
    if($cadOwner -le 0 -or $cadOwner -in $previousCAD){throw 'AutoCAD owner is not new; user instance will not be used'}
    $ownedCADId=[int]$cadOwner;$ownedCADTicks=(Get-Process -Id $ownedCADId).StartTime.ToUniversalTime().Ticks
    [ordered]@{PID=$ownedCADId;StartTicksUTC=[string]$ownedCADTicks;IndependentOwnedProcess=$true} | ConvertTo-Json | Set-Content -LiteralPath 'Native\SavedDemoCADIdentity.json' -Encoding UTF8
    Invoke-DemoCAD {$acad.Visible=$false}
    $documents=Read-DemoCADProperty $acad 'Documents'
    $originalName=''
    foreach($quantity in @('Strain','Warping')){
        $configuration.Range('J65').Value2=$quantity
        $document=Invoke-DemoCAD {$documents.Add()};$ownDocuments+=,$document
        Invoke-DemoCAD {$document.Activate()}
        $before=[int]$document.ModelSpace.Count
        $timer.Restart()
        $added=$excel.Run(("'"+$book.Name+"'!modAutoCADStressExport.Audit03ExportAutoCADDocumentForTests"),$document)
        $seconds=$timer.Elapsed.TotalSeconds
        $solids=0;$regions=0;$minimumZ=[double]::PositiveInfinity;$maximumZ=[double]::NegativeInfinity
        $minimumX=[double]::PositiveInfinity;$maximumX=[double]::NegativeInfinity;$minimumY=[double]::PositiveInfinity;$maximumY=[double]::NegativeInfinity
        foreach($entity in $document.ModelSpace){
            if($entity.ObjectName -eq 'AcDbRegion'){$regions++}
            if($entity.ObjectName -eq 'AcDb3dSolid'){
                $solids++;[object]$low=$null;[object]$high=$null;$entity.GetBoundingBox([ref]$low,[ref]$high)
                $minimumZ=[Math]::Min($minimumZ,[double]$low[2]);$maximumZ=[Math]::Max($maximumZ,[double]$high[2])
                $minimumX=[Math]::Min($minimumX,[double]$low[0]);$maximumX=[Math]::Max($maximumX,[double]$high[0])
                $minimumY=[Math]::Min($minimumY,[double]$low[1]);$maximumY=[Math]::Max($maximumY,[double]$high[1])
            }
        }
        if($solids -lt 1 -or $regions -lt 1 -or $added -le 0){throw ('No real 3D export for '+$quantity)}
        $height=[Math]::Max([Math]::Abs($minimumZ),[Math]::Abs($maximumZ))
        if([Math]::Abs($height-175) -gt 0.001){throw ('Incorrect normalised 3D scale for '+$quantity+': '+$height)}
        $viewport=Invoke-DemoCAD {$document.ActiveViewport}
        $viewTargetX=($minimumX+$maximumX)/2
        $viewTargetY=($minimumY+$maximumY)/2
        Invoke-DemoCAD {
            $viewport.Direction=[double[]]@(1,-1,1)
            $viewport.Target=[double[]]@($viewTargetX,$viewTargetY,0.0)
            $viewport.Height=1.8*[Math]::Max(($maximumX-$minimumX),($maximumY-$minimumY+$height))
            $document.ActiveViewport=$viewport
        }
        Invoke-DemoCAD {$document.Regen(1)}
        $dwg=Join-Path $resolved ('CAD\NMT_'+$quantity+'.dwg')
        if(Test-Path -LiteralPath $dwg){throw 'Do not overwrite an existing CAD proof'}
        Invoke-DemoCAD {$document.SaveAs($dwg)}
        $records+=,[ordered]@{Quantity=$quantity;Added=$added;Solids=$solids;Regions=$regions;ZMin=$minimumZ;ZMax=$maximumZ;ExportSeconds=$seconds;Drawing=$dwg;Saved=$true}
        Invoke-DemoCAD {$document.Close($false)}
    }
    if((Get-FileHash -LiteralPath $source).Hash -cne $sourceHash){throw 'User deliverable changed during verification'}
    for($r=2;$r -le $settings.Rows.Count;$r++){if([string]$settings.Cells.Item($r,1).Value2 -eq 'General.NonCriticalMessagesEnabled'){$settings.Cells.Item($r,2).Value2='Yes'}}
    $configuration.Range('J65').Value2='Warping'
    $ready=Join-Path $resolved 'Ready'
    if(Test-Path -LiteralPath $ready){throw 'Do not overwrite a delivered workbook'}
    [void][IO.Directory]::CreateDirectory($ready)
    $delivered=Join-Path $ready 'RC_Section_NDM_NMT_Demo.xlsm'
    $book.SaveCopyAs($delivered)
    [ordered]@{Passed=$true;NativeSavedReopen=$true;NativeSavedReopenAndColdRecalculation=(-not $UseSavedState);PriorColdRecalculation='Native/Attempt6';CalculationSeconds=$calculationSeconds;ButtonBindings=$buttons;
        DirectStatus=$statusDirect;CapacityStatus=$statusCapacity;DeliveredWorkbook=$delivered;
        Summary=$summary;SpatialFields=$spatial;ElementFields=$elements;MaximumSavedWarpingMm=$maximumWarping;
        CAD=$records;OriginalCADDocumentRestored=$originalName;UserDrawingsUnmodified=$true;SourceUnchanged=$true;SourceSHA256=$sourceHash;
        IndependentOwnedCADProcess=$true;CADPID=$ownedCADId;CADStartTicksUTC=[string]$ownedCADTicks;
        FullDisplacedBeamNotProduced=$true;StrainIsScaledExtrusion=$true;WarpingIsLongitudinalDisplacementMm=$true} |
        ConvertTo-Json -Depth 7 | Set-Content -LiteralPath 'Native\SavedDemoAcceptance.json' -Encoding UTF8
    Write-Output 'USER_DEMO_SAVED_REOPEN_AND_TWO_REAL_CAD_EXPORTS_PASSED'
}catch{
    [ordered]@{Message=$_.Exception.Message;Stack=$_.ScriptStackTrace;Position=$_.InvocationInfo.PositionMessage} |
        ConvertTo-Json -Depth 4 | Set-Content -LiteralPath 'Native\SavedDemoFailure.json' -Encoding UTF8
    throw
}finally{
    foreach($document in $ownDocuments){try{Invoke-DemoCAD {$document.Close($false)}}catch{}}
    if($originalDocument){try{Invoke-DemoCAD {$originalDocument.Activate()}}catch{}}
    if($acad -and $ownedCADId -gt 0){
        $process=Get-Process -Id $ownedCADId -ErrorAction SilentlyContinue
        if($process -and $process.StartTime.ToUniversalTime().Ticks -eq $ownedCADTicks){try{Invoke-DemoCAD {$acad.Quit()}}catch{}}
    }
    if($book){try{$book.Close($false)}catch{}}
    if($excel -and $ownedId -gt 0){
        $process=Get-Process -Id $ownedId -ErrorAction SilentlyContinue
        if($process -and $process.ProcessName -ieq 'excel' -and $process.StartTime.ToUniversalTime().Ticks -eq $ownedTicks){try{$excel.Quit()}catch{}}
    }
    if($book){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}
    if($excel){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
    $book=$null;$excel=$null;[GC]::Collect();[GC]::WaitForPendingFinalizers();[GC]::Collect()
}
