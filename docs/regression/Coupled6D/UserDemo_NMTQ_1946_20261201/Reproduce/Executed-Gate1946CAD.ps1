
$ErrorActionPreference='Stop'
$resolved='D:\CodexScratch\RC_Section_NDM_TQ\UserDemo1946_NMTQ_20261201'
Set-Location -LiteralPath $resolved
$dir=Join-Path $resolved 'CAD02'
if(Test-Path $dir){throw 'Fresh CAD proof directory required'}
[void][IO.Directory]::CreateDirectory($dir)
$source=Join-Path $resolved 'Ready\RC_Section_NDM_NMTQ_Demo.xlsm'
$srcHash=(Get-FileHash $source).Hash
$excel=$null;$book=$null;$acad=$null;$originalDocument=$null;$ownDocuments=@();$records=@();$ownedId=0;$ownedTicks=0;$ownedCADId=0;$ownedCADTicks=0
$previousExcel=@(Get-Process Excel -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
$previousCAD=@(Get-Process acad -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public class DemoOfficeOwner{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
function Reserve{$m=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory;if($m.AvailableMBytes -lt 7012 -or ($m.CommitLimit-$m.CommittedBytes)/1GB -lt 9.5){throw 'Insufficient RAM/commit reserve'}}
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

try{
    Reserve
    $excel=New-Object -ComObject Excel.Application
    [uint32]$id=0;[void][DemoOfficeOwner]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$id)
    if(!$id -or $id -in $previousExcel){throw 'Private Excel required'}
    $ownedId=[int]$id;$ownedTicks=(Get-Process -Id $id).StartTime.ToUniversalTime().Ticks
    @{PID=$ownedId;StartTicksUTC=[string]$ownedTicks}|ConvertTo-Json|Set-Content 'Native/CAD02/CADExcelOwner.json' -Encoding UTF8
    $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=1
    $book=$excel.Workbooks.Open($source,0,$true)
    if(!$book.ReadOnly){throw 'Read-only delivered workbook required'}
    $configuration=$book.Worksheets.Item('Config')
    $timer=[Diagnostics.Stopwatch]::StartNew()
    Reserve
    $acad=New-Object -ComObject AutoCAD.Application.24.2
    [uint32]$cadOwner=0
    
    $previousCAD|ConvertTo-Json|Set-Content 'Native/CAD02/ProtectedCAD.json' -Encoding UTF8
    for($i=0;$i -lt 100;$i++){
        $cadHandle=Invoke-DemoCAD {$acad.HWND}
        if([long]$cadHandle -gt 0){[uint32]$cadOwner=0;[void][DemoOfficeOwner]::GetWindowThreadProcessId([IntPtr][long]$cadHandle,[ref]$cadOwner);if($cadOwner){break}}
        Start-Sleep -Milliseconds 250
    }
    @{HWND=[long]$cadHandle;PID=$cadOwner;Prior=$previousCAD}|ConvertTo-Json -Depth 3|Set-Content 'Native/CAD02/CADDiscovery.json' -Encoding UTF8

    [void][DemoOfficeOwner]::GetWindowThreadProcessId([IntPtr][long]$cadHandle,[ref]$cadOwner)
    if($cadOwner -le 0 -or $cadOwner -in $previousCAD){throw 'AutoCAD owner is not new; user instance will not be used'}
    $ownedCADId=[int]$cadOwner;$ownedCADTicks=(Get-Process -Id $ownedCADId).StartTime.ToUniversalTime().Ticks
    [ordered]@{PID=$ownedCADId;StartTicksUTC=[string]$ownedCADTicks;IndependentOwnedProcess=$true} | ConvertTo-Json | Set-Content -LiteralPath 'Native\CAD02\SavedDemoCADIdentity.json' -Encoding UTF8
    Invoke-DemoCAD {$acad.Visible=$false}
    $documents=Read-DemoCADProperty $acad 'Documents'
    $originalName=''
    foreach($display in @('StrengthState|Strain','StrengthState|Warping','CapacityState|Warping')){
        $state,$quantity=$display.Split('|');$configuration.Range('J64').Value2=$state
        $configuration.Range('J65').Value2=$quantity
        $document=Invoke-DemoCAD {$documents.Add()};$ownDocuments+=,$document
        Invoke-DemoCAD {$document.Activate()}
        $before=[int]$document.ModelSpace.Count
        $timer.Restart()
        $added=$excel.Run(("'"+$book.Name+"'!modAutoCADStressExport.Audit03ExportAutoCADDocumentForTests"),$document)
        $seconds=$timer.Elapsed.TotalSeconds
        $bounds=@();$solids=0;$regions=0;$minimumZ=[double]::PositiveInfinity;$maximumZ=[double]::NegativeInfinity
        $minimumX=[double]::PositiveInfinity;$maximumX=[double]::NegativeInfinity;$minimumY=[double]::PositiveInfinity;$maximumY=[double]::NegativeInfinity
        foreach($entity in $document.ModelSpace){
            if($entity.ObjectName -eq 'AcDbRegion'){$regions++}
            if($entity.ObjectName -eq 'AcDb3dSolid'){
                $solids++;[object]$low=$null;[object]$high=$null;$entity.GetBoundingBox([ref]$low,[ref]$high)
                $bounds+=,[ordered]@{X=([double]$low[0]+[double]$high[0])/2;Y=([double]$low[1]+[double]$high[1])/2;ZMin=[double]$low[2];ZMax=[double]$high[2]};$minimumZ=[Math]::Min($minimumZ,[double]$low[2]);$maximumZ=[Math]::Max($maximumZ,[double]$high[2])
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
        $dwg=Join-Path $resolved ('CAD02\NMTQ_'+$state+'_'+$quantity+'.dwg')
        if(Test-Path -LiteralPath $dwg){throw 'Do not overwrite an existing CAD proof'}
        Invoke-DemoCAD {$document.SaveAs($dwg)}
        $bounds|ConvertTo-Json -Depth 3|Set-Content (Join-Path $resolved ('Native/CAD02/'+$state+'_'+$quantity+'_SolidBounds.json')) -Encoding UTF8
        $records+=,[ordered]@{State=$state;Quantity=$quantity;Added=$added;Solids=$solids;Regions=$regions;ZMin=$minimumZ;ZMax=$maximumZ;ExportSeconds=$seconds;Drawing=$dwg;Saved=$true}
        Invoke-DemoCAD {$document.Close($false)}
    }

    if((Get-FileHash $source).Hash -cne $srcHash){throw 'Delivered workbook changed'}
    $records|ConvertTo-Json -Depth 5|Set-Content 'Native/CAD02/CADAcceptance.json' -Encoding UTF8
}catch{
    @{Message=$_.Exception.Message;Position=$_.InvocationInfo.PositionMessage}|ConvertTo-Json|Set-Content 'Native/CAD02/CADFailure.json' -Encoding UTF8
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
