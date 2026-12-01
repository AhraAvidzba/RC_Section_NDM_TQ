# Проверяет сохранённые DWG по объектам ModelSpace в отдельном AutoCAD.
$ErrorActionPreference='Stop'
$root='D:/CodexScratch/RC_Section_NDM_TQ/UserFullMaterial1948_NMTQ_20261201MaterialComment'
$proof=Join-Path $root 'Native/CAD03'
$cases=Get-Content (Join-Path $proof 'CADAcceptance.json') -Raw -Encoding utf8|ConvertFrom-Json
$mem=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
if($mem.AvailableMBytes -lt 7012 -or ($mem.CommitLimit-$mem.CommittedBytes)/1GB -lt 9.5){throw 'Insufficient reserve for private AutoCAD'}
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public class HoopDWGOwner{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
function Read-Cad([scriptblock]$Action){
    for($i=0;$i -lt 80;$i++){try{return ,(& $Action)}catch{
        if($_.Exception.GetBaseException().HResult -notin @(-2147418111,-2147417846) -or $i -eq 79){throw}
        Start-Sleep -Milliseconds 250
    }}
}
function Read-CadValue([scriptblock]$Action,[string]$Label){
    for($attempt=0;$attempt -lt 80;$attempt++){
        $val=Read-Cad $Action
        if($null -ne $val){return ,$val}
        Start-Sleep -Milliseconds 200
    }
    throw "AutoCAD returned no value for $Label"
}
$before=@(Get-Process acad -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
$cad=$null;$doc=$null;$ownedId=0
try{
    $cad=New-Object -ComObject AutoCAD.Application.24.2
    $handle=Read-Cad {$cad.HWND}
    [uint32]$id=0;[void][HoopDWGOwner]::GetWindowThreadProcessId([IntPtr][long]$handle,[ref]$id)
    if(!$id -or $id -in $before){throw 'Private AutoCAD required'}
    $ownedId=[int]$id;$ticks=(Get-Process -Id $id).StartTime.ToUniversalTime().Ticks
    [ordered]@{PID=$ownedId;Ticks="$ticks"}|ConvertTo-Json|Set-Content (Join-Path $proof 'ReopenOwner.json') -Encoding UTF8
    $null=Read-Cad {$cad.Visible=$false}
    foreach($case in $cases){
        $file=[IO.Path]::GetFullPath($case.Drawing)
        if([IO.Path]::GetDirectoryName($file) -ine [IO.Path]::GetFullPath((Join-Path $root 'CAD03'))){throw 'Unexpected drawing'}
        $pin=(Get-FileHash $file).Hash
        $doc=Read-Cad {$cad.Documents.Open($file,$true)}
        $space=Read-CadValue {,$doc.GetType().InvokeMember('ModelSpace',[Reflection.BindingFlags]::GetProperty,$null,$doc,$null)} 'ModelSpace'
        $count=Read-CadValue {$space.GetType().InvokeMember('Count',[Reflection.BindingFlags]::GetProperty,$null,$space,$null)} 'Count'
        $bodies=@();$kinds=@{}
        for($index=0;$index -lt $count;$index++){
            $entity=Read-CadValue {,$space.GetType().InvokeMember('Item',[Reflection.BindingFlags]::InvokeMethod,$null,$space,[object[]]@([int]$index))} "Object $index"
            $kind=Read-CadValue {$entity.GetType().InvokeMember('ObjectName',[Reflection.BindingFlags]::GetProperty,$null,$entity,$null)} "Type $index"
            $kinds[$kind]=1+$kinds[$kind]
            if($kind -eq 'AcDb3dSolid'){
                $box=Read-Cad {[object]$lo=$null;[object]$hi=$null;$entity.GetBoundingBox([ref]$lo,[ref]$hi)
                    [pscustomobject]@{X=($lo[0]+$hi[0])/2;Y=($lo[1]+$hi[1])/2;ZMin=$lo[2];ZMax=$hi[2]}}
                $bodies+=,$box
            }
        }
        $out=Join-Path $proof ($case.State+'_'+$case.Quantity+'_Reopened.json')
        [ordered]@{Drawing=$file;SHA256=$pin;Objects=$count;Types=$kinds;Bounds=$bodies}|ConvertTo-Json -Depth 6|Set-Content $out -Encoding UTF8
        $null=Read-Cad {$doc.Close($false)};$doc=$null
        if((Get-FileHash $file).Hash -cne $pin){throw 'Saved DWG changed'}
    }
}finally{
    if($doc){try{$doc.Close($false)}catch{}}
    if($ownedId){$p=Get-Process -Id $ownedId -ErrorAction SilentlyContinue
        if($p -and $p.StartTime.ToUniversalTime().Ticks -eq $ticks){$null=Read-Cad {$cad.Quit()}}}
    if($cad){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($cad)}
}
