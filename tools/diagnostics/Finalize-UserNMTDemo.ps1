# ДЛЯ ТЕСТОВ: актуализирует только кэш формул примера и повторно открывает окончательный файл пользователя.
param([Parameter(Mandatory=$true)][string]$DemoRoot)
$ErrorActionPreference='Stop'
$resolved=(Resolve-Path -LiteralPath $DemoRoot).Path
if($resolved -notmatch '^D:\\CodexScratch\\RC_Section_NDM_TQ\\UserDemo1881_NMT_20261130$'){throw 'Unexpected demo root'}
Set-Location -LiteralPath $resolved
. './Guard-IsolatedOffice.ps1'
Assert-IsolatedOfficeReady 'UserDemoFinalFileReopen'
$memory=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
if(($memory.CommitLimit-$memory.CommittedBytes)/1GB -lt 8.5){throw 'Insufficient commit reserve'}
if(Test-Path -LiteralPath 'Native/FinalFileVerification.json'){throw 'Do not repeat terminal finalisation'}
$path=Join-Path $resolved 'Ready\RC_Section_NDM_NMT_Demo.xlsm'
$before=(Get-FileHash -LiteralPath $path).Hash
$previous=@(Get-Process Excel -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public static class FinalDemoOwner{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
$excel=$null;$book=$null;$ownedVerified=$false
try{
    $excel=New-Object -ComObject Excel.Application
    [uint32]$owner=0;[void][FinalDemoOwner]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$owner)
    if($owner -le 0 -or $owner -in $previous){throw 'Final Excel owner is not new'}
    $ticks=(Get-Process -Id $owner).StartTime.ToUniversalTime().Ticks
    $ownedVerified=$true
    Write-Output ('OWNED_EXCEL: id='+$owner+'; utcStartTicks='+$ticks)
    $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=3
    $book=$excel.Workbooks.Open($path,0,$false)
    $excel.Calculate()
    $sheet=$book.Worksheets.Item('Config')
    $expected=@(200000.0,400.0,350.0,0.025,0.018);$aliases=@()
    for($column=10;$column -le 14;$column++){
        $cell=$sheet.Cells.Item(136,$column)
        if([double]$cell.Value2 -ne $expected[$column-10] -or -not $cell.HasFormula){throw 'Incorrect live steel alias'}
        $aliases+=,[ordered]@{Cell=$cell.Address();Formula=$cell.Formula;Value=$cell.Value2;Fill=$cell.Interior.Color}
    }
    $accepted=@{}
    foreach($quantity in @('Strain','Warping')){
        $sheet.Range('J65').Value2=$quantity
        if(-not $sheet.Range('J65').Validation.Value){throw ('Saved validation rejects '+$quantity)}
        $accepted[$quantity]=$true
    }
    $book.Worksheets.Item('Расчет').Activate()
    $book.Worksheets.Item('Расчет').Range('A1').Select()
    $book.Save();$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book);$book=$null
    $book=$excel.Workbooks.Open($path,0,$true)
    if(-not $book.ReadOnly){throw 'Final reopen must be read-only'}
    $sheet=$book.Worksheets.Item('Config')
    if([string]$sheet.Range('J65').Value2 -cne 'Warping'){throw 'Final default quantity changed'}
    if([string]$sheet.Range('H71').Value2 -cne '1' -or [string]$sheet.Range('H72').Value2 -ne ''){throw 'Demo must contain exactly one combination'}
    $summary=$book.Names.Item('rngBatchSummary').RefersToRange.Cells.Item(1,1)
    if([string]$summary.Offset(12,5).Value2 -cne 'OK' -or [string]$summary.Offset(12,6).Value2 -cne 'OK'){throw 'Final status differs'}
    if([string]$book.ActiveSheet.Name -cne 'Расчет'){throw 'Final book does not open on calculation buttons'}
    $fields=$book.Names.Item('rngNDMCoupledFields').RefersToRange.Cells.Item(1,1)
    if([string]$fields.Offset(1,4).Value2 -eq '' -or [string]$fields.Offset(244,4).Value2 -eq ''){throw 'Final spatial fields incomplete'}
    [ordered]@{Passed=$true;Workbook=$path;BeforeSHA256=$before;FinalSHA256=(Get-FileHash -LiteralPath $path).Hash;
        FinalNativeSaveAndReadOnlyReopen=$true;ExactlyOneCombination=$true;DirectStatus='OK';CapacityStatus='OK';
        DefaultQuantity='Warping';OpensOn='Расчет';SteelAliases=$aliases;ValidationValuesAccepted=$accepted;
        ValidationNativeDropdownMenuNotObserved=$true;NoNewNonlinearSolve=$true;PID=[int]$owner;StartTicksUTC=[string]$ticks} |
        ConvertTo-Json -Depth 6|Set-Content -LiteralPath 'Native/FinalFileVerification.json' -Encoding UTF8
    Write-Output 'USER_DEMO_FINAL_SAVED_FILE_REOPEN_PASSED'
}finally{
    if($book){try{$book.Close($false)}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}
    if($excel){
        if($ownedVerified){
            $process=Get-Process -Id $owner -ErrorAction SilentlyContinue
            if($process -and $process.ProcessName -ieq 'excel' -and $process.StartTime.ToUniversalTime().Ticks -eq $ticks){try{$excel.Quit()}catch{}}
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    $book=$null;$excel=$null;[GC]::Collect();[GC]::WaitForPendingFinalizers();[GC]::Collect()
}
