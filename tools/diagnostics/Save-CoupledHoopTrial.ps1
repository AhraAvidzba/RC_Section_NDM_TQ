# Сохраняет уже рассчитанную частную книгу после закрытия диалога в изолированном экземпляре Excel.
param([ValidateSet('Hoop16','Hoop8Step37p5')][string]$Case)
$ErrorActionPreference='Stop'
$folder=Join-Path 'D:/CodexScratch/RC_Section_NDM_TQ/UserFullMaterial1948_NMTQ_20261201' "$Case/Trial01"
$path=Join-Path $folder 'RC_Section_NDM_NMTQ_Demo.xlsm'
$owner=Get-Content (Join-Path $folder 'Owner.json') -Raw|ConvertFrom-Json
$worker=Get-Process -Id $owner.PID -ErrorAction Stop
if($worker.ProcessName -ine 'EXCEL' -or $worker.StartTime.ToUniversalTime().Ticks -ne [long]$owner.Ticks){throw 'Private Excel process differs'}
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
public class HoopOwnedExcelWindow {
    delegate bool Each(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(Each f,IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p,Each f,IntPtr l);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h,StringBuilder name,int n);
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h,uint obj,ref Guid iid,[MarshalAs(UnmanagedType.IDispatch)] out object value);
    public static object Get(uint owner){
        object item=null;
        EnumWindows(delegate(IntPtr h,IntPtr l){uint p;GetWindowThreadProcessId(h,out p);if(p!=owner)return true;
            EnumChildWindows(h,delegate(IntPtr c,IntPtr unused){var s=new StringBuilder(80);GetClassName(c,s,s.Capacity);
                if(s.ToString()!="EXCEL7")return true;
                var iid=new Guid("00020400-0000-0000-C000-000000000046");
                return AccessibleObjectFromWindow(c,0xFFFFFFF0U,ref iid,out item)!=0;},IntPtr.Zero);return item==null;
        },IntPtr.Zero);
        return item;
    }
}
'@
$win=[HoopOwnedExcelWindow]::Get([uint32]$owner.PID)
if(!$win){throw 'Owned workbook window unavailable'}
$app=$win.Application
$books=@($app.Workbooks)
if($books.Count -ne 1 -or $books[0].FullName -ine [IO.Path]::GetFullPath($path)){throw 'Unexpected workbook, recovery stopped'}
$book=$books[0]
$report=Join-Path $folder 'RC_Section_NDM_execution_report.txt'
if((Get-Content $report -Raw) -notmatch 'NumFail'){throw 'Missing completed failure report'}
$cfg=$book.Worksheets.Item('Config')
if($cfg.Range('A6').Value2 -cne 'General.NonCriticalMessagesEnabled'){throw 'Settings layout differs'}
$cfg.Range('B6').Value2='Yes'
$book.Save()
$book.Close($false)
$again=$app.Workbooks.Open($path,0,$true)
try {
    $r=$again.Worksheets.Item('Results')
    $values=$r.Range('A13:AG13').Value2
    $row=@();foreach($j in 1..33){$row+=,$values[1,$j]}
    if(-not $again.ReadOnly -or ($row -join ' ') -notmatch 'NumFail' -or [string]$row[2] -notmatch '240'){throw 'Saved Results differ from native report'}
    [ordered]@{SavedSHA=(Get-FileHash $path).Hash;ReadOnly=$again.ReadOnly;SummaryRow=$row;Owner=$owner;TimingSource=$report} |
        ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $folder 'RecoveredResults.json') -Encoding UTF8
} finally {
    $again.Close($false)
    if($worker.StartTime.ToUniversalTime().Ticks -eq [long]$owner.Ticks){$app.Quit()}
}
