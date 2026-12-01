param([Parameter(Mandatory=$true)][string]$Folder)
$ErrorActionPreference='Stop'
if($Folder -notmatch '^D:[\\/]CodexScratch[\\/]RC_Section_NDM_TQ[\\/]UserDemo(1941|1946)_NMTQ_20261201[\\/]Trial[0-9]{2}$'){throw 'Unexpected private demo path'}
Set-Location -LiteralPath $Folder
function SaveData($Path,$Value){$Value|ConvertTo-Json -Depth 9|Set-Content -LiteralPath $Path -Encoding UTF8}
function CheckMemory {
    $m=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
    if($m.AvailableMBytes -lt 7012 -or ($m.CommitLimit-$m.CommittedBytes)/1GB -lt 9.5){throw 'Memory reserve below 7012 MiB / 9.5 GiB'}
}
CheckMemory
Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using System.Threading;
public class DemoButton {
    delegate bool Each(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p,Each f,IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(Each f,IntPtr l);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h,StringBuilder b,int n);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h,StringBuilder b,int n);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern bool ScreenToClient(IntPtr h,ref Pt p);
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h,out Rect r);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h,uint m,IntPtr w,IntPtr l);
    [DllImport("user32.dll")] static extern IntPtr GetDlgItem(IntPtr h,int id);
    struct Pt {public int x,y;}
    struct Rect {public int l,t,r,b;}
    static string Read(IntPtr h,bool cls){var b=new StringBuilder(16000);if(cls)GetClassName(h,b,b.Capacity);else GetWindowText(h,b,b.Capacity);return b.ToString();}
    public static long Click(IntPtr top,uint owner,int x,int y){
        IntPtr found=IntPtr.Zero;
        EnumChildWindows(top,delegate(IntPtr h,IntPtr n){
            uint id; GetWindowThreadProcessId(h,out id);Rect r;GetWindowRect(h,out r);
            if(id==owner && Read(h,true)=="EXCEL7" && IsWindowVisible(h) && x>=r.l && x<r.r && y>=r.t && y<r.b){found=h;return false;} return true;
        },IntPtr.Zero);
        if(found==IntPtr.Zero) throw new Exception("No verified Excel worksheet HWND at shape center");
        Pt p=new Pt{x=x,y=y};if(!ScreenToClient(found,ref p))throw new Exception("ScreenToClient failed");
        IntPtr pos=(IntPtr)((p.y<<16)|(p.x&65535));
        if(!PostMessage(found,0x200,IntPtr.Zero,pos)||!PostMessage(found,0x201,(IntPtr)1,pos)||!PostMessage(found,0x202,IntPtr.Zero,pos))throw new Exception("Posting worksheet click failed");
        return found.ToInt64();
    }
    public static string ReadAndAccept(uint owner){
        string text=null;
        EnumWindows(delegate(IntPtr h,IntPtr n){
            uint id; GetWindowThreadProcessId(h,out id);
            if(id!=owner || Read(h,true)!="#32770" || Read(h,false)!="RC Section NDM" || !IsWindowVisible(h))return true;
            var strings=new List<string>();
            EnumChildWindows(h,delegate(IntPtr c,IntPtr a){if(Read(c,true)=="Static") strings.Add(Read(c,false));return true;},IntPtr.Zero);
            var ok=GetDlgItem(h,1);if(ok==IntPtr.Zero)throw new Exception("No private dialog OK button");
            text=String.Join("\n",strings.ToArray());PostMessage(h,0x111,(IntPtr)1,ok);return false;
        },IntPtr.Zero);
        return text;
    }
    public static string LastDialog;
    static volatile bool done;
    public static void BeginDialogCapture(uint owner){
        done=false;
        var thread=new Thread(delegate(){while(!done){var text=ReadAndAccept(owner);if(!String.IsNullOrEmpty(text)){LastDialog=text;return;} Thread.Sleep(125);}});
        thread.IsBackground=true;thread.Start();
    }
    public static void EndDialogCapture(){done=true;}
}
'@
$inputPlan=Get-Content 'Input.json' -Raw -Encoding UTF8|ConvertFrom-Json
$name='RC_Section_NDM_NMTQ_Demo.xlsm'
$path=Join-Path $Folder $name
if((Get-FileHash $path).Hash -cne $inputPlan.working_source_sha){throw 'Gate1941 workbook SHA mismatch'}
$previous=@(Get-Process Excel -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
$app=$null;$book=$null;$own=0
try{
    $app=New-Object -ComObject Excel.Application
    [uint32]$owner=0;[void][DemoButton]::GetWindowThreadProcessId([IntPtr]$app.Hwnd,[ref]$owner)
    if(!$owner -or $owner -in $previous){throw 'Existing Excel process cannot be used'}
    $own=$owner;$ticks=(Get-Process -Id $own).StartTime.ToUniversalTime().Ticks
    SaveData 'Owner.json' ([ordered]@{PID=$own;Ticks="$ticks"})
    $app.DisplayAlerts=$false;$app.AutomationSecurity=1;$app.EnableEvents=$false
    $book=$app.Workbooks.Open($path,0,$false)
    if([int]($Folder.Substring($Folder.Length-2)) -ge 6){
        $project=$book.VBProject;$module=$project.VBComponents.Item('CStrengthResult').CodeModule
        $targetSource=$module.Lines(1,$module.CountOfLines)
        $targetSource|Set-Content 'Before-CStrengthResult.txt' -Encoding UTF8
        $from='        capacity.AppendCommentTo comment'
        $sourceFolder=(Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
        $sourceClass=Join-Path $sourceFolder 'src/Batch/CStrengthResult.cls'
        $realSource=[IO.File]::ReadAllText($sourceClass)
        $pattern='(?m)^        Dim includePeakComment As Boolean\r?\n        If Not mCapacity Is Nothing Then includePeakComment = [^\r\n]+\r?\n        capacity.AppendCommentTo comment, includePeakComment'
        $changed=[regex]::Matches($realSource,$pattern)
        if($changed.Count -ne 1){throw 'Missing audited source change'}
        $fixed=$changed[0].Value -replace '\r?\n',"`r`n"
        $codeLines=$targetSource -split '\r?\n'
        $indices=@(1..$codeLines.Count|Where-Object {$codeLines[$_-1] -ceq $from})
        if($indices.Count -ne 1){throw 'Original calculation status aggregator differs'}
        $module.DeleteLines($indices[0],1);$module.InsertLines($indices[0],$fixed)
        $after=$module.Lines(1,$module.CountOfLines)
        if($after -ine $targetSource.Replace($from,$fixed)){throw 'Unexpected code changes outside CStrengthResult.ResultMeta'}
        $after |Set-Content 'After-CStrengthResult.txt' -Encoding UTF8
        $app.VBE.ActiveVBProject=$project
        $compile=$app.VBE.CommandBars.FindControl(1,578)
        if($null -eq $compile){throw 'Missing VBA Compile command'}
        if($compile.Enabled){$compile.Execute()}
        for($i=0;$i -lt 40 -and $compile.Enabled;$i++){Start-Sleep -Milliseconds 250}
        if($compile.Enabled){throw 'VBA compile failed'}
        SaveData 'CodeChange.json' ([ordered]@{Module='CStrengthResult';Method='ResultMeta';ModifiedOnlyExpectedLines=$true;Compiled=$true;RepoSourceSHA=(Get-FileHash $sourceClass).Hash;OriginalModuleSHA=(Get-FileHash 'Before-CStrengthResult.txt').Hash;UpdatedModuleSHA=(Get-FileHash 'After-CStrengthResult.txt').Hash})
    }
    $cfg=$book.Worksheets.Item('Config');$sec=$book.Worksheets.Item('Сечения');$calc=$book.Worksheets.Item('Расчет')
    $before=@($cfg.ProtectContents,$sec.ProtectContents,$calc.ProtectContents,$book.ProtectStructure)
    if(!$inputPlan.prepared){
    $cfg.Range('H71:Q100').ClearContents()
    foreach($sh in $inputPlan.cells.PSObject.Properties){
        $target=$book.Worksheets.Item($sh.Name)
        foreach($kv in $sh.Value.PSObject.Properties){
            $cell=$target.Range($kv.Name);$type=$kv.Value[0];$v=$kv.Value[1]
            if($type -ceq 'formula'){$property='Formula';$actualValue=[string]('='+$v)}
            elseif($type -ceq 'n'){$property='Value2';$actualValue=[double]::Parse([string]$v,[Globalization.CultureInfo]::InvariantCulture)}
            else{$property='Value2';$actualValue=[string]$v}
            [void]$cell.GetType().InvokeMember($property,[Reflection.BindingFlags]::SetProperty,$null,$cell,([object[]]@($actualValue)))
        }
    }
    }
    $app.Calculate()
    $readback=[ordered]@{}
    foreach($sh in $inputPlan.cells.PSObject.Properties){
        $target=$book.Worksheets.Item($sh.Name)
        foreach($kv in $sh.Value.PSObject.Properties){
            $cell=$target.Range($kv.Name);$v=$cell.Value2
            if($kv.Value[0] -ceq 'formula'){if($cell.Formula -cne ('='+$kv.Value[1])){throw "Formula mismatch $($kv.Name)"}}
            elseif($kv.Value[0] -ceq 'n'){
                $expected=[double]::Parse([string]$kv.Value[1],[Globalization.CultureInfo]::InvariantCulture)
                if([Math]::Abs(([double]$v)-$expected) -gt 1e-12*(1+[Math]::Abs($expected))){throw "Numeric mismatch $($kv.Name) $v / $expected"}
            }elseif([string]$v -cne [string]$kv.Value[1]){throw "Text mismatch $($kv.Name)"}
            $readback[($sh.Name+'!'+$kv.Name)]=$v
        }
    }
    SaveData 'InputsReadBack.json' $readback
    if(!$inputPlan.prepared){
    $geometry=$app.Run(("'"+$book.Name+"'!modWorkbookCalculation.FormSectionForWorkbook"),$book)
    $geometry | Set-Content 'Geometry.txt' -Encoding UTF8
    if($geometry -notmatch 'сформирован|построен|элементов бетона'){throw "Geometry failed: $geometry"}
    }
    CheckMemory
    $calc.Activate()
    $win=$app.ActiveWindow;$win.ScrollRow=1;$win.ScrollColumn=1
    $shape=@($calc.Shapes|Where-Object {$_.OnAction -match '(^|[.!])RunSectionCalculation$'})
    if($shape.Count -ne 1){throw 'No single Calculate button'}
    $btn=$shape[0]
    $book.Save()
    SaveData 'Button.json' ([ordered]@{Name=$btn.Name;OnAction=$btn.OnAction;Anchor=$btn.TopLeftCell.Address();Left=$btn.Left;Top=$btn.Top;Protection=$before})
    $notice=$cfg.Range('B6').Value2
    if($cfg.Range('A6').Value2 -cne 'General.NonCriticalMessagesEnabled'){throw 'Notice control mismatch'}
    $cfg.Range('B6').Value2='No'
    $method=[string]$btn.OnAction
    if($method -cne 'RunSectionCalculation'){throw "Unexpected assignment $method"}
    SaveData 'Click.json' ([ordered]@{Owner=$own;Input='Excel.Application.Run of exact OnAction of private btnRunSectionCalculation';OnAction=$method;LiteralMouseClick=$false;NonCriticalMessagesDuringRun='No';NonCriticalMessagesSaved=$notice})
    [DemoButton]::BeginDialogCapture($own)
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $null=$app.Run(("'"+$book.Name+"'!"+$method))
    $elapsed=$timer.Elapsed.TotalSeconds
    [DemoButton]::EndDialogCapture()
    if([DemoButton]::LastDialog){[DemoButton]::LastDialog|Set-Content 'CalculateDialog.txt' -Encoding UTF8}
    $cfg.Range('B6').Value2=[string]$notice
    Start-Sleep -Milliseconds 400
    $win.ScrollRow=1;$win.ScrollColumn=1;$win.Zoom=100
    $calc.Range('A1').Select();$book.Save();$book.Close($false);$book=$null
    $book=$app.Workbooks.Open($path,0,$true)
    $r=$book.Worksheets.Item('Results');$c=$book.Worksheets.Item('Config')
    $raw=$r.Range('A10:AG13').Value2;$rows=@()
    foreach($i in 1..4){$line=@();foreach($j in 1..33){$line+=,$raw[$i,$j]};$rows+=,$line}
    $f=$book.Names.Item('rngNDMCoupledFields').RefersToRange.Cells.Item(1,1)
    $a=$f.Resize(2500,10).Value2;$count=0;$maxWarp=0.;$sample=@()
    for($i=2;$i -le 2500 -and $null -ne $a[$i,1];$i++){
        $count++;$value=[double]($a.GetValue($i,10));$maxWarp=[Math]::Max($maxWarp,[Math]::Abs($value))
        if($i -le 5){$line=@();foreach($j in 1..10){$line+=,$a[$i,$j]};$sample+=,$line}
    }
    $protection=@($c.ProtectContents,$book.Worksheets.Item('Сечения').ProtectContents,$book.Worksheets.Item('Расчет').ProtectContents,$book.ProtectStructure)
    if(($before -join ',') -cne ($protection -join ',')){throw 'Protection changed'}
    $cadActions=@($book.Worksheets.Item('Расчет').Shapes|Where-Object {$_.OnAction -match 'ExportSectionStressToAutoCAD$'}|ForEach-Object {$_.OnAction})
    SaveData 'Reopened.json' ([ordered]@{ReadOnly=$book.ReadOnly;ButtonSeconds=$elapsed;Summary=$rows;SpatialRows=$count;Sample=$sample;MaxAbsWarp=$maxWarp;SelectedState=$c.Range('J64').Value2;SelectedQuantity=$c.Range('J65').Value2;CADButtons=$cadActions;Protection=$protection;SourceSHA=$inputPlan.source_sha256;SavedSHA=(Get-FileHash $path).Hash})
    Write-Output ("NATIVE_COMPLETE button_seconds="+$elapsed+" fields="+$count+" capacity="+$raw[4,7])
}catch{
    SaveData 'Failure.json' ([ordered]@{Message=$_.Exception.Message;Position=$_.InvocationInfo.PositionMessage;Stack=$_.ScriptStackTrace})
    throw
}finally{
    if($book){try{$book.Close($false)}catch{}}
    if($app -and $own){
        $p=Get-Process -Id $own -ErrorAction SilentlyContinue
        if($p -and $p.ProcessName -ieq 'excel' -and $p.StartTime.ToUniversalTime().Ticks -eq $ticks){try{$app.Quit()}catch{}}
    }
    if($book){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}
    if($app){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
