# Проверяет выбор значений непосредственно в раскрытых списках частной книги.
param([string]$Trial='Trial01',[ValidateSet('Gate1947ASDPublicIntegration_20261201','Rev1947ASDPublicComments_20261201')][string]$Variant='Gate1947ASDPublicIntegration_20261201')
$ErrorActionPreference='Stop'
if($Trial -notmatch '^Trial[0-9]{2}$'){throw 'Неверное имя попытки.'}
$root=Join-Path 'D:\CodexScratch\RC_Section_NDM_TQ' $Variant
$bookPath=Join-Path $root 'workbook\output\RC_Section_NDM.xlsm'
$output=Join-Path $root ('Native\Dropdowns'+$Trial+'.json')
if(Test-Path $output){throw 'Протокол попытки уже существует.'}
$beforeHash=(Get-FileHash $bookPath).Hash
$result=[ordered]@{SourceSHA256=$beforeHash;Rows=@();Events=@();Passed=$false}
function SaveReport{$result|ConvertTo-Json -Depth 10|Set-Content -Encoding utf8 -LiteralPath $output}
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Text;
using System.Runtime.InteropServices;
public class ValidationWindows {
 public class W {public long H;public string C;public int X,Y,R,B;}
 delegate bool Func(IntPtr h,IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumWindows(Func f,IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p,Func f,IntPtr l);
 [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);
 [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h,StringBuilder name,int n);
 [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h,out Rect r);
 [DllImport("user32.dll")] static extern bool ShowWindowAsync(IntPtr h,int command);
 [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h,IntPtr after,int x,int y,int cx,int cy,uint flags);
 [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
 [DllImport("user32.dll")] static extern bool AttachThreadInput(uint caller,uint target,bool attach);
 [DllImport("user32.dll")] static extern bool GetKeyboardState(byte[] state);
 [DllImport("user32.dll")] static extern bool SetKeyboardState(byte[] state);
 public static void OpenMenu(long target,uint pid){IntPtr h=(IntPtr)target;uint p;uint thread=GetWindowThreadProcessId(h,out p);uint self=GetCurrentThreadId();
   if(p!=pid||!AttachThreadInput(self,thread,true))throw new Exception("Cannot attach private Excel queue");
   var original=new byte[256];bool saved=false;
   try{saved=GetKeyboardState(original);if(!saved)throw new Exception("Cannot read keyboard state");var alt=(byte[])original.Clone();alt[18]=128;
     if(!SetKeyboardState(alt))throw new Exception("Cannot set private Alt state");
     PostMessage(h,0x104,(IntPtr)40,(IntPtr)0x21500001);System.Threading.Thread.Sleep(180);
     PostMessage(h,0x105,(IntPtr)40,(IntPtr)0xE1500001L);System.Threading.Thread.Sleep(120);
   }finally{if(saved)SetKeyboardState(original);AttachThreadInput(self,thread,false);}
 }
 public static void Restore(uint pid){foreach(W w in Windows(pid)){if(w.C!="XLMAIN")continue;ShowWindowAsync((IntPtr)w.H,9);System.Threading.Thread.Sleep(180);SetWindowPos((IntPtr)w.H,IntPtr.Zero,80,80,1100,820,0x14);}}
 [DllImport("user32.dll")] static extern bool ScreenToClient(IntPtr h,ref Pt p);
 [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h,uint m,IntPtr w,IntPtr l);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern IntPtr SendMessageTimeout(IntPtr h,uint m,IntPtr w,StringBuilder b,uint flags,uint timeout,out IntPtr result);
 [DllImport("user32.dll")] static extern bool GetGUIThreadInfo(uint thread,ref GUI info);
 struct Rect {public int l,t,r,b;}
 struct Pt {public int x,y;}
 struct GUI {public int size,flags;public IntPtr active,focus,capture,menu,move,caret;public Rect rc;}
 public static long Focus(long top){uint p;uint thread=GetWindowThreadProcessId((IntPtr)top,out p);GUI g=new GUI();g.size=Marshal.SizeOf(g);return GetGUIThreadInfo(thread,ref g)?g.focus.ToInt64():0;}
 public static W[] Windows(uint pid){
   var set=new HashSet<IntPtr>();var output=new List<W>();
   Func add=delegate(IntPtr h,IntPtr l){uint p;GetWindowThreadProcessId(h,out p);if(p!=pid||!IsWindowVisible(h)||!set.Add(h))return true;
     Rect r;GetWindowRect(h,out r);var c=new StringBuilder(240);GetClassName(h,c,c.Capacity);
     output.Add(new W{H=h.ToInt64(),C=c.ToString(),X=r.l,Y=r.t,R=r.r,B=r.b});return true;};
   EnumWindows(delegate(IntPtr h,IntPtr l){uint p;GetWindowThreadProcessId(h,out p);if(p==pid){add(h,l);EnumChildWindows(h,add,l);}return true;},IntPtr.Zero);return output.ToArray();
 }
 [DllImport("user32.dll")] static extern IntPtr ChildWindowFromPointEx(IntPtr h,Pt pt,uint skip);
 [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h,IntPtr dc,uint flags);
 public static void Click(W window,uint pid,int x,int y){
   IntPtr h=(IntPtr)window.H;uint owner; GetWindowThreadProcessId(h,out owner);
   if(owner!=pid||x<window.X||x>=window.R||y<window.Y||y>=window.B)throw new Exception("Click is outside owned window");
   Pt p=new Pt{x=x,y=y};if(!ScreenToClient(h,ref p))throw new Exception("Invalid owned window");
   for(int depth=0;depth<8;depth++){IntPtr child=ChildWindowFromPointEx(h,p,7);if(child==IntPtr.Zero||child==h)break;uint check;GetWindowThreadProcessId(child,out check);if(check!=pid)throw new Exception("Unexpected child");h=child;p=new Pt{x=x,y=y};ScreenToClient(h,ref p);}
   IntPtr pos=(IntPtr)((p.y<<16)|(p.x&65535));PostMessage(h,0x200,IntPtr.Zero,pos);PostMessage(h,0x201,(IntPtr)1,pos);PostMessage(h,0x202,IntPtr.Zero,pos);
 }
 public static void Key(long hwnd,uint pid,int key){uint p; GetWindowThreadProcessId((IntPtr)hwnd,out p);if(p!=pid)throw new Exception("Foreign keyboard target");PostMessage((IntPtr)hwnd,0x100,(IntPtr)key,IntPtr.Zero);PostMessage((IntPtr)hwnd,0x101,(IntPtr)key,(IntPtr)0xC0000001L);}
 public static string[] Items(W w){IntPtr n;var b=new StringBuilder(1024);
   if(SendMessageTimeout((IntPtr)w.H,0x18B,IntPtr.Zero,b,2,100,out n)==IntPtr.Zero||n.ToInt64()<1||n.ToInt64()>12)return new string[0];
   var list=new List<string>();for(int i=0;i<n.ToInt32();i++){IntPtr r;b.Clear();if(SendMessageTimeout((IntPtr)w.H,0x189,(IntPtr)i,b,2,100,out r)==IntPtr.Zero||r.ToInt64()<0)return new string[0];list.Add(b.ToString());}return list.ToArray();
 }
}
'@
$app=$null;$book=$null;$owner=0;$handle=0
try {
    $prior=@(Get-Process Excel -ErrorAction SilentlyContinue|ForEach-Object Id)
    $app=New-Object -ComObject Excel.Application
    [uint32]$id=0;$handle=[long]$app.Hwnd
    [void][ValidationWindows]::GetWindowThreadProcessId([IntPtr]$handle,[ref]$id)
    if(!$id -or $prior -contains [int]$id){throw 'Неверный владелец Excel.'}
    $owner=[int]$id;$start=(Get-Process -Id $owner).StartTime.ToUniversalTime().Ticks
    $result.PID=$owner;$result.StartTicks=[string]$start
    $app.Visible=$true;$app.DisplayAlerts=$false;$app.EnableEvents=$false;$app.AutomationSecurity=3
    $book=$app.Workbooks.Open($bookPath,0,$true);$config=$book.Worksheets.Item('Config');$config.Activate()
    $app.WindowState=-4137;$book.Windows.Item(1).Activate()
    [ValidationWindows]::Restore($id);Start-Sleep -Milliseconds 400
    foreach($row in @(158,161)){
        $options=if($row -eq 158){@('Yes','No')}else{@('User','Auto')}
        $cell=$config.Cells.Item($row,2);$saved=[string]$cell.Value2
        $entry=[ordered]@{Row=$row;Saved=$saved;Api=@();MenuSelections=@()}
        $result.Rows+=,$entry
        try {
            foreach($choice in @($options)+@(($options -join ','),($options -join ';'),'__unexpected__')){
                $cell.Value2=$choice
                $accepted=[bool]$cell.Validation.Value
                $entry.Api+=,[ordered]@{Value=$choice;Accepted=$accepted}
                if($accepted -ne ($choice -cin $options)){throw "Нативная проверка не совпала для $choice."}
            }
            $cell.Value2=$saved;$app.Goto($cell,$true);$app.ActiveWindow.Zoom=100
            Start-Sleep -Milliseconds 250
            foreach($option in $options){
                # Начинаем с противоположного пункта для доказательного изменения выбора.
                $cell.Value2=@($options|Where-Object {$_ -cne $option})[0]
                $app.Goto($cell,$false);Start-Sleep -Milliseconds 150
                $before=@([ValidationWindows]::Windows($id))
                $pane=$app.ActiveWindow
                $x=$pane.PointsToScreenPixelsX([int]($cell.Left+$cell.Width))+7
                $y=$pane.PointsToScreenPixelsY([int]($cell.Top+$cell.Height/2))
                $result.Events+=,[ordered]@{SheetWindows=@($before|Where-Object {$_.C -in @('EXCEL7','XLMAIN')}|Select-Object H,C,X,Y,R,B);X=$x;Y=$y;CellLeft=$cell.Left;CellTop=$cell.Top;Width=$cell.Width;CellAddress=$app.ActiveCell.Address();View=$pane.VisibleRange.Address()}
                $sheet=@($before|Where-Object {$_.C -eq 'EXCEL7'})|Select-Object -First 1
                # Сверяем адрес под точкой через сам Excel. Заголовки и масштаб дисплея
                # меняют смещения относительно рабочей области окна.
                $found=$false
                for($sy=$sheet.Y+5;$sy -lt $sheet.Y+105 -and !$found;$sy+=5){
                    for($sx=$sheet.X+25;$sx -lt $sheet.X+290;$sx+=9){
                        try{$hit=$pane.RangeFromPoint($sx,$sy);$address=$hit.Address()}catch{continue}
                        if($address -cne $cell.Address()){continue}
                        $found=$true;$y=$sy+3
                        while($sx -lt $sheet.R){try{$address=$pane.RangeFromPoint($sx,$y).Address()}catch{break};if($address -cne $cell.Address()){break};$sx++}
                        $x=$sx+6;break
                    }
                }
                if(!$found){throw 'Excel не сопоставил целевую ячейку с видимой точкой листа.'}
                if(!$sheet){throw "Граница ячейки вне окна Excel: $x,$y"}
                $keyboardTarget=[ValidationWindows]::Focus($handle)
                if(!$keyboardTarget){$keyboardTarget=$sheet.H}
                [ValidationWindows]::OpenMenu($keyboardTarget,$id)
                Start-Sleep -Milliseconds 350
                $new=@([ValidationWindows]::Windows($id)|Where-Object {$_.H -notin $before.H})
                $result.Events+=,[ordered]@{Row=$row;X=$x;Y=$y;New=@($new|Select-Object H,C,X,Y,R,B);Focus=[ValidationWindows]::Focus($handle)}
                SaveReport
                $menu=$null;$labels=@()
                foreach($window in $new){
                    $names=@([ValidationWindows]::Items($window))
                    if(($names -join '|') -ceq ($options -join '|')){$menu=$window;$labels=$names;break}
                }
                if(!$menu){
                    $menu=@($new|Where-Object {$_.C -ceq 'EXCEL:'})|Select-Object -First 1
                    if($menu){
                        $bmp=New-Object Drawing.Bitmap ($menu.R-$menu.X),($menu.B-$menu.Y)
                        $graphics=[Drawing.Graphics]::FromImage($bmp);$dc=$graphics.GetHdc()
                        try{[void][ValidationWindows]::PrintWindow([IntPtr]$menu.H,$dc,2)}finally{$graphics.ReleaseHdc($dc);$graphics.Dispose()}
                        $bmp.Save((Join-Path $root ("Native\Dropdowns${Trial}_${row}_${option}.png")));$bmp.Dispose()
                        $uia=[Windows.Automation.AutomationElement]::FromHandle([IntPtr]$menu.H)
                        $desc=$uia.FindAll([Windows.Automation.TreeScope]::Descendants,[Windows.Automation.Condition]::TrueCondition)
                        $labels=@($desc|ForEach-Object {$_.Current.Name}|Where-Object {$_})
                    }
                }
                if(!$menu){
                    $ownWindow=@($before|Where-Object {$_.C -eq 'XLMAIN'})[0]
                    $bmp=New-Object Drawing.Bitmap ($ownWindow.R-$ownWindow.X),($ownWindow.B-$ownWindow.Y)
                    $graphics=[Drawing.Graphics]::FromImage($bmp);$dc=$graphics.GetHdc()
                    try{[void][ValidationWindows]::PrintWindow([IntPtr]$ownWindow.H,$dc,2)}finally{$graphics.ReleaseHdc($dc);$graphics.Dispose()}
                    $bmp.Save((Join-Path $root ('Native\Dropdowns'+$Trial+'.png')));$bmp.Dispose()
                    throw 'Раскрытый нативный список отдельных элементов не прочитан.'
                }
                $index=[array]::IndexOf($options,$option)
                $focus=[ValidationWindows]::Focus($handle)
                $arrow=if($index -eq 0){38}else{40}
                $highlight=$false
                for($attempt=0;$attempt -lt 3 -and !$highlight;$attempt++){
                    [ValidationWindows]::Key($focus,$id,$arrow);Start-Sleep -Milliseconds 230
                    $bmp=New-Object Drawing.Bitmap ($menu.R-$menu.X),($menu.B-$menu.Y)
                    $graphics=[Drawing.Graphics]::FromImage($bmp);$dc=$graphics.GetHdc()
                    try{[void][ValidationWindows]::PrintWindow([IntPtr]$menu.H,$dc,2)}finally{$graphics.ReleaseHdc($dc);$graphics.Dispose()}
                    $pixel=$bmp.GetPixel($bmp.Width-8,[int]($bmp.Height*($index+0.5)/2));$bmp.Dispose()
                    $highlight=$pixel.B -gt $pixel.R+40
                }
                if(!$highlight){throw 'Ожидаемая строка раскрытого меню не выделена.'}
                [ValidationWindows]::Key($focus,$id,13)
                Start-Sleep -Milliseconds 450
                $read=[string]$cell.Value2
                $entry.MenuSelections+=,[ordered]@{AccessibleItems=$labels;PopupClass=$menu.C;Selected=$option;ReadBack=$read;Validation=[bool]$cell.Validation.Value}
                if($read -cne $option -or !$cell.Validation.Value){throw 'Выбранное значение не принято.'}
            }
        } finally {
            $focus=[ValidationWindows]::Focus($handle)
            if($focus){[ValidationWindows]::Key($focus,$id,27);Start-Sleep -Milliseconds 120}
            $cell.Value2=$saved;$entry.Restored=([string]$cell.Value2 -ceq $saved)
        }
    }
    $result.Passed=$true
} catch {
    $result.Error=$_.Exception.Message
} finally {
    if($book){$book.Close($false)}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    if($owner){$proc=Get-Process -Id $owner -ErrorAction SilentlyContinue
        if($proc -and $proc.ProcessName -eq 'EXCEL' -and $proc.StartTime.ToUniversalTime().Ticks -eq $start){
            if(!$proc.WaitForExit(3500)){Stop-Process -Id $owner -Force;$proc.WaitForExit(5000)|Out-Null}
        }
        $result.OwnerAbsent=!(Get-Process -Id $owner -ErrorAction SilentlyContinue)
    }
    $result.BookUnchanged=((Get-FileHash $bookPath).Hash -ceq $beforeHash);SaveReport
}
if(!$result.Passed){throw $result.Error}
