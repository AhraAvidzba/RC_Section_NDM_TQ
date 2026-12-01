"""Проверяет сохранённые результаты, выпускает частную книгу и испытывает вывод в отдельные чертежи."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import re
import runpy
import shutil
import struct
import subprocess
import time
import zipfile
import xml.etree.ElementTree as ET

here=Path(__file__).resolve().parent
h=runpy.run_path(str(here/'TestUserNMTQ1941.py'))
lab,repo,name,gate,sha=[h[x] for x in ('lab','repo','name','gate','sha')]
trial=lab/'Trial07';ready=lab/'Ready';native=lab/'Native'
par=runpy.run_path(str(repo/'tools/diagnostics/Test-CoupledSettingsParity.py'))

def verify():
    rec=json.loads((trial/'Reopened.json').read_bytes());book=trial/name
    data,n,_,_=par['TestReadBook'](book);cells=data['Results'];config=data['Config']
    read=lambda tab,k:tab[k][1]
    cell=lambda k:read(cells,k)
    assert rec['ReadOnly'] and rec['SavedSHA']==sha(book) and rec['Protection']==[False]*4
    assert all(cell(k)=='OK' for k in ('D13','F13','G13'))
    assert 'Первый пик' in cell('C13') and '5.30%' in cell('C13') and 'порог 5%' in cell('C13')
    assert 'Первый максимум' in cell('AI49') and cell('AJ49')=='λ*All6' and cell('AK49')=='CoupledDeformationControl'
    assert all(config[f'{k}71'] for k in 'HIJKLMOPQ')
    assert not any('H'+str(i) in config for i in range(72,101))
    load=json.loads((trial/'Input.json').read_bytes())['internal_loads']
    scale=(9806.65,9806650,9806650,9806650,9806.65,9806.65)
    for k,target,factor in zip(('I71','J71','K71','O71','P71','Q71'),load,scale):
        assert abs(float(read(config,k))*factor-target)<1e-6
    lam=float(cell('AL49'))
    ref_file=gate/'NMTQFirstPeak/Native/MainCapacity.bin'
    if not ref_file.is_file():
        ref_file=h['scratch']/'Gate1941ASDSpatialPeakCold_20261201/NMTQFirstPeak/Native/MainCapacity.bin'
    raw=ref_file.read_bytes()
    assert raw[:16]==b'NDMMAINCAP000001'
    ref=struct.unpack_from('<10d',raw,20)[5]
    assert abs(ref-lam)<1e-9 and float(cell('R13'))==lam
    peak=[float(cell(c+'49')) for c in ('AM','AN','AO','AP','AQ','AR')]
    for x,target,factor in zip(peak,load,scale):assert abs(x*factor-lam*target)<2e-6
    assert all(abs(float(cell('V'+str(254+i)))*scale[3+i]-load[3+i])<1e-8 for i in range(3))
    for i in range(157,257):
        assert cell('C'+str(i))=='Concrete' and float(cell('F'+str(i)))==.0015
    coords=lambda i:(float(cell('D'+str(i)))-150,float(cell('E'+str(i)))-250)
    assert {coords(i) for i in range(157,257)}=={(x,y) for x in range(-135,136,30) for y in range(-225,226,50)}
    for (x,y),(u,v) in zip(sorted(coords(i) for i in range(257,261)),sorted((x,y) for x in (-102,102) for y in (-202,202))):
        assert max(abs(x-u),abs(y-v))<1e-10
    for i in range(257,261):
        assert abs(float(cell('F'+str(i)))*1e6-314.1592653589793)<1e-10
        assert json.loads(cell('P'+str(i)))['SteelClass']=='Rebar'
    for coord,formula in zip(('J136','K136','L136','M136','N136'),('$J$21','$J$19','$I$19','$J$22','$I$22')):
        assert config[coord][:2]==('formula',formula)
    assert rec['SpatialRows']==208 and rec['MaxAbsWarp']>0 and rec['SelectedQuantity']=='Warping'
    assert 'spatial anchor=12' in cell('V398') and 'spatial' in cell('V398')
    raw_report=(trial/'RC_Section_NDM_execution_report.txt').read_bytes()
    report=raw_report.decode('utf-16' if raw_report.startswith(b'\xff\xfe') else 'utf-8-sig')
    assert 'фактически силовых точек 225' in report and 'Первый пик' in report
    if '1946' in lab.name:
        code=json.loads((gate/'SourceProof.json').read_bytes())
        assert code['trial07_compiled_strength_matches'] and code['saved_book_sha256']==sha(h['source'])
        previous=h['scratch']/'UserDemo1941_NMTQ_20261201/Ready'/name
        tables=runpy.run_path(str(repo/'tools/diagnostics/Check-UserNMTDemoFields.py'))['TestReadDemoTables']
        fields=lambda t:[v[1:] for v in t['rngNDMCoupledFields']['rows']]
        old,new=tables(previous),tables(book)
        old_rows,new_rows=fields(old),fields(new);assert len(old_rows)==len(new_rows)==208
        # Normalize the three textual IDs separately; all stored numerical fields enter as IEEE binary64.
        def exact_rows(rows):
            return b''.join(json.dumps(row[:4],ensure_ascii=False,separators=(',',':')).encode('utf-8')+b'\0'+struct.pack('<5d',*map(float,row[4:])) for row in rows)
        orig,actual=exact_rows(old_rows),exact_rows(new_rows)
        code['saved_208_rows_excluding_run_id']={'previous':hashlib.sha256(orig).hexdigest(),'actual':hashlib.sha256(actual).hexdigest(),'identical':orig==actual}
    else:
        code=json.loads((trial/'CodeChange.json').read_bytes());assert code['Compiled']
    assert sha(h['source'])==h['plan']()['source_sha256']
    result=dict(source_workbook_sha=h['plan']()['source_sha256'],saved_workbook_sha256=sha(book),button=json.loads((trial/'Click.json').read_bytes()),
        native_button_seconds=rec['ButtonSeconds'],own_process_read_only_reopen=True,geometry={'concrete_cells':100,'cell_area_mm2':1500,'size_mm':[300,500],'mesh_step_mm':[30,50],
        'coordinate_shift_from_workbook_origin_to_cold_fixture':[-150,-250],'bars_relative_to_centroid_mm':[list(v) for v in sorted(coords(i) for i in range(257,261))],
        'bar_area_mm2':314.1592653589793,'longitudinal_steel':'Rebar alias defined by A400 E, tensile/compressive yield and limit formulas','hoop':'A240 Ø8 every 150 mm, cover 30 mm'},
        config={'path':'λ*All6','force_points':225,'boundary_target':64,'first_peak_drop_percent':5,'as_saved':'Yes','force_unit':'tf','moment_unit':'tf*m','positive_N':'Tension'},
        internal_loads=load,summary_status={k:cell(k) for k in ('D13','F13','G13')},summary_comment={'C13':cell('C13')},criterion={'AI49':cell('AI49')},
        actual_lambda=lam,fixture_lambda=ref,fixture_path=str(ref_file),peak_loads_reported_user_units=peak,peak_cells='AM49:AR49',input_spatial_cells='V254:V256',
        confirmed_drop_percent=float(re.search(r'фактический спад lambda, %: ([\d.,]+)',cell('V398'))[1].replace(',','.')),
        peak_state_scope='FirstPeak 5%, selected LoadPath and this rectangle; no conclusion on full material exhaustion.',
        field_rows=rec['SpatialRows'],maximum_absolute_warp_mm=rec['MaxAbsWarp'],default_state=rec['SelectedState'],CAD_button_binding=rec['CADButtons'],
        protection=rec['Protection'],code_change=code)
    return result

def release():
    result=verify()
    ready.mkdir();native.mkdir()
    for f in (name,'RC_Section_NDM_execution_report.txt'):
        shutil.copyfile(trial/f,ready/f)
    assert sha(ready/name)==result['saved_workbook_sha256']
    result['path']=str(ready/name);h['dump'](native/'Workbook.json',result)
    (ready/'Как проверить.txt').write_text('Откройте книгу в настольном Excel с разрешёнными макросами. На листе «Расчет» нажмите кнопку расчёта. Исходное сочетание задаётся в Config!H71:Q71, размеры и арматура — на листе «Сечения». Для сохранённого примера на Results ячейка C13 поясняет причину завершения; AL49 показывает множитель первого пика; AM49:AR49 содержат шесть усилий на пике в тс и тс·м. Критерий записан в AI49. В профиле PR1 на Config выбраны StrengthState и Warping. Для просмотра поля в вершине выберите CapacityState в Config!J64. Депланация — продольное перемещение в мм; высота твёрдых тел в CAD масштабируется для наглядности.\n',encoding='utf-8-sig')
    print(result['actual_lambda'],result['summary_comment'])

def cad_script(retry=False):
    old=(repo/'tools/diagnostics/Test-UserNMTDemo.ps1').read_text('utf-8-sig')
    helpers=old[old.index('function Invoke-DemoCAD'):old.index('$writer=')]
    body=old[old.index('    $acad=New-Object'):old.index('    if((Get-FileHash')]
    body=body.replace("foreach($quantity in @('Strain','Warping')){","foreach($display in @('StrengthState|Strain','StrengthState|Warping','CapacityState|Warping')){\n        $state,$quantity=$display.Split('|');$configuration.Range('J64').Value2=$state")
    body=body.replace("'CAD\\NMT_'+$quantity","'CAD\\NMTQ_'+$state+'_'+$quantity")
    body=body.replace('@{Quantity=$quantity;', '@{State=$state;Quantity=$quantity;')
    if retry:
        body=body.replace('$cadHandle=Invoke-DemoCAD {$acad.HWND}', r"""
    $previousCAD|ConvertTo-Json|Set-Content 'Native/ProtectedCAD.json' -Encoding UTF8
    for($i=0;$i -lt 100;$i++){
        $cadHandle=Invoke-DemoCAD {$acad.HWND}
        if([long]$cadHandle -gt 0){[uint32]$cadOwner=0;[void][DemoOfficeOwner]::GetWindowThreadProcessId([IntPtr][long]$cadHandle,[ref]$cadOwner);if($cadOwner){break}}
        Start-Sleep -Milliseconds 250
    }
    @{HWND=[long]$cadHandle;PID=$cadOwner;Prior=$previousCAD}|ConvertTo-Json -Depth 3|Set-Content 'Native/CADDiscovery.json' -Encoding UTF8
""")
    body=body.replace('$solids=0;$regions=0;', '$bounds=@();$solids=0;$regions=0;')
    body=body.replace('$minimumZ=[Math]::Min', '$bounds+=,[ordered]@{X=([double]$low[0]+[double]$high[0])/2;Y=([double]$low[1]+[double]$high[1])/2;ZMin=[double]$low[2];ZMax=[double]$high[2]};$minimumZ=[Math]::Min')
    body=body.replace('$records+=,[ordered]@{', "$bounds|ConvertTo-Json -Depth 3|Set-Content (Join-Path $resolved ('Native/'+$state+'_'+$quantity+'_SolidBounds.json')) -Encoding UTF8\n        $records+=,[ordered]@{")
    end=old[old.index('}finally{'):]
    prefix=r"""
$ErrorActionPreference='Stop'
$resolved='D:\CodexScratch\RC_Section_NDM_TQ\UserDemo1941_NMTQ_20261201'
Set-Location -LiteralPath $resolved
$dir=Join-Path $resolved 'CAD'
if(Test-Path $dir){throw 'Fresh CAD proof directory required'}
[void][IO.Directory]::CreateDirectory($dir)
$source=Join-Path $resolved 'Ready\RC_Section_NDM_NMTQ_Demo.xlsm'
$srcHash=(Get-FileHash $source).Hash
$excel=$null;$book=$null;$acad=$null;$originalDocument=$null;$ownDocuments=@();$records=@();$ownedId=0;$ownedTicks=0;$ownedCADId=0;$ownedCADTicks=0
$previousExcel=@(Get-Process Excel -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
$previousCAD=@(Get-Process acad -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public class DemoOfficeOwner{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
function Reserve{$m=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory;if($m.AvailableMBytes -lt 7012 -or ($m.CommitLimit-$m.CommittedBytes)/1GB -lt 9.5){throw 'Insufficient RAM/commit reserve'}}
"""
    setup=r"""
try{
    Reserve
    $excel=New-Object -ComObject Excel.Application
    [uint32]$id=0;[void][DemoOfficeOwner]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$id)
    if(!$id -or $id -in $previousExcel){throw 'Private Excel required'}
    $ownedId=[int]$id;$ownedTicks=(Get-Process -Id $id).StartTime.ToUniversalTime().Ticks
    @{PID=$ownedId;StartTicksUTC=[string]$ownedTicks}|ConvertTo-Json|Set-Content 'Native/CADExcelOwner.json' -Encoding UTF8
    $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=1
    $book=$excel.Workbooks.Open($source,0,$true)
    if(!$book.ReadOnly){throw 'Read-only delivered workbook required'}
    $configuration=$book.Worksheets.Item('Config')
    $timer=[Diagnostics.Stopwatch]::StartNew()
    Reserve
"""
    finish=r"""
    if((Get-FileHash $source).Hash -cne $srcHash){throw 'Delivered workbook changed'}
    $records|ConvertTo-Json -Depth 5|Set-Content 'Native/CADAcceptance.json' -Encoding UTF8
}catch{
    @{Message=$_.Exception.Message;Position=$_.InvocationInfo.PositionMessage}|ConvertTo-Json|Set-Content 'Native/CADFailure.json' -Encoding UTF8
    throw
"""
    script=(prefix+helpers+setup+body+finish+end).replace('UserDemo1941_NMTQ_20261201',lab.name)
    if retry:
        script=script.replace("'Native/","'Native/CAD02/").replace("'Native\\","'Native\\CAD02\\").replace("'CAD'","'CAD02'").replace("'CAD\\NMTQ_","'CAD02\\NMTQ_")
    return script

def cad(retry=False):
    assert sha(ready/name)==json.loads((native/'Workbook.json').read_bytes())['saved_workbook_sha256']
    evidence=native
    if retry:evidence=native/'CAD02';evidence.mkdir()
    script=evidence/'TestCAD.ps1';script.write_text(cad_script(retry),encoding='utf-8-sig')
    ps=Path(os.environ['SystemRoot'])/'System32/WindowsPowerShell/v1.0/powershell.exe';env=dict(os.environ,PSModulePath=str(ps.parent/'Modules'))
    with (evidence/'CADConsole.txt').open('xb') as log:
        p=subprocess.Popen([str(ps),'-NoProfile','-ExecutionPolicy','Bypass','-File',str(script)],env=env,stdout=log,stderr=subprocess.STDOUT,creationflags=subprocess.CREATE_NO_WINDOW)
        try:p.wait(timeout=180)
        finally:
            if p.poll() is None:p.kill();p.wait()
            for fn,exe in [('CADExcelOwner.json','excel'),('SavedDemoCADIdentity.json','acad')]:
                fp=evidence/fn
                if not fp.exists():continue
                ident=json.loads(fp.read_bytes());pid=ident['PID'];ticks=ident['StartTicksUTC']
                for _ in range(25):
                    if not h['identity'](pid,ticks):break
                    time.sleep(.2)
                if h['identity'](pid,ticks):
                    subprocess.run([str(ps),'-NoProfile','-Command', f"$p=Get-Process -Id {int(pid)} -ErrorAction SilentlyContinue; if($p -and $p.ProcessName -ieq '{exe}' -and $p.StartTime.ToUniversalTime().Ticks -eq {int(ticks)}){{$p.Kill();$p.WaitForExit(5000)|Out-Null}};exit 0"],env=env,check=True,creationflags=subprocess.CREATE_NO_WINDOW)
                assert not h['identity'](pid,ticks)
                h['dump'](evidence/(fp.stem+'Closure.json'),dict(**ident,absent=True))
    if p.returncode:raise SystemExit(p.returncode)

def audit_cad():
    evidence=native/'CAD02' if (native/'CAD02/CADAcceptance.json').exists() else native
    cases=json.loads((evidence/'CADAcceptance.json').read_bytes())
    assert len(cases)==3
    data,*_=par['TestReadBook'](ready/name);r=data['Results'];read=lambda c,i:r[c+str(i)][1]
    points={read('B',i):(float(read('D',i)),float(read('E',i))) for i in range(157,261)}
    for case in cases:
        dwg=Path(case['Drawing'])
        assert dwg.is_file() and dwg.read_bytes().startswith(b'AC10')
        case['dwg_sha256']=sha(dwg)
        assert case['Solids']==104 and case['Regions']>=104 and case['ZMin']<0<case['ZMax']
        if case['Quantity']!='Warping':continue
        bounds=json.loads((evidence/(case['State']+'_Warping_SolidBounds.json')).read_bytes())
        assert len(bounds)==104
        fields={points[read('EA',i)]:float(read('EF',i)) for i in range(157,365) if read('DZ',i)==case['State']}
        assert len(fields)==104
        maximum=max(map(abs,fields.values()))
        shift=[(max(b[k] for b in bounds)+min(b[k] for b in bounds))/2-c for k,c in [('X',150),('Y',250)]]
        deltas=[]
        for b in bounds:
            x,y=b['X']-shift[0],b['Y']-shift[1]
            close=[p for p in fields if abs(x-p[0])<1e-4 and abs(y-p[1])<1e-4]
            assert len(close)==1,(x,y,shift)
            actual=max((b['ZMin'],b['ZMax']),key=abs)
            deltas.append(abs(actual-175*fields.pop(close[0])/maximum))
        assert not fields and max(deltas)<.002,(max(deltas),case['State'])
        case.update(all_104_signed_heights_match=True,expected_height='175 mm * w / max(abs(w)) for displayed state',max_height_error_mm=max(deltas),max_abs_physical_w_mm=maximum)
    result=json.loads((native/'Workbook.json').read_bytes());result['cad']=cases
    version=lab.name[8:12]
    h['dump'](repo/('docs/reports/Coupled6DUserDemo'+version+'NMTQ_2026-12-01.json'),result)
    print([(c['State'],c['Quantity'],c['Solids']) for c in cases])

def project_package():
    version=lab.name[8:12]
    archived=repo/'docs/regression/Coupled6D'/('UserDemo_NMTQ_20261201' if version=='1941' else 'UserDemo_NMTQ_1946_20261201')
    assert archived.parent.resolve().is_relative_to(h['scratch']/'WorkspaceData_20261119/Regression')
    proof=repo/('docs/reports/Coupled6DUserDemo'+version+'NMTQ_2026-12-01.json')
    report=json.loads(proof.read_bytes())
    assert sha(ready/name)==report['saved_workbook_sha256']
    archived.mkdir();(archived/'CAD').mkdir()
    files=[(ready/name,archived/name),(trial/'Reopened.json',archived/'ExcelReopened.json'),
           (proof,archived/'Verification.json'),(ready/'Как проверить.txt',archived/'Как проверить.txt')]
    for data in report['cad']:
        origin=Path(data['Drawing']);assert sha(origin)==data['dwg_sha256'];files.append((origin,archived/'CAD'/origin.name))
    for origin,target in files:
        shutil.copyfile(origin,target);assert sha(target)==sha(origin)
    (archived/'SHA256.txt').write_text(sha(archived/name)+'  '+name+'\n',encoding='ascii')
    if version=='1946':
        reproduction=archived/'Reproduce';reproduction.mkdir()
        for fname in ('TestUserNMTQ1941.py','TestUserNMTQ1941.ps1','TestDeliverNMTQ1941.py'):
            shutil.copyfile(here/fname,reproduction/fname)
        shutil.copyfile(native/'CAD02/TestCAD.ps1',reproduction/'Executed-Gate1946CAD.ps1')
        (reproduction/'README.txt').write_text(
            'Для повторения в чистом каталоге запустите приложенные три Test*.py/ps1 из tmp/material-consistency в корне проекта. '
            'Используйте Windows Python с NumPy и openpyxl для независимого чтения XML и Windows PowerShell 5.1 с Excel и AutoCAD 2023. '
            'Необходимы проектные tools/diagnostics/Test-CoupledSettingsParity.py, Check-UserNMTDemoFields.py и Test-UserNMTDemo.ps1. '
            'Начальные книги — Gate1946ASDValidatedPeak_20261201/docs/regression/Diagnostic.xlsm и UserDemo1881_NMT_20261130/Ready; '
            'контрольные таблицы и холодный пакет берутся из каталогов Gate1941 и Gate1946 на D:/CodexScratch/RC_Section_NDM_TQ. '
            'Побитовое сравнение полей с первой выдачей требует UserDemo1941_NMTQ_20261201/Ready.\n\n'
            'python -B TestUserNMTQ1941.py --run Trial01 --gate 1946\n'
            'python -B TestDeliverNMTQ1941.py verify --gate 1946\n'
            'python -B TestDeliverNMTQ1941.py release --gate 1946\n'
            'python -B TestDeliverNMTQ1941.py cad_retry --gate 1946\n'
            'python -B TestDeliverNMTQ1941.py audit_cad --gate 1946\n'
            'python -B TestDeliverNMTQ1941.py project --gate 1946\n\n'
            'Для нового опыта нужен отдельный свободный каталог выдачи: процедуры защищают ранее полученные файлы от перезаписи. '
            'Executed-Gate1946CAD.ps1 — точный сценарий, созданный и вызванный процедурой cad_retry.\n',encoding='utf-8-sig')

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('action',choices=['verify','release','cad','cad_retry','audit_cad','project']);p.add_argument('--gate',choices=['1941','1946'],default='1941');args=p.parse_args()
    if args.gate=='1946':
        gate=h['scratch']/'Gate1946ASDValidatedPeak_20261201';lab=h['scratch']/'UserDemo1946_NMTQ_20261201';trial=lab/'Trial01';ready=lab/'Ready';native=lab/'Native'
        h['source']=gate/'docs/regression/Diagnostic.xlsm';h['plan'].__globals__.update(gate=gate,source=h['source'])
    if args.action=='verify':print(verify()['actual_lambda'])
    elif args.action=='release':release()
    elif args.action=='cad':cad()
    elif args.action=='cad_retry':cad(True)
    elif args.action=='project':project_package()
    else:audit_cad()
