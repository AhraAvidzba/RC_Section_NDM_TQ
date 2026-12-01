"""Подготавливает одну демонстрацию в изолированной копии Gate1941 и наблюдает только её Excel."""
import argparse
import ctypes
import hashlib
import json
import os
from pathlib import Path
import runpy
import shutil
import struct
import subprocess
import time

here=Path(__file__).resolve().parent
repo=here.parents[1]
scratch=Path('D:/CodexScratch/RC_Section_NDM_TQ')
gate=scratch/'Gate1941ASDSpatialPeakCold_20261201'
lab=scratch/'UserDemo1941_NMTQ_20261201'
prior=scratch/'UserDemo1881_NMT_20261130/Ready/RC_Section_NDM_NMT_Demo.xlsm'
source=gate/'docs/regression/Diagnostic.xlsm'
name='RC_Section_NDM_NMTQ_Demo.xlsm'

def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()

def dump(path,value):
    path.write_text(json.dumps(value,ensure_ascii=False,indent=2),encoding='utf-8-sig')

def plan():
    assert sha(source)==json.loads((gate/'SourceProof.json').read_bytes())['saved_book_sha256']
    raw=(gate/'NMTQFirstPeak/Input/CapacityLoad.bin').read_bytes()
    n,*loads,path=struct.unpack('<i6di',raw)
    assert n==6 and path==7
    settings=struct.unpack('<i4d',(gate/'NMTQFirstPeak/Input/CapacitySettings.bin').read_bytes())[1:]
    read=runpy.run_path(str(repo/'tools/diagnostics/Test-CoupledSettingsParity.py'))['TestReadBook']
    a,names,_,_=read(source)
    b,_,_,_=read(prior)
    selected={'Config':{},'Сечения':{}}
    for sh,cells in selected.items():
        for key,val in b[sh].items():
            r=int(key.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ')); col=key.rstrip('0123456789')
            valid=(sh=='Сечения' and r in {*range(33,39),*range(45,53),*range(58,66),71} and col in 'BCDEFGH') or (sh=='Config' and (col=='B' or col in 'HIJKLMN' and r in {19,21,22,27,30,*range(39,68),*range(122,137)}) and r<163)
            if valid and a[sh].get(key)!=val: cells[key]=list(val[:2])
    c=selected['Config']
    def put(cell,value):
        c[cell]=['text' if isinstance(value,str) else 'n',value]
    for cell,val in {'B32':30,'B33':50,'B54':settings[1],'B56':settings[0],'B57':settings[2],'B50':settings[3],
                     'B158':'Yes','B159':5,'B160':2,'B161':'User','B162':225,'B157':64,'B6':'Yes',
                     'J39':'Пример NMTQ / ASD','J40':'НДС и первый пик при совместном действии шести усилий.',
                     'H71':'1','L71':'PR1','M71':'λ*All6','N71':'N = −500 кН, Mx = −50, My = +15, T = +5 кН·м, Qx = +100, Qy = −80 кН.'}.items():put(cell,val)
    assert [a['Config'][x][1] for x in ('I6','I7','I13','I14','I15')]==['tf','tf*m','Tension','+Y tension','+X tension']
    for cell,val,scale in zip(('I71','J71','K71','O71','P71','Q71'),loads,(9806.65,9806650,9806650,9806650,9806.65,9806.65)):put(cell,val/scale)
    return dict(cells=selected,source=str(source),source_sha256=sha(source),demo_source=str(prior),demo_sha256=sha(prior),internal_loads=loads)

def identity(pid,ticks):
    kernel=ctypes.windll.kernel32
    kernel.OpenProcess.restype=ctypes.c_void_p
    handle=kernel.OpenProcess(0x1000,False,pid)
    if not handle:return False
    times=[ctypes.c_ulonglong() for _ in range(4)]
    try:
        code=ctypes.c_ulong()
        active=kernel.GetExitCodeProcess(ctypes.c_void_p(handle),ctypes.byref(code)) and code.value==259
        ok=kernel.GetProcessTimes(ctypes.c_void_p(handle),*[ctypes.byref(x) for x in times])
        return bool(active and ok and times[0].value+504911232000000000==int(ticks))
    finally:kernel.CloseHandle(ctypes.c_void_p(handle))

def run(trial):
    data=plan()
    lab.mkdir(exist_ok=True)
    folder=lab/trial;folder.mkdir()
    existing=lab/'Trial05'
    prepared=int(trial[5:])>=7
    origin=existing/name if prepared else source
    if prepared:
        assert sha(origin)==json.loads((existing/'Reopened.json').read_bytes())['SavedSHA']
        shutil.copyfile(existing/'Geometry.txt',folder/'Geometry.txt')
    data.update(working_source=str(origin),working_source_sha=sha(origin),prepared=prepared)
    inp=folder/'Input.json';dump(inp,data)
    shutil.copyfile(origin,folder/name)
    assert sha(folder/name)==data['working_source_sha']
    ps=Path(os.environ['SystemRoot'])/'System32/WindowsPowerShell/v1.0/powershell.exe'
    with (folder/'Console.log').open('xb') as log:
        env=dict(os.environ,PSModulePath=str(ps.parent/'Modules'))
        proc=subprocess.Popen([str(ps),'-NoProfile','-ExecutionPolicy','Bypass','-File',str(here/'TestUserNMTQ1941.ps1'),str(folder)],env=env,stdout=log,stderr=subprocess.STDOUT,creationflags=subprocess.CREATE_NO_WINDOW)
        t=time.monotonic(); clicked=None; ident=None
        try:
            while proc.poll() is None:
                marker=folder/'Owner.json'
                if marker.exists() and not ident:
                    try: ident=json.loads(marker.read_bytes())
                    except ValueError:pass
                if clicked is None and (folder/'Click.json').exists():clicked=time.monotonic()
                max_prep=150 if '1946' in lab.name else 90
                if (clicked is None and time.monotonic()-t>max_prep) or (clicked and time.monotonic()-clicked>175):
                    raise TimeoutError('Watchdog for preparation or complete button-to-file verification')
                time.sleep(.3)
        finally:
            if proc.poll() is None:proc.kill()
            proc.wait()
            if ident:
                for _ in range(40):
                    if not identity(ident['PID'],ident['Ticks']):break
                    time.sleep(.25)
                if identity(ident['PID'],ident['Ticks']):
                    subprocess.run([str(ps),'-NoProfile','-Command',f"$p=Get-Process -Id {int(ident['PID'])} -ErrorAction SilentlyContinue; if($p -and $p.ProcessName -ieq 'excel' -and $p.StartTime.ToUniversalTime().Ticks -eq {int(ident['Ticks'])}){{$p.Kill(); $p.WaitForExit(5000) | Out-Null}};exit 0"],check=True,env=env,creationflags=subprocess.CREATE_NO_WINDOW)
                assert not identity(ident['PID'],ident['Ticks'])
                dump(folder/'Closure.json',dict(**ident,absent=True))
    print((folder/'Console.log').read_text('cp866',errors='replace')[-2200:].encode('ascii',errors='backslashreplace').decode())
    if proc.returncode:raise SystemExit(proc.returncode)

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--run',choices=[f'Trial{i:02}' for i in range(1,21)]);p.add_argument('--gate',choices=['1941','1946'],default='1941');args=p.parse_args()
    if args.gate=='1946':
        gate=scratch/'Gate1946ASDValidatedPeak_20261201';source=gate/'docs/regression/Diagnostic.xlsm';lab=scratch/'UserDemo1946_NMTQ_20261201'
        assert sha(source)=='EC378595C04E49A3EA57F2516BE9FA8C07B5FE461D06C7458F0B226FEFC616DF'
    if args.run:run(args.run)
    else:print(json.dumps(plan()['internal_loads']))
