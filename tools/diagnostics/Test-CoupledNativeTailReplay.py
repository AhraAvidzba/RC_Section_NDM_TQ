"""ДЛЯ ТЕСТОВ. Проверяет постпиковое продолжение VBA из ранее проверенных полей этой же книги."""
import json
import re
import struct
import sys
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED

import numpy as np


HERE=Path(__file__).resolve().parent
driver=run_path(str(HERE/'Test-NativeGuidedBranchCandidate.py'))
replay=run_path(str(HERE/'Test-CoupledH30NativeReplay.py'))
reports=driver['repo']/'docs/reports'
lab=driver['scratch']/'NativeGuidedFull1946_20261201_R15'
case=lab/'TailFrom52'
native=case/'Native'
read=driver['packets']['TestReadPacket']
digest=driver['sha']
parent=reports/'Coupled6DColdMaterialPacing_2026-12-01.json'


def inputs():
    """Читает только историю до 52-го принятого поля и его счетчики из проверенного архива."""
    data=json.loads(parent.read_bytes())
    assert digest(parent.with_suffix('.zip'))==data['archive_sha256']
    assert data['accepted']==52 and data['paced_states'][-1]==52
    with ZipFile(parent.with_suffix('.zip')) as archive:
        source={Path(n).name:archive.read(n) for n in archive.namelist() if n.startswith('Cold/Input/')}
        hist=next(n for n in archive.namelist() if '/MainCapacityHistory.bin.Accepted.' in n)
        source['PastAccepted.bin']=archive.read(hist)
        log=archive.read('Cold/Native/MainCapacityHistory.bin.Progress.000051.txt').decode('utf-8-sig')
    step=data['independent_postpeak'][-1]
    line=log.split(f"Число принятых полей 51; проба {step['probe']};",1)[1].split('|',1)[0]
    matches=re.findall(r' reduced \[s=1,[^\]]+?,f=(\d+),j=\d+,code=1\] physical=',line)
    assert len(matches)==1 and 'steelInterior' not in line and 'pace use=' in line
    source['PastStep.bin']=driver['packets']['TestPack'](b'',[[step['probe'],int(matches[0])]])
    return source


def run():
    """Запускает один изолированный опыт со своим временем и проверенной копией книги."""
    source=inputs()
    (case/'Input').mkdir(parents=True)
    native.mkdir()
    for name,value in source.items():
        (case/'Input'/name).write_bytes(value)
    driver['run'](lab,case.name)


def verify():
    """Сверяет весь новый участок по исходным уравнениям и отдельно проверяет возвращённое состояние пика."""
    assert inputs()=={f.name:f.read_bytes() for f in (case/'Input').iterdir()}
    closure=native/'Probe.txt.ProcessClosure.json'
    assert json.loads(closure.read_text('utf-8-sig'))['Passed']
    done=lab/(case.name+'-closure.json')
    assert json.loads(done.read_bytes())['exit_code']==0
    compiled=lab/'docs/regression/CodeUpdate.json'
    build=json.loads(compiled.read_text('utf-8-sig'))
    assert build['Compiled'] and digest(lab/driver['book'])==build['WorkbookSHA256']
    prefix=read(case/'Input/PastAccepted.bin',b'NDMMAINHIST00003')
    first=int(prefix[3][0])
    snapshots=list(native.glob('*.Accepted.0*.bin'))
    hist=max(snapshots,key=lambda f:read(f,b'NDMMAINHIST00003')[3][0])
    packet=read(hist,b'NDMMAINHIST00003')
    for i,(before,after) in enumerate(zip(prefix,packet)):
        if i!=3:
            np.testing.assert_array_equal(before,after)
    count=int(packet[3][0])
    logs={}
    for f in sorted(native.glob('*.Progress.0*.txt')):
        for m in re.finditer(r'Число принятых полей (\d+); проба (\d+); шаг [\d.E+\-]+; lambda ([\d.E+\-]+);',f.read_text('utf-8-sig')):
            idx=int(m[1])
            if first<=idx<count and abs(float(m[3])-packet[4+2*idx][-1])<1.e-10:
                logs.setdefault(idx,f)
    assert set(logs)==set(range(first,count))
    states=replay['verify_accepted_fields'](case,hist.name,first,logs)
    panel=reports/'Coupled6DCold52SteelStepReducedPath03InterpolatedProximity_2026-12-01.json'
    independent=json.loads(panel.read_bytes())
    contract=independent['trajectory']
    assert digest(panel.with_suffix('.npz'))==independent['fields_sha256'].upper()
    assert independent['source_sha256'].upper()==digest(parent.with_suffix('.zip'))
    expected=contract['accepted']+[contract['proximity']['lower_trial']]
    assert len(states)==len(expected)
    max_field=max_lambda=max_use=0.
    with np.load(panel.with_suffix('.npz')) as archive:
        for point,k in zip(states,expected,strict=True):
            idx=point['state']-1
            actual=packet[5+2*idx]
            row=archive[f'{k}_field']
            max_field=max(max_field,max(abs(row[:60]-actual)))
            max_lambda=max(max_lambda,abs(point['load_factor']-row[-1]))
            ref=independent['attempts'][k-1]
            max_use=max(max_use,abs(point['steel_use']-ref['steel_use']),abs(point['concrete_use']-ref['concrete_use']))
    assert max(max_field,max_lambda,max_use)<1.e-6
    capacity=read(native/'MainCapacity.bin',b'NDMMAINCAP000001')[0]
    limits=struct.unpack('<i8d',(native/'MaterialLimit.bin').read_bytes())
    times=struct.unpack('<i8d',(native/'MainTiming.bin').read_bytes())
    assert limits[0]==times[0]==8 and capacity[1]==1 and abs(capacity[2]-contract['prior_peak'])<1.e-8
    np.testing.assert_allclose(limits[3:],prefix[1]+capacity[2]*prefix[2],rtol=1.e-10,atol=1.e-5)
    assert max(p['load_factor'] for p in states)<capacity[2]
    ctrl=(native/'MainCapacity.txt').read_text('utf-8-sig')
    assert 'Status=OK' in ctrl and 'Пик ветви; предел деформации хомута.' in ctrl and f'TEST verified native history replay, H={first}' in ctrl
    terminal=re.search(r'Хомут группы (\d+) (\w+), точка (\d+), станция (-?\d+), lambda ([\d.E+\-]+), координата [\d.E+\-]+, использование ([\d.E+\-]+), оценка ([\d.E+\-]+)',ctrl)
    last=states[-1]
    assert terminal[2]=='A240' and int(terminal[3])-int(prefix[0][2])==last['steel_control_point'] and int(terminal[4])==last['steel_station']
    assert abs(float(terminal[5])-last['load_factor'])<1.e-10 and abs(float(terminal[6])-last['steel_use'])<1.e-10
    assert .99<=last['steel_use']<=1. and last['concrete_use']<1
    assert abs(last['actual_steel_strain']-last['steel_use']*.020)<1.e-10
    permitted=float(re.search(r'допуск lambda=([\d.E+\-]+)',ctrl)[1])
    assert float(terminal[7])<permitted and abs(permitted-contract['proximity']['permitted_lambda_change'])<1.e-7
    start=re.search(r'starting full spatial tail after ([\d.]+) s, H=52',ctrl)
    assert start
    record=dict(workbook_sha256=build['WorkbookSHA256'],frozen_native_states=first,new_native_states=len(states),
                total_native_states=count,started_from_zero=False,solver_seconds=times[4],macro_seconds=times[1],
                elapsed_before_continuation=float(start[1]),peak_lambda=capacity[2],peak_accuracy=capacity[6],
                peak_resultants_N_Nmm=list(limits[3:]),terminal_lambda=last['load_factor'],hoop_strain=last['actual_steel_strain'],
                steel_use=last['steel_use'],concrete_use=last['concrete_use'],remaining_lambda_estimate=float(terminal[7]),permitted_lambda_change=permitted,
                maximum_lambda_difference=max_lambda,maximum_coordinate_difference=max_field,maximum_utilization_difference=max_use,
                source_sha256=digest(parent.with_suffix('.zip')),external_panel_sha256=digest(panel),
                maximum_checked_error_MPa=max(max(p['errors_MPa']) for p in states),checked_states=states)
    out=reports/'Coupled6DCompleteNativeTail52_2026-12-01.json'
    files=[hist,closure,done,compiled,lab/'Preparation.json',*(lab/'src').glob('*.cls'),*(lab/'tests').glob('*.bas'),
           *(case/'Input').iterdir(),*set(logs.values()),*(native/n for n in ('MainCapacity.txt','MainCapacity.bin','MaterialLimit.bin','MainTiming.bin','MainCapacityHistory.bin'))]
    with ZipFile(out.with_suffix('.zip'),'w') as archive:
        for f in sorted(files):
            archive.writestr(ZipInfo(f.relative_to(lab).as_posix()),f.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(out.with_suffix('.zip')) as archive:
        assert archive.testzip() is None and all(archive.read(f.relative_to(lab).as_posix())==f.read_bytes() for f in files)
    record['archive_sha256']=digest(out.with_suffix('.zip'))
    driver['write'](out,record)
    print(out.name,first,count,last['steel_use'],record['maximum_lambda_difference'])


if __name__=='__main__':
    if sys.argv[1:]==['run']:
        run()
    elif sys.argv[1:]==['verify']:
        verify()
    else:
        raise SystemExit('run | verify')
