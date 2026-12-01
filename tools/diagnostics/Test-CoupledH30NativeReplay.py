"""ДЛЯ ТЕСТОВ. Сверяет физический корень VBA, исходные усилия и деформационные ограничения на H30 и H31."""
import hashlib
import concurrent.futures
import json
import os
import re
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import tempfile
import time
import traceback
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
SCRATCH = Path('D:/CodexScratch/RC_Section_NDM_TQ')
LAB = SCRATCH/'NativeGuidedFull1946_20261201_R04'
REPORT = ROOT/'docs/reports/Coupled6DH30NativeReplay_2026-12-01.json'
PANEL = REPORT.with_name('Coupled6DH30Predictors_2026-12-01.json')


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def direct_block(folder, first):
    """Читает Xt/Xc небольшой группы в отдельном нативном процессе OpenSees."""
    import numpy as np
    with np.load(folder/'material.npz') as data:
        strains=data['strains'][:,first:first+192]
        expected=data['expected'][:,first:first+192]
        commit=data['commit']
        sample_start=int(data['sample_start'])
    bench=run_path(str(HERE/'Test-CoupledDenseASDSpeed.py'))
    ops=bench['create_materials'](strains.shape[1])
    worst=np.zeros(2)
    try:
        for idx,step in enumerate(strains):
            for tag,(xx,yy,zz,xy,xz,yz) in enumerate(step,1):
                ops.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz)
                if idx>=sample_start:
                    measures=ops.NDTest('GetResponse',tag,'equivalentTotalStrain')
                    worst=np.maximum(worst,abs(expected[idx,tag-1]-measures))
                if commit[idx]:
                    ops.NDTest('CommitState',tag)
    finally:
        ops.wipe()
    (folder/f'{first}.json').write_text(json.dumps(dict(count=strains.shape[1],error=worst.tolist())),encoding='utf-8')


def verify():
    import numpy as np
    started = time.monotonic()
    helpers = ROOT/'tmp/material-consistency'
    packet = run_path(str(helpers/'TestFixedProjectionVBA.py'))['TestReadPacket']
    read = lambda path:json.loads(path.read_bytes())
    case = LAB/'H30'
    sources = [case/'Native/Field001.bin', case/'Native/Guided.log', case/'Native/GuidedSummary.txt',
               case/'Native/Probe.txt.ProcessClosure.json', LAB/'H30-closure.json', LAB/'Preparation.json',
               LAB/'docs/regression/CodeUpdate.json', *(LAB/'src').glob('*.cls'), *(LAB/'tests').glob('*.bas'),
               *(case/'Input').iterdir()]
    with ZipFile(REPORT.with_name('Coupled6DH30NativeArcTrial_2026-12-01.zip')) as old:
        assert all(p.read_bytes()==old.read(p.relative_to(LAB).as_posix()) for p in (case/'Input').iterdir())
    own = read(case/'Native/Probe.txt.ProcessClosure.json')
    assert own['Passed'] and own['ChildHasExited'] and own['ChildExitCode']==0
    code = read(LAB/'docs/regression/CodeUpdate.json')
    assert code['Compiled'] and code['WorkbookSHA256']==digest(LAB/'docs/regression/Diagnostic.xlsm')
    for name,pin in read(LAB/'Preparation.json')['inputs'].items():
        assert digest(LAB/name)==pin
    summary = (case/'Native/GuidedSummary.txt').read_text('utf-8-sig')
    assert 'stop=single; accepted=0' in summary
    info,x,force,row,res,seed = packet(sources[0],b'NDMGUIDEPOINT001')
    header,offset,ray,*_ = packet(case/'Input/SelectedHistory.bin',b'NDMMAINHIST00003')
    area, length = header[3:5]
    errors = [max(abs(res[:56])),30000*max(abs(res[56:60])),30000*abs(row@x-info[1]),
              max(abs(force-offset-info[0]*ray)/(area*np.array([1,length,length,length,1,1])))]
    assert info[11]==0 and max(errors)<1.e-6 and 0<info[5] and info[4]<=3*min(info[2],info[5])
    panel=read(PANEL)
    assert panel['fields_sha256'].upper()==digest(PANEL.with_suffix('.npz')) and panel['predictor_commits']==0
    def selected(method):
        hits = [i for i,t in enumerate(panel['attempts'],1) if t['method']==method and t['admissible']
                and (t['fraction']==1 or method=='midpoint_between_physical_roots')]
        assert len(hits)==1
        return hits[0]
    with np.load(PANEL.with_suffix('.npz')) as file:
        history=file['history'][:,:60].copy()
        independent,midpoint,split = [file[str(selected(method))+'_field'].copy() for method in (
            'two_uncommitted_roots','midpoint_between_physical_roots','end_after_actual_midpoint_commit')]
    assert abs(independent[-1]-info[0])<1.e-7 and np.allclose(independent[:60],x,rtol=0,atol=1.e-6)
    bench=run_path(str(HERE/'Test-CoupledDenseASDSpeed.py'))
    ops_dense,_=bench['archive']()
    material=read(case/'Input/MaterialContract.json')
    assert material==read(bench['contract'])
    model=run_path(str(HERE/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](
        ops_dense,material,read(bench['lab']/'Adjusted.json'))
    fields=[*history,x,independent[:60],midpoint[:60],split[:60]]
    commit=[True]*len(history)+[False,False,True,False]
    expected=[]
    for field,take in zip(fields,commit,strict=True):
        trial=model.evaluate(field)
        expected.append(trial[-1].copy())
        if take:
            model.commit(trial)
    expected=np.asarray(expected)
    all_strains=np.einsum('spcd,id->ispc',ops_dense,np.asarray(fields)).reshape(len(fields),1701,6)
    sample_start=len(history)-1
    common=run_path(str(HERE/'Test-CoupledSpatialContinuation.py'))
    with tempfile.TemporaryDirectory(dir=SCRATCH,prefix='NativeReplayH30_') as tmp:
        folder=Path(tmp)
        np.savez(folder/'material.npz',strains=all_strains,expected=expected,commit=commit,sample_start=sample_start)
        def check_block(first):
            assert common['has_reserve'](common['memory']())
            command=[sys.executable,'-B',__file__,'--block',str(folder),str(first)]
            subprocess.run(command,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,check=True,timeout=44)
            return read(folder/f'{first}.json')
        with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
            groups=list(pool.map(check_block,range(0,1701,192)))
        assert sum(g['count'] for g in groups)==1701
        worst=np.max([g['error'] for g in groups],axis=0)
    assert max(worst)<1.e-10 and abs(expected[30,:,1].max()/.0035-info[6])<1.e-10
    raw=REPORT.with_suffix('.zip')
    with ZipFile(raw,'w') as archive:
        for path in sorted(sources):
            archive.writestr(ZipInfo(path.relative_to(LAB).as_posix()),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(raw) as archive:
        assert archive.testzip() is None and all(archive.read(p.relative_to(LAB).as_posix())==p.read_bytes() for p in sources)
    record=dict(verified=True,book_sha256=code['WorkbookSHA256'],inputs_equal_to_R03=True,history=30,
                native_lambda=float(info[0]),independent_lambda=float(independent[-1]),native_errors_MPa=list(map(float,errors)),
                native_steel_use=float(info[7]),native_concrete_use=float(info[6]),native_probe_s=float(info[-1]),
                native_wall_s=read(LAB/'H30-closure.json')['wall_s'],cold_search=False,physical_commits_during_probe=0,
                dense_locations=1701,material_fields_checked=len(fields)-sample_start,accepted_fields_replayed=len(history),material_max_abs_error_Xt_Xc=worst.tolist(),
                split_lambda=float(split[-1]),split_relative_change=panel['subdivision']['relative_lambda'],
                panel_sha256=digest(PANEL),raw_sha256=digest(raw),verification_wall_s=time.monotonic()-started)
    REPORT.write_text(json.dumps(record,indent=2,allow_nan=False)+'\n',encoding='utf-8')


def verify_cold():
    """Сверяет ход полного поиска с прошлой сборкой и сохраняет состояния и причину остановки."""
    audit=json.loads((LAB/'NativeEvidence.json').read_bytes())['runs']['Cold']
    native=LAB/'Cold/Native'
    assert audit['pid_closure']['Passed'] and audit['pid_closure']['ChildHasExited']
    assert not {'SelectedHistory.bin','ExactArcTask.bin','FirstPeak.flag'}.intersection(audit['explicit_inputs'])
    policy=(LAB/'Cold/Input/LimitStopPolicy.bin').read_bytes()
    import struct
    assert struct.unpack('<i3d',policy)==(3,0.,0.,240.)
    cap=audit['capacity']
    states=audit['longest_accepted']
    current=states['lambdas']
    prior_archive=ROOT/'docs/reports/evidence/Coupled6DQuadrature_2026-11-28/NativeGuidedColdR02/Proof.zip'
    with ZipFile(prior_archive) as z:
        prior=json.loads(z.read('NativeEvidence.json'))['runs']['Cold']
        assert prior['explicit_inputs']==audit['explicit_inputs']
        reference=prior['longest_accepted']['lambdas']
    difference=next(i for i,(before,after) in enumerate(zip(reference,current)) if abs(before-after)>1.e-6)
    assert difference==26 and len(current)==29 and cap['has_lower_bound'] and not cap['has_ultimate']
    assert abs(max(current)-cap['lower_bound'])<1.e-12
    first_line=(native/'MainCapacity.txt').read_text('utf-8-sig').splitlines()[0]
    assert 'Status=NumFail' in first_line and 'Лимит 240 с на нисходящей ветви' in first_line
    output=REPORT.with_name('Coupled6DColdFrozenProjection_2026-12-01.json')
    binary=output.with_suffix('.zip')
    files=[LAB/'NativeEvidence.json',LAB/'NativeEvidence.npz',LAB/'Cold-closure.json',
           native/'MainCapacity.bin',native/'MainTiming.bin',native/'MainCapacity.txt',
           native/states['file'],native/'MainCapacityHistory.bin.Progress.txt',native/'Probe.txt.ProcessClosure.json',
           *(LAB/'Cold/Input').iterdir()]
    with ZipFile(binary,'w') as archive:
        for path in sorted(files):
            archive.writestr(ZipInfo(path.relative_to(LAB).as_posix()),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(binary) as archive:
        assert archive.testzip() is None and all(archive.read(p.relative_to(LAB).as_posix())==p.read_bytes() for p in files)
    record=dict(from_zero=True,input_hashes_match_R02=True,first_peak_option=False,accepted=len(current),
                last_lambda=current[-1],status='NumFail',stop='time_limit_after_peak',material_event=False,
                lower_bound=cap['lower_bound'],timing=audit['timing'],first_materially_different_field=difference+1,
                corresponding_lambda=dict(R02=reference[difference],R04=current[difference]),
                previous_states_max_abs_delta=max(abs(reference[i]-current[i]) for i in range(difference)),
                raw_sha256=digest(binary),last_history_sha256=states['sha256'])
    output.write_text(json.dumps(record,indent=2)+'\n',encoding='utf-8')


def verify_tangent(lab):
    """Сверяет нативный шаг от места остановки R04; холодный запуск записывает отдельно, если он завершён."""
    import numpy as np
    packet=run_path(str(ROOT/'tmp/material-consistency/TestFixedProjectionVBA.py'))['TestReadPacket']
    read=lambda p:json.loads(p.read_bytes())
    case=lab/('H29Corrected' if (lab/'H29Corrected').is_dir() else 'H29')
    proof=REPORT.with_name('Coupled6DColdFrozenProjection_2026-12-01.json')
    source=REPORT.with_name('Coupled6DCold29TangentSeed_2026-12-01.json')
    archive_record=read(proof)
    certificate=read(source)
    history=case/'Input/SelectedHistory.bin'
    assert digest(history)==archive_record['last_history_sha256']
    book=lab/'docs/regression/Diagnostic.xlsm'
    assert digest(book)==read(lab/'docs/regression/CodeUpdate.json')['WorkbookSHA256']
    native=case/'Native'
    assert read(native/'Probe.txt.ProcessClosure.json')['Passed']
    info,x,forces,row,weak,seed=packet(native/'Field001.bin',b'NDMGUIDEPOINT001')
    header,fixed,direction=packet(history,b'NDMMAINHIST00003')[:3]
    original=certificate['subdivision']['original_lambda']
    k=next(i for i,t in enumerate(certificate['attempts'],1) if t['history']==29 and t['fraction']==1 and t['admissible'])
    with np.load(source.with_suffix('.npz')) as fields:
        assert np.allclose(fields[str(k)+'_field'][:60],x,rtol=0,atol=1.e-6)
        assert np.max(abs(fields['row']-row))<1.e-12
    errors=[max(abs(weak[:56])),30000*max(abs(weak[56:60])),30000*abs(row@x-info[1]),
            max(abs(forces-fixed-info[0]*direction)/(header[3]*np.array([1,header[4],header[4],header[4],1,1])))]
    assert max(errors)<=1.e-6 and abs(info[0]-original)<1.e-7 and info[4]<=3*min(info[5],info[2]) and info[5]>0
    assert info[11]==0 and max(info[6:8])<1 and ' tangent' in (native/'Guided.log').read_text('cp1251')
    output=REPORT.with_name('Coupled6DNativeTangentNeighbor_2026-12-01.json')
    files=[lab/'docs/regression/CodeUpdate.json',lab/'Preparation.json',*(lab/'src').glob('*.cls'),*(lab/'tests').glob('*.bas'),
           *(case/'Input').iterdir(),native/'Field001.bin',native/'Guided.log',native/'GuidedSummary.txt',native/'Probe.txt.ProcessClosure.json']
    if (lab/'H29/Native/GuidedError.txt').exists():
        files.extend([lab/'H29/Native/GuidedError.txt',lab/'H29/Input/ExactArcTask.bin'])
    record=dict(verified=True,book_sha256=digest(book),history_length=29,history_sha256=digest(history),local_trial_commits=0,
                native_lambda=float(info[0]),external_lambda=original,normalized_errors_MPa=list(map(float,errors)),material_compression_use=float(info[6]),
                steel_use=float(info[7]),probe_seconds=float(info[-1]),probe_wall_seconds=read(lab/(case.name+'-closure.json'))['wall_s'],
                original_input_error_preserved=case.name=='H29Corrected',split_relative_lambda=certificate['subdivision']['relative_lambda'])
    if (lab/'Cold-closure.json').exists():
        cold=read(lab/'NativeEvidence.json')['runs']['Cold']
        state=cold['longest_accepted']
        assert cold['pid_closure']['Passed'] and not {'SelectedHistory.bin','ExactArcTask.bin','FirstPeak.flag'}.intersection(cold['explicit_inputs'])
        messages=(lab/'Cold/Native/MainCapacity.txt').read_text('utf-8-sig').splitlines()
        record['cold']=dict(accepted=state['count'],last_lambda=state['lambdas'][-1],status=cold['capacity'],timing=cold['timing'],
                            first_line=messages[0],result_comment=messages[1])
        record['cold']['independent_postpeak']=verify_accepted_fields(lab/'Cold',state['file'])
        files.extend([lab/'NativeEvidence.json',lab/'Cold-closure.json',*(lab/'Cold/Input').iterdir()])
        files.extend(lab/'Cold/Native'/n for n in ('MainCapacity.txt','MainCapacity.bin','MainTiming.bin','Probe.txt.ProcessClosure.json',state['file'],'MainCapacityHistory.bin.Progress.txt'))
        files.extend(lab/'Cold/Native'/f'MainCapacityHistory.bin.Progress.{i:06}.txt' for i in range(17,state['count']))
    zipped=output.with_suffix('.zip')
    with ZipFile(zipped,'w') as archive:
        for path in sorted(files):
            archive.writestr(ZipInfo(path.relative_to(lab).as_posix()),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(zipped) as archive:
        assert archive.testzip() is None and all(archive.read(p.relative_to(lab).as_posix())==p.read_bytes() for p in files)
    record['archive_sha256']=digest(zipped)
    output.write_text(json.dumps(record,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')


def verify_midpoint_probe(lab):
    """Сверяет нативную пробу от H40 с независимым корнем на фактически принятой координате."""
    import numpy as np
    packet=run_path(str(ROOT/'tmp/material-consistency/TestFixedProjectionVBA.py'))['TestReadPacket']
    case=lab/'H40'
    native=case/'Native'
    path=REPORT.with_name('Coupled6DCold40Predictors_2026-12-01.json')
    proof=json.loads(path.read_bytes())
    history=case/'Input/SelectedHistory.bin'
    with ZipFile(REPORT.with_name('Coupled6DColdPartialProjection_2026-12-01.zip')) as archive:
        original=next(n for n in archive.namelist() if '/MainCapacityHistory.bin.Accepted.' in n)
        assert archive.read(original)==history.read_bytes()
    assert json.loads((native/'Probe.txt.ProcessClosure.json').read_text('utf-8-sig'))['Passed']
    info,x,forces,row,weak,seed=packet(native/'Field001.bin',b'NDMGUIDEPOINT001')
    task,projection,*_=packet(case/'Input/ExactArcTask.bin',b'NDMEXACTTASK0001')
    header,fixed,direction=packet(history,b'NDMMAINHIST00003')[:3]
    fraction=(info[1]-task[4])/task[6]
    assert np.array_equal(row,projection) and abs(fraction-.5)<1.e-10 and info[11]==0
    assert info[4]<=3*min(info[5],info[2]) and info[5]>0 and max(info[6:8])<=1
    k,ref=next((k,a) for k,a in enumerate(proof['attempts'],1) if a['method']=='secant' and a['fraction']==.5 and a['admissible'])
    with np.load(path.with_suffix('.npz')) as archive:
        ext=archive[str(k)+'_field']
        max_field_diff=float(np.max(abs(ext[:60]-x)))
    errors=[max(abs(weak[:56])),30000*max(abs(weak[56:60])),30000*abs(row@x-info[1]),
            max(abs(forces-fixed-info[0]*direction)/(header[3]*np.array([1,header[4],header[4],header[4],1,1])))]
    assert max(errors)<1.e-6 and abs(info[0]-ext[-1])<1.e-7 and max_field_diff<1.e-6
    assert 'midpoint proj=0.5' in (native/'Guided.log').read_text('cp1251')
    files=[*case.joinpath('Input').iterdir(),*(native/n for n in ('Guided.log','GuidedSummary.txt','Field001.bin','Probe.txt.ProcessClosure.json'))]
    return dict(history=40,history_sha256=digest(history),actual_fraction=fraction,external_lambda=ref['lambda_value'],
                native_lambda=info[0],maximum_field_difference=max_field_diff,errors_MPa=errors,steel_use=info[7],
                concrete_use=info[6],external_steel_use=ref['steel_use'],native_seconds=info[-1],trial_commits=int(info[11])),files


def verify_capacity_controls(lab,compare_diagnostic=True,roles=('NMTFull','NMTQFirstPeak'),reference_root=None):
    """Сверяет исходные данные, состояния результата и множители двух штатных расчётных режимов."""
    import numpy as np
    import struct
    packet=run_path(str(ROOT/'tmp/material-consistency/TestFixedProjectionVBA.py'))['TestReadPacket']
    outcomes={}
    files=[]
    if reference_root is None:
        reference_root=SCRATCH/'Gate1946ASDValidatedPeak_20261201'
    for role in roles:
        case=lab/(role+'Configured')
        gate=reference_root/role
        inputs={p.name:digest(p) for p in (case/'Input').iterdir()}
        assert inputs=={p.name:digest(p) for p in (gate/'Input').iterdir()}
        native=case/'Native'
        log=(native/'MainCapacity.txt').read_text('utf-8-sig').splitlines()[:2]
        assert log==(gate/'Native/MainCapacity.txt').read_text('utf-8-sig').splitlines()[:2]
        assert json.loads((native/'Probe.txt.ProcessClosure.json').read_text('utf-8-sig'))['Passed']
        actual=packet(native/'MainCapacity.bin',b'NDMMAINCAP000001')
        expected=packet(gate/'Native/MainCapacity.bin',b'NDMMAINCAP000001')
        assert actual[0][1]==expected[0][1]==1
        if role=='TPositive':
            # В полном режиме контроль плеча изменяет саму дискретизацию области пика.
            diff=abs(actual[0][2]-expected[0][2])
            assert actual[0][2]==actual[0][5] and expected[0][2]==expected[0][5]
            assert diff<min(actual[0][6],expected[0][6],.02*abs(expected[0][2]))
            factor=actual[0][2]
            forces=struct.unpack('<i8d',(native/'MaterialLimit.bin').read_bytes())[3:]
            load=struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7]
            np.testing.assert_allclose(forces,np.multiply(factor,load),rtol=1.e-10,atol=1.e-5)
        else:
            for result,reference in zip([actual[0][1:],*actual[1:]], [expected[0][1:],*expected[1:]],strict=True):
                np.testing.assert_allclose(result,reference,atol=1.e-8,rtol=1.e-10)
        t=struct.unpack('<i8d',(native/'MainTiming.bin').read_bytes())
        assert t[0]==8
        control_log=(native/'MainCapacity.txt').read_text('utf-8-sig')
        quadrature=r'фактически силовых точек (\d+)'
        points=int(re.search(quadrature,control_log)[1])
        assert points==int(re.search(quadrature,(gate/'Native/MainCapacity.txt').read_text('utf-8-sig'))[1])
        outcomes[role]=dict(inputs=inputs,result_comment=log[1],capacity_lambda=actual[0][2],baseline_lambda=expected[0][2],points=points,
                            solver_seconds=t[4],macro_seconds=t[1])
        if role=='TPositive':
            outcomes[role].update(relative_peak_difference=diff/abs(expected[0][2]),new_history_rows=len(actual)-2,
                                  old_history_rows=len(expected)-2,peak_error_estimate=actual[0][6],baseline_error_estimate=expected[0][6])
            files.append(native/'MaterialLimit.bin')
        else:
            outcomes[role]['matched_history_rows']=len(actual)-2
        if compare_diagnostic:
            direct=lab/role/'Native'
            first=packet(direct/'MainCapacity.bin',b'NDMMAINCAP000001')
            direct_log=(direct/'MainCapacity.txt').read_text('utf-8-sig')
            outcomes[role]['initial_direct_call']=dict(lambda_value=first[0][2],points=int(re.search(quadrature,direct_log)[1]))
            files.extend(direct/n for n in ('MainCapacity.txt','MainCapacity.bin','MainTiming.bin','Probe.txt.ProcessClosure.json'))
        files.extend((case/'Input').iterdir())
        files.extend(native/n for n in ('MainCapacity.txt','MainCapacity.bin','MainTiming.bin','Probe.txt.ProcessClosure.json'))
    return outcomes,files


def verify_partial_cold(lab,previous=5):
    """Сопоставляет два холодных запуска на одинаковых входах и повторяет принятые шаги на фактической проекции."""
    data=json.loads((lab/'NativeEvidence.json').read_bytes())['runs']['Cold']
    compilation=json.loads((lab/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))
    assert compilation['Compiled'] and digest(lab/'docs/regression/Diagnostic.xlsm')==compilation['WorkbookSHA256']
    baseline_lab=lab.with_name(f'NativeGuidedFull1946_20261201_R{previous:02}')
    baseline=json.loads((baseline_lab/'NativeEvidence.json').read_bytes())['runs']['Cold']
    assert data['explicit_inputs']==baseline['explicit_inputs']
    assert not {'SelectedHistory.bin','ExactArcTask.bin','FirstPeak.flag','PastAccepted.bin','PastStep.bin'}.intersection(data['explicit_inputs'])
    assert data['pid_closure']['Passed'] and data['process']['exit_code']==0
    case=lab/'Cold'
    native=case/'Native'
    history=data['longest_accepted']
    states=verify_accepted_fields(case,history['file'])
    messages=(native/'MainCapacity.txt').read_text('utf-8-sig').splitlines()
    fractions=[]
    progress_files=[]
    for state in states:
        progress=native/f"MainCapacityHistory.bin.Progress.{state['state']-1:06}.txt"
        progress_files.append(progress)
        line=progress.read_text('utf-8-sig')
        anchor=f"Число принятых полей {state['state']-1}; проба {state['probe']};"
        details=line.split(anchor,1)[1].split('|',1)[0].split('; последняя проба плеча',1)[0]
        partial=re.search(r' partial=([\d.E+\-]+) physical=',details)
        if partial:
            fraction=float(partial[1])
            assert .5<=fraction<1
            fractions.append(dict(state=state['state'],fraction=fraction,actual_step=state['step']))
    prefix=0
    for new,old in zip(history['lambdas'],baseline['longest_accepted']['lambdas']):
        if abs(new-old)>1.e-7:
            break
        prefix+=1
    files=[lab/'NativeEvidence.json',lab/'Preparation.json',lab/'docs/regression/CodeUpdate.json',lab/'Cold-closure.json',
           *(lab/'src').glob('*.cls'),*(lab/'tests').glob('*.bas'),*(case/'Input').iterdir(),*progress_files]
    files.extend(native/n for n in ('MainCapacity.txt','MainCapacity.bin','MainTiming.bin','Probe.txt.ProcessClosure.json',history['file']))
    extra={}
    report_name='ColdPartialProjection'
    revision=int(lab.name[-2:])
    if revision in (17,18):
        import struct
        import numpy as np
        packet=run_path(str(ROOT/'tmp/material-consistency/TestFixedProjectionVBA.py'))['TestReadPacket']
        sequence=packet(native/history['file'],b'NDMMAINHIST00003')
        output_forces=struct.unpack('<i8d',(native/'MaterialLimit.bin').read_bytes())
        peak=data['capacity']['peak_lambda']
        assert output_forces[0]==8 and peak==data['capacity']['lambda_capacity']==max(history['lambdas'])
        np.testing.assert_allclose(output_forces[3:],sequence[1]+peak*sequence[2],rtol=1.e-10,atol=1.e-5)
        end=states[-1]
        assert messages[0].startswith('Status=OK;') and 'предел деформации хомута' in messages[1]
        assert end['load_factor']<peak and end['concrete_use']<1 and .99<=end['steel_use']<=1
        assert abs(end['actual_steel_strain']-end['steel_use']*.020)<1.e-10
        detail='\n'.join(messages)
        estimate=float(re.search(r'секущая оценка неопределённости lambda=([\d.E+\-]+)',detail)[1])
        allowed=float(re.search(r'допуск lambda=([\d.E+\-]+)',detail)[1])
        assert 0<=estimate<allowed
        extra['material_completion']=dict(peak_resultants_N_Nmm=list(output_forces[3:]),terminal_lambda=end['load_factor'],
            terminal_hoop_strain=end['actual_steel_strain'],terminal_steel_use=end['steel_use'],terminal_station=end['steel_station'],
            remaining_lambda_estimate=estimate,permitted_lambda_change=allowed)
        files.extend([native/'MaterialLimit.bin',native/'MainCapacityHistory.bin'])
        tangent=lab/'MaterialTangent'
        probe=tangent/'Native/Probe.txt'
        assert 'TOTAL_COUPLED_ASD_TANGENT: passed=274; failed=0' in probe.read_text('utf-8-sig')
        files.extend([*tangent.glob('*.csv'),probe,tangent/'Native/Probe.txt.ProcessClosure.json'])
        assert json.loads(files[-1].read_text('utf-8-sig'))['Passed']
        if revision==18:
            old=packet(baseline_lab/'Cold/Native'/baseline['longest_accepted']['file'],b'NDMMAINHIST00003')
            assert len(old)==len(sequence) and prefix==history['count']==baseline['longest_accepted']['count']
            differences=[float(np.max(abs(a-b))) for a,b in zip(sequence[5::2],old[5::2],strict=True)]
            factor_gap=max(abs(a-b) for a,b in zip(history['lambdas'],baseline['longest_accepted']['lambdas'],strict=True))
            assert max(differences)<1.e-9 and factor_gap<1.e-8
            material_rows={}
            for path in sorted(tangent.glob('*.csv')):
                earlier=baseline_lab/'MaterialTangent'/path.name
                if not path.name.endswith('.Tangent.csv'):
                    assert path.read_bytes()==earlier.read_bytes()
                    continue
                max_error=0.
                count=0
                for a,b in zip(path.read_bytes().splitlines(),earlier.read_bytes().splitlines(),strict=True):
                    if not a.startswith(b'TANGENT;'):
                        assert a==b
                        continue
                    x,y=a.split(b';'),b.split(b';')
                    assert x[:5]==y[:5] and len(x)==len(y)==11
                    count+=1
                    max_error=max(max_error,*[abs(float(m)-float(n)) for m,n in zip(x[5:],y[5:],strict=True)])
                assert count>0 and max_error<1.e-8
                material_rows[path.name]=dict(tangent_columns=count,max_absolute_component_difference_MPa=max_error)
            extra['cold_repetition']=dict(compared_states=len(differences),max_absolute_coordinate_difference=max(differences),
                max_absolute_lambda_difference=factor_gap,material_checks=material_rows)
    if previous in (7,8,9,10,11,12,13,14,17):
        report_name={7:'ColdAutomaticSteel',8:'ColdReducedSteel',9:'ColdReducedSteelPhysicalRow',
                     10:'ColdSoftMode',11:'ColdSteelInterpolation',12:'ColdMaterialPacing',13:'ColdExtendedHalfStep',
                     14:'ColdEarlyMidpoint' if revision==16 else 'ColdEarlySteelPacing',17:'ColdSparseSpectralTangent'}[previous]
        extra['steel_control_states']=[s['state'] for s in states if 'steel_control_point' in s]
        reason=re.search(r'Причина остановки: ([^|\r\n]+)', '\n'.join(messages))
        if reason:
            extra['solver_stop_detail']=reason[1].strip()
    if previous>=10:
        extra['mode_corrected_states']=[]
        if previous>=11:
            extra['interpolated_steel_states']=[]
        for state,path in zip(states,progress_files,strict=True):
            anchor=f"Число принятых полей {state['state']-1}; проба {state['probe']};"
            body=path.read_text('utf-8-sig').split(anchor,1)[1].split('|',1)[0]
            if re.search(r'modeProbe=\d+ \[s=1,[^\]]+code=1\] physical=',body):
                extra['mode_corrected_states'].append(state['state'])
            if previous>=11 and re.search(r'steelInterior\s+reduced \[s=1,[^\]]+code=1\] physical=',body):
                extra['interpolated_steel_states'].append(state['state'])
        def transition(folder, count):
            files=[folder/'Cold/Native'/f'MainCapacityHistory.bin.Progress.{i:06}.txt' for i in (count-1,count)]
            if not all(p.is_file() for p in files):
                return None
            log=files[-1].read_text('utf-8-sig')
            matched=re.search(rf'Число принятых полей {count}; проба \d+; шаг [\d.E+\-]+; lambda ([\d.E+\-]+); ([^|]+)',log)
            if not matched:
                return None
            calls=re.findall(r'\[s=[^\]]+?,f=(\d+),j=(\d+),code=',matched[2])
            return dict(lambda_value=float(matched[1]),wall_seconds=(files[1].stat().st_mtime_ns-files[0].stat().st_mtime_ns)*1.e-9,
                        logged_corrector_function_calls=sum(int(f) for f,j in calls), logged_corrector_jacobian_calls=sum(int(j) for f,j in calls))
        extra['transition_after_32']={folder.name[-3:]:transition(folder,32) for folder in (baseline_lab,lab)}
    if previous>=12:
        paced=[s for s in states if 'planned_steel_use_increment' in s]
        if revision in (13,14):
            assert paced and extra['interpolated_steel_states'][0]<paced[0]['state']
        extra['paced_states']=[s['state'] for s in paced]
    if previous==13:
        import numpy as np
        panel=REPORT.with_name('Coupled6DCold52SteelStepReducedPath03InterpolatedProximity_2026-12-01.json')
        reference=json.loads(panel.read_bytes())
        assert digest(panel.with_suffix('.npz'))==reference['fields_sha256'].upper()
        assert digest(REPORT.with_name('Coupled6DColdMaterialPacing_2026-12-01.zip'))==reference['source_sha256'].upper()
        packet=run_path(str(ROOT/'tmp/material-consistency/TestFixedProjectionVBA.py'))['TestReadPacket']
        sequence=packet(native/history['file'],b'NDMMAINHIST00003')
        compared=[]
        with np.load(panel.with_suffix('.npz')) as recorded:
            count=reference['history']
            z=np.array([np.r_[x,lam[-1]] for lam,x in zip(sequence[4::2],sequence[5::2],strict=True)])
            np.testing.assert_array_equal(z[:count],recorded['history'])
            for idx,attempt in enumerate(reference['trajectory']['accepted'],count):
                if idx>=len(z):
                    break
                expected=recorded[f'{attempt}_field']
                field=float(max(abs(z[idx,:60]-expected[:60])))
                difference=float(abs(z[idx,-1]-expected[-1]))
                assert field<1.e-6 and difference<1.e-6
                compared.append(dict(state=idx+1,independent_attempt=attempt,absolute_lambda_difference=difference,
                                     maximum_coordinate_difference=field))
        assert compared
        extra['independent_continuation_after_52']=compared
    if previous>=11:
        extra['control_cases'],control_files=verify_capacity_controls(lab,compare_diagnostic=False)
        files.extend(control_files)
        if revision==18:
            more,control_files=verify_capacity_controls(lab,False,('TPositive','NM'),SCRATCH/'Check1946ASDBaseDirections_20261201')
            extra['control_cases'].update(more)
            files.extend(control_files)
    if previous==6:
        import numpy as np
        extra['frozen_probe'],probe_files=verify_midpoint_probe(lab)
        files.extend(probe_files)
        extra['control_cases'],control_files=verify_capacity_controls(lab)
        files.extend(control_files)
        tensor_report=REPORT.with_name('Coupled6DCold40Predictors_2026-12-01.json')
        steel_report=REPORT.with_name('Coupled6DCold40SteelControl_2026-12-01.json')
        steel=json.loads(steel_report.read_bytes())
        tensor=json.loads(tensor_report.read_bytes())
        assert steel['source_sha256']==tensor['source_sha256']
        with np.load(tensor_report.with_suffix('.npz')) as t,np.load(steel_report.with_suffix('.npz')) as s:
            assert np.array_equal(t['history'],s['history'])
            seed_difference=float(np.max(abs(t['1_seed']-s['1_seed'])))
            assert seed_difference<1.e-12
        extra['control_comparison']=dict(same_history=True,full_secant_seed_max_difference=seed_difference,
                                         tensor_local_end_after_subdivision=tensor['subdivision']['positive_local_end'],
                                         steel_local_end_after_subdivision=steel['subdivision']['positive_local_end'],
                                         steel_relative_lambda_after_subdivision=steel['subdivision']['relative_lambda'])
        report_name='ColdMidpointSecant'
    output=REPORT.with_name(f'Coupled6D{report_name}_2026-12-01.json')
    with ZipFile(output.with_suffix('.zip'),'w') as archive:
        for path in sorted(files):
            archive.writestr(ZipInfo(path.relative_to(lab).as_posix()),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(output.with_suffix('.zip')) as archive:
        assert archive.testzip() is None and all(archive.read(p.relative_to(lab).as_posix())==p.read_bytes() for p in files)
    def milestone_times(folder,run):
        # По времени записи первого принятого состояния за порогом. Без интерполяции между состояниями.
        native=folder/'Cold/Native'
        start=native/'MainCapacityHistory.bin.Progress.000016.txt'
        timer=float(re.search(r'starting full spatial tail after ([\d.]+) s',start.read_text('utf-8-sig'))[1])
        clocks={'first_peak_verified_s':timer}
        if previous>=13:
            for count in (29,33,45,52,53,60,66,80):
                if count<=run['longest_accepted']['count']:
                    progress=native/f'MainCapacityHistory.bin.Progress.{count-1:06}.txt'
                    clocks[f'state_{count}_s']=timer+(progress.stat().st_mtime_ns-start.stat().st_mtime_ns)*1.e-9
        for threshold in (1.5,1.2,1.0):
            for j,factor in enumerate(run['longest_accepted']['lambdas'][17:],17):
                if factor<=threshold:
                    accepted=native/f'MainCapacityHistory.bin.Progress.{j:06}.txt'
                    elapsed=timer+(accepted.stat().st_mtime_ns-start.stat().st_mtime_ns)*1.e-9
                    clocks[f'first_descending_lambda_le_{threshold}']=dict(approx_seconds=elapsed,lambda_value=factor,state=j+1)
                    break
        return clocks
    record=dict(workbook_sha256=digest(lab/'docs/regression/Diagnostic.xlsm'),identical_inputs=data['explicit_inputs'],
                accepted=history['count'],same_lambda_prefix=prefix,capacity=data['capacity'],timing=data['timing'],
                last_lambda=history['lambdas'][-1],status=messages[0],result_comment=messages[1],
                milestones={baseline_lab.name[-3:]:milestone_times(baseline_lab,baseline),lab.name[-3:]:milestone_times(lab,data)},
                independent_postpeak=states,accepted_partial_steps=fractions,archive_sha256=digest(output.with_suffix('.zip')),**extra)
    output.write_text(json.dumps(record,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(output.name,record['accepted'],record['last_lambda'],record['result_comment'])


def verify_accepted_fields(case,filename,first_new=17,progress_files=None):
    """Воспроизводит материал каждого принятого шага и независимо собирает нагрузки на записанных проекциях."""
    import numpy as np
    helpers=ROOT/'tmp/material-consistency'
    packet=run_path(str(helpers/'TestFixedProjectionVBA.py'))['TestReadPacket']
    native=case/'Native'
    with ZipFile(ROOT/'docs/reports/evidence/Coupled6DQuadrature_2026-11-28/NativeGuidedColdR02/Proof.zip') as archive:
        assert archive.read('Cold/Native/MainCapacity.Operators.csv')==(native/'MainCapacity.Operators.csv').read_bytes()
    history=packet(native/filename,b'NDMMAINHIST00003')
    load=history[2]
    points=[(fac[-1],x) for fac,x in zip(history[4::2],history[5::2],strict=True)]
    ctx=run_path(str(helpers/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case,289,native/'MainCapacity.Operators.csv')
    ctx.TestForcePointCount=289
    ctx.ops.logFile(os.devnull,'-noEcho')
    bench=run_path(str(HERE/'Test-CoupledDenseASDSpeed.py'))
    dense_ops,_=bench['archive']()
    model=run_path(str(HERE/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](dense_ops,
        json.loads((case/'Input/MaterialContract.json').read_bytes()),json.loads((bench['lab']/'Adjusted.json').read_bytes()))
    weights=np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])
    weighted=(ctx.op[:,:,:,:56]*weights[None,:,:,None]).reshape(-1,56)
    metric=weighted.T@weighted
    grades=ctx.test_steel_contract['grades']
    limits=[np.where(ctx.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit']) for side in ('tension','compression')]
    result=[]
    try:
        for i,(factor,x) in enumerate(points):
            trial=model.evaluate(x)
            if i>=first_new:
                # В журнале контроллера хранится цель конкретной удачной пробы при этой длине истории.
                progress=native/f'MainCapacityHistory.bin.Progress.{i:06}.txt' if progress_files is None else progress_files[i]
                log=progress.read_text('utf-8-sig')
                matches=re.finditer(r'Число принятых полей (\d+); проба (\d+); шаг ([\d.E+\-]+); lambda ([\d.E+\-]+); (?:bar=(\d+),station=(-?\d+) )?',log)
                match=next(m for m in matches if int(m[1])==i and abs(float(m[4])-factor)<1.e-10)
                step,probe=float(match[3]),int(match[2])
                a,b=points[i-2][1],points[i-1][1]
                last=(b-a)[:56]
                spacing=np.sqrt(last@metric@last)
                spatial=np.r_[metric@last/spacing,np.zeros(4)]
                row=spatial
                control={}
                if match[5]:
                    j=int(match[5])-290
                    station=int(match[6])+1
                    assert 0<=j<20 and 0<=station<3
                    bar_rows=np.einsum('spcd,pc->spd',ctx.op[:,289:],ctx.axis[289:])
                    raw=bar_rows[station,j]
                    old=bar_rows@b
                    prev_use=abs(old)/np.where(old>=0,*limits)
                    assert abs(prev_use[station,j]-prev_use.max())<1.e-10
                    change=raw@(b-a)
                    assert (raw@b)*change>0 and (raw@b)*(raw@(a-points[i-3][1]))>0
                    row=raw*(spacing/change)
                    control=dict(steel_control_point=j+1,steel_station=station-1,previous_steel_strain=float(raw@b),
                                 requested_steel_strain=float(raw@b+step*change/spacing),actual_steel_strain=float(raw@x))
                    pace=re.match(r'pace use=([\d.E+\-]+),du=([\d.E+\-]+)',log[match.end():])
                    if pace:
                        hard=np.where(old>=0,*limits)[station,j]
                        previous_use=float(prev_use[station,j])
                        du=change*np.sign(raw@b)/hard
                        np.testing.assert_allclose([previous_use,du],list(map(float,pace.groups())),atol=1.e-12,rtol=0.)
                        # Для этой серии в Config локализация деформаций равна 1%.
                        cap=.999 if previous_use<.99 else 1.001
                        planned=min(1.6*du,.03,cap-previous_use)
                        ratio=(step/spacing)*du/planned
                        assert min(abs(ratio-1),abs(ratio-.5))<1.e-8
                        control.update(planned_steel_use_increment=float(planned),step_fraction=float(ratio))
                target=float(row@b+step)
                res,err,forces,_=ctx.EvaluateTest(x,factor,history[1],load,row,target,0.)
                steel=np.einsum('spcd,d,pc->sp',ctx.op[:,289:],x,ctx.axis[289:])
                us=float(np.max(abs(steel)/np.where(steel>=0,*limits)))
                uc=float(trial[-1][:,1].max()/.0035)
                rms=float(np.sqrt((x-b)[:56]@metric@(x-b)[:56]))
                assert max(abs(res))<1.e-6 and max(err)<1.e-6 and max(us,uc)<=1
                assert 0<spatial@(x-b) and rms<=3*min(spatial@(x-b),step)
                result.append(dict(state=i+1,probe=probe,load_factor=factor,actual_forces=forces.tolist(),errors_MPa=err.tolist(),steel_use=us,concrete_use=uc,step=step,**control))
            model.commit(trial)
            ctx.ResponseTest(x,True)
    finally:
        ctx.CloseTest()
    return result


if __name__=='__main__':
    if sys.argv[1:2]==['--block']:
        direct_block(Path(sys.argv[2]),int(sys.argv[3]))
    elif sys.argv[1:]==['--cold']:
        verify_cold()
    elif sys.argv[1:]==['--tangent']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_tangent(SCRATCH/'NativeGuidedFull1946_20261201_R05')
    elif sys.argv[1:]==['--partial']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_partial_cold(SCRATCH/'NativeGuidedFull1946_20261201_R06')
    elif sys.argv[1:]==['--midpoint']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_partial_cold(SCRATCH/'NativeGuidedFull1946_20261201_R07',previous=6)
    elif sys.argv[1:] in (['--early-midpoint'],['--early-steel-pacing'],['--sparse-spectral-tangent']):
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        rev={'--early-midpoint':'R16','--early-steel-pacing':'R17','--sparse-spectral-tangent':'R18'}[sys.argv[1]]
        verify_partial_cold(SCRATCH/('NativeGuidedFull1946_20261201_'+rev),previous=17 if rev=='R18' else 14)
    elif sys.argv[1:]==['--extended-half-step']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_partial_cold(SCRATCH/'NativeGuidedFull1946_20261201_R14',previous=13)
    elif sys.argv[1:]==['--material-pacing']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_partial_cold(SCRATCH/'NativeGuidedFull1946_20261201_R13',previous=12)
    elif sys.argv[1:]==['--steel-interpolation']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_partial_cold(SCRATCH/'NativeGuidedFull1946_20261201_R12',previous=11)
    elif sys.argv[1:]==['--soft-mode']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_partial_cold(SCRATCH/'NativeGuidedFull1946_20261201_R11',previous=10)
    elif sys.argv[1:]==['--physical-steel-row']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_partial_cold(SCRATCH/'NativeGuidedFull1946_20261201_R10',previous=9)
    elif sys.argv[1:]==['--reduced-steel']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_partial_cold(SCRATCH/'NativeGuidedFull1946_20261201_R09',previous=8)
    elif sys.argv[1:]==['--auto-steel']:
        sys.path[:0]=[str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')]
        verify_partial_cold(SCRATCH/'NativeGuidedFull1946_20261201_R08',previous=7)
    elif len(sys.argv)>1:
        try:
            verify()
        except Exception:
            Path(sys.argv[1]).write_text(traceback.format_exc(),encoding='utf-8')
            raise
    else:
        common=run_path(str(HERE/'Test-CoupledSpatialContinuation.py'))
        assert common['has_reserve'](common['memory']())
        env=dict(os.environ,PYTHONPATH=os.pathsep.join(str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')),
                 OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
        with tempfile.TemporaryDirectory() as folder:
            error_file=Path(folder)/'error.txt'
            result=subprocess.run([sys.executable,'-B',__file__,str(error_file)],env=env,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=119)
            if result.returncode:
                raise RuntimeError(error_file.read_text('utf-8') if error_file.exists() else f'worker exit {result.returncode}')
        print(REPORT.name)
