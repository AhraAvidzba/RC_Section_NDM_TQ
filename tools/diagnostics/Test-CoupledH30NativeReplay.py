"""ДЛЯ ТЕСТОВ. Сверяет физический корень VBA, исходные усилия и деформационные ограничения на H30 и H31."""
import hashlib
import concurrent.futures
import json
import os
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


if __name__=='__main__':
    if sys.argv[1:2]==['--block']:
        direct_block(Path(sys.argv[2]),int(sys.argv[3]))
    elif sys.argv[1:]==['--cold']:
        verify_cold()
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
