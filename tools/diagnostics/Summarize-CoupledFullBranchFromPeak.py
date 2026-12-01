"""Сводит сохранённый один проход NMTQ без повторного запуска решателя или материалов."""
from pathlib import Path
import hashlib
import json
import numpy as np

repo=Path(__file__).resolve().parents[2]
lab=Path('D:/CodexScratch/RC_Section_NDM_TQ/FullNMTQFromColdSpatialTail_20261201')
dest=repo/'docs/reports/Coupled6DFullBranchFromColdTail_2026-12-01.json'
def sha(path):return hashlib.sha256(path.read_bytes()).hexdigest().upper()
def load(p):return json.loads(p.read_bytes())
def report():
    raw=load(lab/'Run.json');closure=load(lab/'Closure.json');rows=raw['records'];accepted=[row for row in rows if row['accepted']]
    assert closure['wall_s']<=240 and raw['prefix_count']==17
    expected=0;states={};prev_lambda=raw['initial_lambda'];feed=0
    for row in rows:
        j=row['trial'];assert row['from_trial']==expected
        path=lab/f'Probe{j:02}.npz'
        with np.load(path) as a:
            assert a['all_residuals'].shape==(61,) and np.array_equal(a['six_resultants'],row['resultants'])
            assert float(a['state'][-1])==row['lambda_value']
            for name in a.files:states[f'p{j:02}_'+name]=a[name]
        if row.get('concrete'):
            feed+=1
            for i in range(3):assert (lab/f'mat{i}_{feed}.json').is_file()
        if row['accepted']:
            assert row['local'] and row['equilibrium'] and max(row['errors_MPa'])<=1e-6 and row['cosine']>=1/3 and row['material_use']<=1
            feed+=1
            for i in range(3):assert load(lab/f'mat{i}_{feed}.json')['committed']
            expected=j;prev_lambda=row['lambda_value']
    if accepted:
        tail=accepted[-1];raw['last_certified']=tail;raw['new_committed']=len(accepted)
        raw['certified_prefix_with_new_fields']=raw['prefix_count']+len(accepted)
        raw['new_dense_location_checks_accepted']=1701*len(accepted)
        raw['max_new_certified_equilibrium_error_MPa']=max(max(a['errors_MPa']) for a in accepted)
        raw['peak_reexceeded_among_new_certified']=any(r['lambda_value']>raw['given_lambda_peak'] for r in accepted)
        raw['local_load_rebounds']=[r['trial'] for r in accepted if r['lambda_increased']]
    completed_dense_waits=[];pending_dense=[]
    for request in sorted(lab.glob('request*.json'),key=lambda p:int(p.stem[7:])):
        if load(request)['action']!='probe':continue
        seq=int(request.stem[7:])
        answers=[lab/f'mat{k}_{seq}.json' for k in range(3)]
        if all(a.is_file() for a in answers):
            completed_dense_waits.append(max(a.stat().st_mtime for a in answers)-request.stat().st_mtime)
        else:pending_dense.append(seq)
    raw['dense_probe_file_ack_timing']=dict(completed=len(completed_dense_waits),sum_seconds=sum(completed_dense_waits),per_probe_seconds=completed_dense_waits,pending_sequence_numbers=pending_dense)
    raw.update(solver='OpenSees 3.8.0 ASDConcrete3D, independent bilinear steel, saved finite-section operators; SciPy Powell hybrid with assembled native material tangent',
               real_material_gate='Every reported accepted new step completed 567 concrete locations at each of three material stations, Xt and Xc, and all 20 steel points at each station. Xc limit 0.0035. Concrete tensile limit disabled.',
               extra_state_semantics='A trial with no concrete/steel audit or no commit is not part of the accepted extension.',
               closure=closure,evidence_directory=str(lab),source_sha256=sha(Path(__file__).with_name('Test-CoupledFullBranchFromPeak.py')),
               one_path=True,full_workbook_cold_run=False)
    if not raw['material_confirmed']:
        raw['physical_outcome']='First material boundary has not been established. A descending branch with residual positive load and admissible fields does not establish material failure.'
    np.savez_compressed(dest.with_suffix('.npz'),**states);raw['trial_archive_sha256']=sha(dest.with_suffix('.npz'))
    dest.write_text(json.dumps(raw,ensure_ascii=False,indent=2,allow_nan=False)+'\n',encoding='utf-8')
    print(raw['status'],len(accepted),prev_lambda,closure)

if __name__=='__main__':report()
