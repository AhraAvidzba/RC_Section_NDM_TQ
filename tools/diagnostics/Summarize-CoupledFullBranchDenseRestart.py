"""Проверяет сохранённые результаты продолжения и переносит первичные численные данные в компактные архивы."""
import hashlib
import json
from pathlib import Path
from runpy import run_path
import numpy as np

here=Path(__file__).resolve().parent
h=run_path(str(here/'Test-CoupledFullBranchDenseRestart.py'))
repo,lab,bench,old=h['repo'],h['lab'],h['bench']['lab'],h['old']
out=repo/'docs/reports';load,write,sha=h['load'],h['write'],h['sha']

def main():
    pack=out/'Coupled6DDenseASDMeasures26_2026-12-01.npz'
    ref=np.concatenate([np.load(bench/f'Native{i:04}_{min(48,1701-i):02}.npy') for i in range(0,1701,48)],axis=1)
    estimated=np.load(bench/'Vector.npy')
    proof=load(bench/'All.json')
    diff=np.max(abs(ref-estimated),axis=(0,1))
    np.testing.assert_array_equal(diff,proof['max_abs_error_Xt_Xc']);assert ref.shape==(26,1701,2) and diff.max()<1e-12
    with np.load(old/'Setup.npz') as z:initial=z['prefix']
    np.savez_compressed(pack,native_Xt_Xc=ref,vector_Xt_Xc=estimated)
    proof.update(archive_sha256=sha(pack),num_values=ref.size,native_to_vector_speedup=proof['real_native_wall_s']/proof['vector_26_full_fields_s'],
                 vector_ms_per_field=1000*proof['vector_26_full_fields_s']/26,
                 primary_native_source_sha256=sha(repo/'tmp/material-consistency/ASD-v3.8.0.cpp'),adjusted_backbone_export_sha256=sha(bench/'Adjusted.json'),
                 dense_model_sha256=sha(here/'Test-CoupledDenseASDMeasures.py'),
                 model_contract='3D isotropic ASDConcrete3D, rate-independent, implicit native single update, cdf 0, eta 0, no directional crack planes; history in effective stress, total strain, equivalent tension and compression. Six adjusted hardening curves queried from the active native material.',
                 cause='The original diagnostic repeated NDTest GetResponse, which registers and formats a new NdMaterialOutput for each material. The recorded cost per completed 1701-position probe increased from 6.11 to 38.95 s in long-lived workers. The timing does not isolate a particular allocation mechanism.',
                 input_ground_truth='17 archived cold fields followed by precisely nine accepted fields from the first restart.',benchmark_path=str(bench))
    write(out/'Coupled6DDenseASDMeasures26_2026-12-01.json',proof)
    r=load(lab/'Run.json');closure=load(lab/'Closure.json');assert closure['wall_s']<=240 and closure['exit_codes']==[0]*5 and r['native_end_verified']
    chain=[];rows=r['records'];payload={}
    for row in rows:
        j=row['trial'];assert row['from_trial']==(chain[-1] if chain else 0)
        with np.load(lab/f'Probe{j:03}.npz') as raw:
            assert raw['all_residuals'].shape==(61,) and np.array_equal(row['forces'],raw['six_resultants'])
            for name in raw.files:payload[f'p{j:03}_{name}']=raw[name]
        if row['accepted']:
            assert row['strict'] and row['local'] and max(row['errors_MPa'])<=1e-6 and row['material_use']<=1. and row['checked_concrete_locations']==1701
            chain.append(j)
    with np.load(lab/'Selected.npz') as z:
        assert np.array_equal(initial,z['history'][:17])
        assert np.array_equal([payload[f'p{j:03}_state'][:60] for j in chain],z['history'][26:])
        for key in z.files:payload[key]=z[key]
    pack=out/'Coupled6DFullBranchDenseRestart_2026-12-01.npz';np.savez_compressed(pack,**payload)
    accepted=[row for row in rows if row['accepted']];last=accepted[-1]
    r.update(closure=closure,start_lambda=float([a for a in load(old/'Run.json')['records'] if a['accepted']][-1]['lambda_value']),
        accepted_new=len(accepted),certified_including_prefix=26+len(accepted),last_certified=last,
        new_dense_checks_before_commit=1701*len(accepted),native_measures_max_error=np.max([a['errors']['end'] for a in r['native_endpoint_audit']],axis=0).tolist(),
        native_endpoint_Xt_Xc=np.max([a['maxima']['end'] for a in r['native_endpoint_audit']],axis=0).tolist(),
        observed_lambda_rebounds=[a['trial'] for a in accepted if a['lambda_increased']],previous_peak_exceeded=any(a['lambda_value']>r['global_cold_peak'] for a in accepted),
        archive_sha256=sha(pack),operator_digest=sha(h['case']/'Native/MainCapacity.Operators.csv'),driver_sha=sha(here/'Test-CoupledFullBranchDenseRestart.py'),
        benchmark_report_sha=sha(out/'Coupled6DDenseASDMeasures26_2026-12-01.json'),evidence_path=str(lab),standard_workbook_full_run=False,
        terminal_trials=[dict(trial=a['trial'],lambda_value=a['lambda_value'],step=a['step'],distance=a['distance'],distance_to_requested_advance=a['distance']/a['step'],
            orientation_cosine=a['cos'],maximum_equilibrium_error_MPa=max(a['errors_MPa']),strict=a['strict'],local=a['local']) for a in rows[-3:]])
    write(out/'Coupled6DFullBranchDenseRestart_2026-12-01.json',r)
    print(r['last_certified']['steel_use'],r['native_measures_max_error'],r['terminal_trials'])

if __name__=='__main__':main()
