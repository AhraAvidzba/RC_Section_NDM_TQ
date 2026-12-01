"""ДЛЯ ТЕСТОВ. Независимые усилия и сопряжённая оценка погрешности пространственного пика на сохранённой траектории."""

import argparse
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
from time import perf_counter
import traceback


def TestInspect(args):
    """Восстанавливает все дискретные равновесия и вычисляет различимость пика и последующего спада."""
    import numpy as np
    case = args.case
    record = json.loads(args.trajectory.read_bytes())
    assert record['process']['exit_code'] == 0 and not record['global_capacity_confirmed']
    dense = json.loads((args.dense/'DenseOperatorSelection.json').read_bytes())
    operators = args.dense/'Native/MainCapacity.Operators.csv'
    assert hashlib.sha256(operators.read_bytes()).hexdigest() == dense['merged_SHA256'].lower()
    assert dense['source_SHA256'].lower() == record['input_sha256']['operators'] and dense['dense_boundary_points'] == 342
    snapshot = case/'Native/PeakSnapshots.npz'
    for key, path in [('shoulders',snapshot),('load',case/'Input/CapacityLoad.bin'),('limits',case/'Input/PhysicalLimits.bin'),
                      ('concrete',case/'Input/MaterialContract.json'),('steel',case/'Input/SteelContract.json')]:
        assert hashlib.sha256(path.read_bytes()).hexdigest() == record['input_sha256'][key]
    with np.load(snapshot,allow_pickle=False) as captured:
        control = captured['case01_projection']
        prefix = captured['case01_prefix'].reshape(-1,60)
    with np.load(args.trajectory.with_suffix('.npz'),allow_pickle=False) as data:
        fields, factors = data['accepted_fields'], data['accepted_factors']
    accepted = [r for r in record['records'] if r['accepted_for_history']]
    assert len(accepted) == len(fields) == len(factors) and len(accepted) > 0
    load = np.asarray(struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7])
    _, compression_limit, tension_limit, _ = struct.unpack('<i2di',(case/'Input/PhysicalLimits.bin').read_bytes())
    assert compression_limit > 0 and tension_limit == 0
    make = run_path(str(args.helpers/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext']
    tangent = run_path(str(args.helpers/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    concrete_count = dense['dense_concrete_points']
    ctx = make(case,concrete_count,operators)
    ctx.TestForcePointCount = concrete_count
    ctx.ops.logFile(os.devnull,'-noEcho')
    load_column = -(ctx.L @ load)*np.r_[np.ones(56), np.full(4,30000.)]
    rhs = np.r_[np.zeros(60),1.]
    grade = ctx.test_steel_contract['grades']
    steel_t = np.where(ctx.long,grade['A400']['tension_limit'],grade['A240']['tension_limit'])
    steel_c = np.where(ctx.long,grade['A400']['compression_limit'],grade['A240']['compression_limit'])
    rows = []
    try:
        for field in prefix:
            ctx.ResponseTest(field,True)
        for i,(field,factor,point) in enumerate(zip(fields,factors,accepted),1):
            assert factor == point['factor']
            residual, errors, forces, _ = ctx.EvaluateTest(field,factor,np.zeros(6),load,control,point['target'],0.)
            np.testing.assert_allclose(errors,point['errors_MPa'],atol=1.e-9,rtol=0.)
            np.testing.assert_allclose(forces,point['resultants_N_Nmm'],atol=1.e-6,rtol=1.e-14)
            assert max(max(errors),max(abs(residual))) <= record['strict_tolerance_MPa']
            matrix = np.zeros((61,61))
            matrix[:60,:60] = tangent(ctx,field)
            matrix[:60,-1],matrix[-1,:56] = load_column,30000.*control[:56]
            weights = np.linalg.solve(matrix.T,rhs)
            denominator = abs(matrix).T @ abs(weights) + abs(rhs)
            backward = float(np.max(abs(matrix.T @ weights - rhs)/np.maximum(denominator,np.finfo(float).tiny)))
            assert backward < 1.e-9
            steel_strain = np.einsum('spcd,d,pc->sp',ctx.op[:,concrete_count:],field,ctx.axis[concrete_count:])
            utilization = float(np.max(abs(steel_strain)/np.where(steel_strain >= 0.,steel_t,steel_c)))
            assert abs(utilization - point['max_steel_use']) < 1.e-12 and utilization <= 1.
            uncertainty = float(np.sum(abs(weights))*max(record['strict_tolerance_MPa'],float(max(abs(residual))))
                                + 2.e-12*(1.+abs(factor)))
            rows.append(dict(step=i,factor=float(factor),coordinate=point['target'],force_errors_MPa=errors.tolist(),
                             l1_lambda_sensitivity=float(np.sum(abs(weights))),lambda_uncertainty=uncertainty,
                             lower=factor-uncertainty,upper=factor+uncertainty,adjoint_backward=backward,steel_use=utilization))
            if i < len(accepted):
                ctx.ResponseTest(field,True)
        ctx.ResponseTest(fields[-1])
        count = len(ctx.coords)
        limits = np.array([ctx.ops.NDTest('GetResponse',side*count+p+1,'equivalentTotalStrain')
                           for side in range(3) for p in range(concrete_count)]).reshape(3,concrete_count,2)
        assert np.isfinite(limits).all()
    finally:
        ctx.CloseTest()
    top = int(np.argmax(factors))
    peak = rows[top]
    maxima = [j for j in range(1,len(rows)-1) if rows[j]['lower'] > max(rows[j-1]['upper'],rows[j+1]['upper'])]
    drops = [j for j in range(top+1,len(rows)) if rows[j]['upper'] <= .95*peak['lower']]
    separating_drop = (peak['lower']-rows[-1]['upper'])/peak['lower']
    report = dict(trajectory=args.trajectory.name,trajectory_sha256=hashlib.sha256(args.trajectory.read_bytes()).hexdigest(),
                  fields_sha256=hashlib.sha256(args.trajectory.with_suffix('.npz').read_bytes()).hexdigest(),
                  initial_prefix=12,strict_bound_MPa=record['strict_tolerance_MPa'],dense_concrete_points=concrete_count,
                  dense_boundary_points=dense['dense_boundary_points'],dense_operator_sha256=dense['merged_SHA256'],
                  checked_states=len(rows),records=rows,peak_step=top+1,sampled_peak=peak['factor'],
                  separated_internal_peaks_1based=[i+1 for i in maxima],first_separated_peak_is_sample_max=bool(maxima and maxima[0]==top),
                  earliest_5percent_drop_step=drops[0]+1 if drops else None,endpoint_drop_lower_fraction=float(separating_drop),
                  endpoint_steel_history_max=max(row['steel_use'] for row in rows),endpoint_Xc_history_max=float(limits[:,:,1].max()),
                  endpoint_dense_compression_use=float(limits[:,:,1].max()/compression_limit),compression_limit=compression_limit,
                  uncertainty_type='local first-order bound for specified residual norm',
                  verified_peak_scope='sampled trajectory from recorded prefix; discretization and cold workbook are separate',
                  global_capacity_confirmed=False)
    args.output.write_text(json.dumps(report,indent=2,allow_nan=False)+'\n',encoding='utf-8')


def TestMain():
    """Защищает архив входов и ограничивает повтор одного пути собственным процессом и временем."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case',type=Path,required=True)
    parser.add_argument('--dense',type=Path,required=True)
    parser.add_argument('--trajectory',type=Path,required=True)
    parser.add_argument('--output',type=Path,required=True)
    parser.add_argument('--helpers',type=Path,default=Path('tmp/material-consistency'))
    parser.add_argument('--worker',action='store_true',help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.worker:
        try:
            TestInspect(args)
        except Exception:
            args.output.with_suffix('.error.txt').write_text(traceback.format_exc(),encoding='utf-8')
            raise
        return
    if args.output.exists():
        raise FileExistsError(args.output)
    guard = run_path(str(Path(__file__).with_name('Test-CoupledMaterialPartition.py')))['TestFreeMemory']
    reserve = guard()
    started = perf_counter()
    run = subprocess.run([sys.executable,'-B',__file__,*sys.argv[1:],'--worker'],timeout=120,
                         creationflags=subprocess.CREATE_NO_WINDOW,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
    if run.returncode:
        raise SystemExit(run.returncode)
    record = json.loads(args.output.read_bytes())
    record['process'] = dict(exit_code=run.returncode,wall_s=perf_counter()-started,hard_limit_s=120,memory_at_start=reserve)
    args.output.write_text(json.dumps(record,indent=2,allow_nan=False)+'\n',encoding='utf-8')
    print(record['sampled_peak'],record['first_separated_peak_is_sample_max'],record['earliest_5percent_drop_step'])


if __name__ == '__main__':
    TestMain()
