"""ДЛЯ ТЕСТОВ. Сверяет два физических решения после поворота на 342 граничных точках и трёх станциях."""

import concurrent.futures
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import time
import traceback


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
REPORTS = ROOT / 'docs/reports'
BASE = run_path(str(HERE / 'Test-CoupledFullBranchDenseRestart.py'))
BENCH = BASE['bench']
LAB = BASE['prior']['scratch'] / 'H28ArcDenseBoundary_20261201'
REPORT = REPORTS / 'Coupled6DH28ArcBoundary_2026-12-01.json'
CASES = ('H28PseudoArc', 'H28ArcMaterialTangent')
DEPENDENCIES = [str(BASE['prior']['scratch'] / name)
                for name in ('CoupledEvidencePython', 'OpenSeesCoupled/Lib/site-packages')]
load, write, digest = (BASE[name] for name in ('load', 'write', 'sha'))


def report_path(case):
    return REPORTS / f'Coupled6D{case}_2026-12-01.json'


def prepare():
    """Восстанавливает все физические состояния из H28 один раз, затем вычисляет обе независимые пробы."""
    import numpy as np

    upstream = report_path('H28Projection')
    with np.load(upstream.with_suffix('.npz'), allow_pickle=False) as data:
        history = data['history_28_fields_and_lambda'][:, :60].copy()
    assert history.shape == (28, 60)
    operators_file = BASE['prior']['dense'] / 'Native/MainCapacity.Operators.csv'
    assert digest(operators_file) == load(report_path('ColdPeakCompleteMaterialHistory'))['operator_sha256']
    read_operators = run_path(str(BASE['tools'] / 'Check-TestHardHalfSteps.py'))['TestOperators']
    _, _, _, _, _, _, strain, gradient = read_operators(operators_file, 60, 587)
    operators = np.asarray([strain[:567] + station * .001 * gradient[:567] for station in (-1, 0, 1)])
    assert operators.shape == (3, 567, 6, 60)
    np.save(LAB / 'Operators.npy', operators)
    material = load(BASE['case'] / 'Input/MaterialContract.json')
    model_class = run_path(str(HERE / 'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
    assert load(BENCH['lab'] / 'All.json')['certified']
    model = model_class(operators, material, load(BENCH['lab'] / 'Adjusted.json'))
    for field in history:
        model.commit(model.evaluate(field))
    selected = dict(history=history, end_expected=model.measures)
    summary = {}
    for key, case in zip(('low', 'high'), CASES, strict=True):
        source = report_path(case)
        stored = load(source)
        assert stored['physical_history_count'] == len(history) and stored['number_of_trial_commits'] == 0
        assert stored['source_sha256'] == digest(upstream) and stored['source_npz_sha256'] == digest(upstream.with_suffix('.npz'))
        assert stored['status'] == 'strict_local_material_admissible_physical_root'
        trial = stored['physical_checks'][-1]
        assert trial['strict_equilibrium'] and trial['local']
        with np.load(source.with_suffix('.npz'), allow_pickle=False) as evidence:
            state = evidence[f"physical{len(stored['physical_checks']):02}_state"]
        assert state[-1] == trial['lambda_value']
        field = state[:60]
        selected[key + '_field'] = field
        selected[key + '_expected'] = model.evaluate(field)[-1]
        summary[key] = dict(case=case, factor=trial['lambda_value'], reported_steel_utilization=trial['steel_use'],
                            source_sha256=digest(source), fields_sha256=digest(source.with_suffix('.npz')))
    np.savez_compressed(LAB / 'Selected.npz', **selected)
    return dict(operators_SHA256=digest(operators_file), contract_sha256=digest(BASE['case'] / 'Input/MaterialContract.json'),
                frozen_history=upstream.name, fields=28, strength_points=225, boundary_points=342,
                concrete_locations=1701, stations=[-1, 0, 1], trial_commits=0, alternatives=summary)


def block(index):
    """Прямое воспроизведение материала OpenSees использует общий проверенный стенд граничных точек."""
    import numpy as np
    audit = BASE['audit']
    audit.__globals__.update(lab=LAB, bench=dict(create_materials=BENCH['create_materials'],
        archive=lambda: (np.load(LAB / 'Operators.npy', mmap_mode='r'), None)))
    audit(index)


def run():
    """Сверяет нативные исторические меры растяжения и сжатия каждого бетонного участка."""
    import numpy as np
    import struct

    resource = run_path(str(HERE / 'Test-CoupledSpatialContinuation.py'))
    assert resource['has_reserve'](resource['memory']()) and not REPORT.exists()
    LAB.mkdir(exist_ok=False)
    start = time.monotonic()
    evidence = prepare()
    env = dict(os.environ, PYTHONPATH=os.pathsep.join(DEPENDENCIES),
        OPENBLAS_NUM_THREADS='1', OMP_NUM_THREADS='1', PYTHONDONTWRITEBYTECODE='1')

    def execute(index):
        subprocess.run([sys.executable, '-B', __file__, str(index)], env=env, check=True,
                       timeout=max(1., 117. - (time.monotonic() - start)), creationflags=subprocess.CREATE_NO_WINDOW,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

    with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
        list(pool.map(execute, range(4)))
    groups = [load(LAB / f'Native{i}.json') for i in range(4)]
    assert sorted(p for group in groups for p in range(group['start_point'], group['end_point'] + 1)) == list(range(1701))
    limits_path = BASE['case'] / 'Input/PhysicalLimits.bin'
    _, compression, tension, _ = struct.unpack('<i2di', limits_path.read_bytes())
    assert compression > 0 and tension == 0
    for key, item in evidence['alternatives'].items():
        xt, xc = np.max([g['maxima'][key] for g in groups], axis=0)
        item.update(maximum_Xt=float(xt), maximum_Xc=float(xc), compression_utilization=float(xc / compression))
    max_error = max(value for group in groups for pair in group['errors'].values() for value in pair)
    passed = max_error < 1.e-11 and all(max(x['compression_utilization'],x['reported_steel_utilization']) < 1
                                        for x in evidence['alternatives'].values())
    evidence.update(accepted_history_commits_per_location=28, direct_response_groups=groups, max_measure_error=max_error,
                    compression_limit=compression, hard_tension_limit=tension, dense_material_verified=bool(passed),
                    wall_seconds=time.monotonic() - start)
    write(REPORT, evidence)
    if not passed:
        raise ValueError('Нативная проверка граничных материальных точек выявила расхождение.')
    print('Проверено 1701 положение для обоих вариантов, время', round(evidence['wall_seconds'], 2))


if __name__ == '__main__':
    sys.path[:0] = DEPENDENCIES
    try:
        if len(sys.argv) > 1:
            block(int(sys.argv[1]))
        else:
            run()
    except Exception:
        if LAB.exists():
            (LAB / ('error' + ''.join(sys.argv[1:]) + '.txt')).write_text(traceback.format_exc(), encoding='utf-8')
        raise
