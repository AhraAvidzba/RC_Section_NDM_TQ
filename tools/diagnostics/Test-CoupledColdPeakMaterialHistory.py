"""ДЛЯ ТЕСТОВ. Проверяет каждый принятый шаг холодного НДС в исходном материале OpenSees на плотной границе."""

import argparse
from concurrent.futures import ThreadPoolExecutor
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
from time import perf_counter
import traceback


def TestMaterialBlock(folder, path_id, first, last):
    """Независимые материальные точки проходят всю собственную историю в исходном порядке."""
    import numpy as np
    import openseespy.opensees as ops
    import openseespywin.opensees as native

    assert ops.NDTest is native.NDTest and ops.version() == '3.8.0'
    contract = json.loads((folder / 'Contract.json').read_bytes())
    assert contract['integration_mode'] == 'native_single_update_working'
    args = [contract['concrete_E_MPa'], contract['poisson']]
    for branch, nodes in contract['uniaxial_tables'].items():
        for column, quantity in enumerate(('e', 's', 'd')):
            args.extend(['-' + branch + quantity, *(node[column] for node in nodes)])
    with np.load(folder / f'{path_id}.npz', allow_pickle=False) as archive:
        values = archive['strains'][:, first:last]
    ops.wipe()
    ops.model('basic', '-ndm', 3, '-ndf', 3)
    ops.logFile(os.devnull, '-noEcho')
    try:
        size = last - first
        for tag in range(1, size + 1):
            ops.nDMaterial('ASDConcrete3D', tag, *args, '-tangent')
        old = np.zeros((size, 2))
        local = np.zeros((len(values), 2))
        min_change = 0.
        for i, step in enumerate(values):
            new = np.empty_like(old)
            for tag, strain in enumerate(step, 1):
                xx, yy, zz, xy, xz, yz = strain
                ops.NDTest('SetStrain', tag, xx, yy, zz, xy, yz, xz)
                new[tag-1] = ops.NDTest('GetResponse', tag, 'equivalentTotalStrain')
                ops.NDTest('CommitState', tag)
            assert np.isfinite(new).all()
            local[i] = new.max(axis=0)
            min_change = min(min_change, float((new-old).min()))
            old = new
        report = dict(path=path_id, first=first, last=last, max_Xt_Xc_per_step=local.tolist(),
                      min_pointwise_change=min_change, checked_location_steps=len(values)*size)
        (folder / f'{path_id}_{first}.json').write_text(json.dumps(report, allow_nan=False), encoding='utf-8')
    finally:
        ops.wipe()


def TestWholeHistory(args):
    import numpy as np

    base = run_path(str(Path(__file__).with_name('Test-CoupledColdPeakBoundary.py')))
    memory = run_path(str(Path(__file__).with_name('Test-CoupledMaterialPartition.py')))['TestFreeMemory']
    previous = json.loads(args.endpoint.read_bytes())
    fields = json.loads(args.fields.read_bytes())
    assert previous['verified'] and previous['source_capture_sha256'] == fields['source_capture_sha']
    assert previous['fields_sha256'] == base['TestDigest'](args.fields.with_suffix('.npz'))
    selection = json.loads((args.dense / 'DenseOperatorSelection.json').read_bytes())
    read = run_path(str(args.helpers / 'Check-TestHardHalfSteps.py'))['TestOperators']
    operator = args.dense / 'Native/MainCapacity.Operators.csv'
    assert base['TestDigest'](operator) == selection['merged_SHA256']
    count = selection['dense_concrete_points']
    _, _, _, _, _, _, B, gradient = read(operator, 60, count + selection['steel_points'])
    kinematics = np.array([B[:count] + side * .001 * gradient[:count] for side in (-1, 0, 1)])
    working = args.helpers / args.output.stem
    working.mkdir(exist_ok=False)
    (working / 'Contract.json').write_bytes((args.case / 'Input/MaterialContract.json').read_bytes())
    meta = {}
    for row in fields['summary']:
        key = str(row['resolution'])
        name = fields['records'][key][-1]['name']
        prefix, final, _, _, _, _, _ = base['TestReadColdState'](args, name)
        path = [*prefix, final]
        strain = np.asarray([np.einsum('spcd,d->spc', kinematics, state).reshape(-1, 6) for state in path])
        np.savez(working / f'{key}.npz', strains=strain)
        peak_name = row['peak']['archived_name']
        peak_prefix, peak_field, _, _, _, _, _ = base['TestReadColdState'](args, peak_name)
        peak_index = len(peak_prefix)
        assert np.array_equal(path[:peak_index], peak_prefix) and np.array_equal(path[peak_index], peak_field)
        meta[key] = dict(end=name, peak=peak_name, peak_step=peak_index+1, count=len(path))

    # Ограничиваем число текстовых NDTest GetResponse в одном процессе, исключая накопление накладных расходов потока OpenSees.
    size = 48
    rounds = [(key, first, min(first+size, 3*count)) for key in meta for first in range(0, 3*count, size)]
    env = os.environ.copy()
    env['PYTHONPATH'] = os.pathsep.join([str(Path(sys.prefix) / 'Lib/site-packages'), env.get('PYTHONPATH', '')])

    def TestRun(item):
        key, first, last = item
        memory()
        command = [sys._base_executable, '-B', __file__, '--block', str(working), key, str(first), str(last)]
        job = subprocess.run(command, env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                             timeout=60, creationflags=subprocess.CREATE_NO_WINDOW)
        dest = working / f'{key}_{first}.json'
        if job.returncode != 0:
            raise RuntimeError(f'{key} {first} {last}: ' + dest.with_suffix('.log').read_text(encoding='utf-8'))
        result = json.loads(dest.read_bytes())
        assert result['path'] == key and result['first'] == first and result['last'] == last
        return result

    start = perf_counter()
    with ThreadPoolExecutor(max_workers=2) as pool:
        blocks = list(pool.map(TestRun, rounds))
    for key, path in meta.items():
        selected = [r for r in blocks if r['path'] == key]
        assert selected[0]['first'] == 0 and selected[-1]['last'] == 3*count
        assert all(left['last'] == right['first'] for left, right in zip(selected, selected[1:]))
        measures = np.amax([r['max_Xt_Xc_per_step'] for r in selected], axis=0)
        assert measures.shape == (path['count'], 2)
        witnesses = {r['capture']:r for r in previous['results']}
        for step, node in [(path['peak_step']-1, path['peak']), (-1, path['end'])]:
            ref = witnesses[node]
            np.testing.assert_allclose(measures[step], [ref['final_Xt'], ref['final_Xc']], atol=1e-14, rtol=0.)
        limit = witnesses[path['peak']]['compression_limit']
        path.update(max_Xt_Xc_per_step=measures.tolist(), max_compression_use=float(measures[:, 1].max()/limit),
                    min_pointwise_change=min(r['min_pointwise_change'] for r in selected),
                    checked_location_steps=sum(r['checked_location_steps'] for r in selected))
        assert path['max_compression_use'] < 1. and path['min_pointwise_change'] >= -1.e-14
    data = dict(verified=True, histories=meta, stations=3, force_points=selection['force_points'],
                dense_boundary_points=selection['dense_boundary_points'], primary_model='OpenSees 3.8.0 ASDConcrete3D',
                whole_paths_from_virgin_state=True, independently_verified_endpoint_totals=True,
                source_capture_sha256=fields['source_capture_sha'], operator_sha256=selection['merged_SHA256'],
                material_sha256=base['TestDigest'](working/'Contract.json'), worker_groups=len(blocks), wall_s=perf_counter()-start)
    args.output.write_text(json.dumps(data, indent=2, allow_nan=False)+'\n', encoding='utf-8')
    print('Verified', sum(r['checked_location_steps'] for r in meta.values()), 'concrete location/step pairs.')


if __name__ == '__main__':
    if len(sys.argv) == 6 and sys.argv[1] == '--block':
        directory, path, first, last = Path(sys.argv[2]), sys.argv[3], int(sys.argv[4]), int(sys.argv[5])
        try:
            TestMaterialBlock(directory, path, first, last)
        except Exception:
            (directory / f'{path}_{first}.log').write_text(traceback.format_exc(), encoding='utf-8')
            raise
    else:
        parser = argparse.ArgumentParser(description=__doc__)
        for key in ('case', 'fields', 'dense', 'endpoint', 'output'):
            parser.add_argument('--' + key, type=Path, required=True)
        parser.add_argument('--helpers', type=Path, default=Path('tmp/material-consistency'))
        options = parser.parse_args()
        if options.output.exists():
            raise FileExistsError(options.output)
        TestWholeHistory(options)
