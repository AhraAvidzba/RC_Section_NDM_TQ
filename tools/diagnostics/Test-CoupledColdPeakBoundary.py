"""ДЛЯ ТЕСТОВ. Независимый повтор записанных пиков и концов спада на плотной границе бетона."""

import argparse
from concurrent.futures import ThreadPoolExecutor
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


def TestDigest(file):
    return hashlib.sha256(file.read_bytes()).hexdigest().upper()


def TestReadColdState(args, name):
    """Связывает набор полей с первичными записями VBA и первоначальной нагрузкой из книги."""
    import numpy as np

    read = run_path(str(args.helpers / 'TestFixedProjectionVBA.py'))['TestReadPacket']
    native = args.case / 'Native'
    table = json.loads(args.fields.read_bytes())
    capture = native / 'ArcControllerCapture.bin'
    assert TestDigest(capture) == table['source_capture_sha']
    stream = read(capture, b'NDMARCCTRL000001')
    assert len(stream) == 1 + 7 * int(stream[0][0])
    with np.load(args.fields.with_suffix('.npz'), allow_pickle=False) as pack:
        prefix, field, resultants, projection, info = (
            pack[f'{name}_{part}'] for part in ('prefix', 'field', 'resultants', 'projection', 'info'))
    matches = 0
    for pos in range(1, len(stream), 7):
        node, row, saved, _, _, details, raw_prefix = stream[pos:pos + 7]
        if int(node[1]) != 51 or f'r{int(node[2])}_p{int(node[3]):03d}' != name:
            continue
        for expected, observed in ((raw_prefix.reshape(-1, 60), prefix), (row, projection), (saved, field),
                                   (details, info), (node[9:15], resultants)):
            assert np.array_equal(expected, observed)
        assert node[4] == info[3] and info[8] != 0.
        matches += 1
    assert matches == 1
    history = read(native / 'MainCapacityHistory.bin', b'NDMMAINHIST00003')
    header, offset, direction = history[:3]
    size, *load, _ = struct.unpack('<i6di', (args.case / 'Input/CapacityLoad.bin').read_bytes())
    assert size == 6 and np.array_equal(direction, load) and not np.any(offset)
    assert header[0] == 60 and info[14] == len(prefix)
    if name == table['summary'][1]['peak']['archived_name']:
        assert np.array_equal(history[5:-2:2], prefix) and np.array_equal(history[-1], field)
        assert history[-2][1] == info[3]
    return prefix, field, resultants, projection, info, offset, direction


def TestReplay(args, name):
    """Сохраняет последовательность принятых состояний ASD, расширяя только нулевесовую границу."""
    import numpy as np

    prefix, field, resultants, projection, info, offset, direction = TestReadColdState(args, name)
    bounds = json.loads((args.dense / 'DenseOperatorSelection.json').read_bytes())
    operator = args.dense / 'Native/MainCapacity.Operators.csv'
    assert TestDigest(operator) == bounds['merged_SHA256']
    assert TestDigest(args.case / 'Native/MainCapacity.Operators.csv') == bounds['source_SHA256']
    assert bounds['source_force_steel_G_and_L_rows_unchanged'] and bounds['damage_history_not_interpolated']
    count = bounds['dense_concrete_points']
    force_count = bounds['force_points']
    _, compression_limit, tension_limit, _ = struct.unpack('<i2di', (args.case / 'Input/PhysicalLimits.bin').read_bytes())
    assert compression_limit > 0. and tension_limit == 0.
    make = run_path(str(args.helpers / 'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext']
    ctx = make(args.case, count, operator)
    try:
        ctx.ops.logFile(os.devnull, '-noEcho')
        grades = ctx.test_steel_contract['grades']
        tension = np.where(ctx.long, grades['A400']['tension_limit'], grades['A240']['tension_limit'])
        compression = np.where(ctx.long, grades['A400']['compression_limit'], grades['A240']['compression_limit'])
        assert np.all(ctx.weights[:force_count] > 0.) and np.all(ctx.weights[force_count:count] == 0.)
        max_steel = 0.
        concrete_tags = [side * len(ctx.coords) + point + 1 for side in range(3) for point in range(count)]
        for step, state in enumerate([*prefix, field]):
            if step < len(prefix):
                ctx.ResponseTest(state, True)
            else:
                residual, errors, actual, _ = ctx.EvaluateTest(state, info[3], offset, direction, projection, info[8], info[7])
                force_difference = np.max(abs(actual - resultants) / ctx.force_scales)
                assert max(max(errors), max(abs(residual)), force_difference) <= 1.e-6
            steel_strain = np.einsum('spcd,d,pc->sp', ctx.op[:, count:], state, ctx.axis[count:])
            utilization = abs(steel_strain) / np.where(steel_strain >= 0., tension, compression)
            assert np.isfinite(utilization).all()
            max_steel = max(max_steel, utilization.max())
        measures = np.array([ctx.ops.NDTest('GetResponse', tag, 'equivalentTotalStrain') for tag in concrete_tags])
        measures = measures.reshape(3, count, 2)
        assert np.isfinite(measures).all()
        station, point = np.unravel_index(measures[:, :, 1].argmax(), (3, count))
        steel_station, bar = np.unravel_index(utilization.argmax(), utilization.shape)
        assert measures[:, :, 1].max() <= compression_limit and max_steel <= 1.
        return dict(capture=name, factor=info[3], committed_prefix=len(prefix), control_target=info[8],
                    errors_weak_gauges_resultants_control_MPa=errors.tolist(), actual_N_Nmm=actual.tolist(),
                    signed_actual_minus_vba_N_Nmm=(actual - resultants).tolist(), max_difference_MPa=force_difference,
                    final_Xc=measures[:, :, 1].max(), final_Xt=measures[:, :, 0].max(),
                    compression_limit=compression_limit, final_compression_use=measures[:, :, 1].max() / compression_limit,
                    boundary_compression_use=measures[:, force_count:, 1].max() / compression_limit,
                    governing_station=int(station)-1, governing_point=int(point)+1, xy_mm=ctx.coords[point, :2].tolist(),
                    final_steel_use=utilization.max(), governing_steel_grade='A400' if ctx.long[bar] else 'A240',
                    signed_steel_strain=steel_strain[steel_station, bar], concrete_limit_sampling='endpoint',
                    max_path_steel_use=max_steel, force_concrete_points=force_count, boundary_points=count-force_count,
                    steel_points=len(ctx.long), stations=3, dense_operator_sha256=bounds['merged_SHA256'])
    finally:
        ctx.CloseTest()


def TestMain():
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ('case', 'fields', 'dense', 'output'):
        parser.add_argument('--' + key, type=Path, required=True)
    parser.add_argument('--helpers', type=Path, default=Path('tmp/material-consistency'))
    parser.add_argument('--capture')
    parser.add_argument('--worker-output', type=Path)
    args = parser.parse_args()
    if args.capture:
        if args.worker_output is None:
            parser.error('Для отдельного повтора нужен файл --worker-output')
        try:
            result = TestReplay(args, args.capture)
            args.worker_output.write_text(json.dumps(result, allow_nan=False), encoding='utf-8')
        except Exception:
            args.worker_output.with_suffix('.log').write_text(traceback.format_exc(), encoding='utf-8')
            raise
        return
    if args.output.exists():
        raise FileExistsError(args.output)
    table = json.loads(args.fields.read_bytes())
    check_memory = run_path(str(Path(__file__).with_name('Test-CoupledMaterialPartition.py')))['TestFreeMemory']
    working = args.helpers / args.output.stem
    working.mkdir(exist_ok=False)
    cases = []
    for row in table['summary']:
        mode = str(row['resolution'])
        cases.append((mode, 'peak', row['peak']['archived_name']))
        cases.append((mode, 'drop', table['records'][mode][-1]['name']))

    def TestRun(item):
        mode, role, name = item
        reserve = check_memory()
        start = perf_counter()
        output = working / (name + '.json')
        command = [sys._base_executable, '-B', __file__, *sys.argv[1:], '--capture', name, '--worker-output', str(output)]
        env = os.environ.copy()
        env['PYTHONPATH'] = os.pathsep.join([str(Path(sys.prefix) / 'Lib/site-packages'), env.get('PYTHONPATH', '')])
        try:
            job = subprocess.run(command, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=90,
                                 creationflags=subprocess.CREATE_NO_WINDOW, env=env)
            code = job.returncode
        except subprocess.TimeoutExpired:
            code = None
        result = dict(resolution=mode, endpoint=role, exit_code=code, wall_s=perf_counter()-start, maximum_audit_s=90,
                      free_ram_bytes=reserve.get('physical_available_bytes'), free_commit_bytes=reserve.get('commit_available_bytes'))
        if code == 0:
            result.update(json.loads(output.read_bytes()))
        elif output.with_suffix('.log').exists():
            result['diagnostic'] = output.with_suffix('.log').read_text(encoding='utf-8')
        return result

    with ThreadPoolExecutor(max_workers=2) as pool:
        results = list(pool.map(TestRun, cases))
    good = all(row['exit_code'] == 0 for row in results)
    report = dict(verified=good, source_capture_sha256=table['source_capture_sha'],
                  fields_sha256=TestDigest(args.fields.with_suffix('.npz')), results=results,
                  native_material='OpenSees 3.8.0 ASDConcrete3D', section_fields='VBA cold path',
                  first_peak_mode=True, material_limit_reached=False)
    args.output.write_text(json.dumps(report, indent=2, allow_nan=False) + '\n', encoding='utf-8')
    print('verified', good, [(r['endpoint'], r['exit_code']) for r in results])
    if not good:
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
