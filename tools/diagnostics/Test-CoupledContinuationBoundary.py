"""ДЛЯ ТЕСТОВ. Повторяет новые ветви NMTQ на независимом плотном наборе граничных точек."""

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


def TestHash(path):
    """Идентифицирует входы и поля каждого отдельного пути по сохранённым байтам."""
    return hashlib.sha256(path.read_bytes()).hexdigest()


def TestReplay(args, report_path):
    """Принимает только поля данной последовательности, сохраняя исходную историю в каждой новой точке."""
    import numpy as np
    case = args.case
    operator = args.dense / 'Native/MainCapacity.Operators.csv'
    selection = json.loads((args.dense / 'DenseOperatorSelection.json').read_bytes())
    source = case / 'Native/SourceOperators.csv'
    assert TestHash(operator) == selection['merged_SHA256'].lower()
    assert TestHash(source) == selection['source_SHA256'].lower()
    assert selection['source_force_steel_G_and_L_rows_unchanged'] and selection['dense_boundary_points'] == 342
    stored = json.loads(report_path.read_bytes())
    assert stored['input_sha256'][r'Native\SourceOperators.csv'] == TestHash(source)
    for path, digest in stored['input_sha256'].items():
        assert TestHash(case / path) == digest
    packed = (case / 'Input/PhysicalLimits.bin').read_bytes()
    count, compression_limit, tension_limit, tail = struct.unpack('<i2di', packed)
    assert count == 2 and tail == 0 and compression_limit > 0 and tension_limit == 0
    concrete_count = selection['dense_concrete_points']
    force_count = selection['force_points']
    ctx = run_path(str(args.helpers / 'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](
        case, concrete_count, operator)
    ctx.ops.logFile(os.devnull, '-noEcho')
    assert (np.count_nonzero(ctx.weights[:concrete_count]), len(ctx.long)) == (force_count, 20)
    cells = concrete_count + len(ctx.long)
    grades = ctx.test_steel_contract['grades']
    tension = np.where(ctx.long, grades['A400']['tension_limit'], grades['A240']['tension_limit'])
    compression = np.where(ctx.long, grades['A400']['compression_limit'], grades['A240']['compression_limit'])
    load = np.asarray(struct.unpack('<i6di', (case / 'Input/CapacityLoad.bin').read_bytes())[1:7])
    rows = []
    try:
        with (np.load(case / 'Native/PeakSnapshots.npz', allow_pickle=False) as captured,
              np.load(report_path.with_suffix('.npz'), allow_pickle=False) as saved):
            prefix = captured['case01_prefix'].reshape(-1, 60)
            assert len(prefix) == stored['initial_prefix'] == 12
            for field in prefix:
                ctx.ResponseTest(field, True)
            for index, row in enumerate(stored['records'], start=1):
                assert row['strict_equilibrium'] and row['material_admissible'] and row.get('accepted', True)
                key = f'probe{index:02}'
                field, factor = saved[key + '_state'][:60], float(saved[key + '_state'][-1])
                if row['origin'] == 'spatial':
                    projection = saved[key + '_control']
                    target = float(projection @ previous + row['requested_advance'])
                else:
                    phase = f'case{min(index, 3):02}'
                    projection, target = captured[phase + '_projection'], captured[phase + '_info'][8]
                _, errors, actual, _ = ctx.EvaluateTest(field, factor, np.zeros(6), load, projection, target, 0.)
                np.testing.assert_allclose(errors, row['errors_MPa'], atol=1.e-9, rtol=0.)
                np.testing.assert_allclose(actual, saved[key + '_resultants'], atol=1.e-6, rtol=1.e-14)
                strain = np.einsum('spcd,d->spc', ctx.op[:, concrete_count:], field)
                steel = np.einsum('spc,pc->sp', strain, ctx.axis[concrete_count:])
                usage = abs(steel) / np.where(steel >= 0., tension, compression)
                rows.append(dict(origin=row['origin'], lambda_value=factor, errors_MPa=errors.tolist(),
                                 maximum_steel_utilization=float(usage.max()), actual_resultants_N_Nmm=actual.tolist()))
                previous = field
                if index < len(stored['records']):
                    ctx.ResponseTest(field, True)
            # Считываем trial вслед за EvaluateTest. Повторное принятие конечного поля изменило бы историю ASD.
            coordinates = np.asarray([ctx.ops.NDTest('GetResponse', s*cells + p + 1, 'equivalentTotalStrain')
                                      for s in range(3) for p in range(concrete_count)]).reshape(3, concrete_count, 2)
            assert np.isfinite(coordinates).all()
            max_compression = np.unravel_index(coordinates[:, :, 1].argmax(), (3, concrete_count))
            section = dict(endpoint_compression_utilization=float(coordinates[:, :, 1].max()/compression_limit),
                           endpoint_dense_boundary_utilization=float(coordinates[:, force_count:, 1].max()/compression_limit),
                           endpoint_force_point_utilization=float(coordinates[:, :force_count, 1].max()/compression_limit),
                           endpoint_maximum_Xt=float(coordinates[:, :, 0].max()),
                           governing_compression_xy_mm=ctx.coords[max_compression[1], :2].tolist(),
                           governing_station=int(max_compression[0])-1,
                           governing_point_1based=int(max_compression[1])+1)
    finally:
        ctx.CloseTest()
    verified = (max(max(row['errors_MPa']) for row in rows) <= stored['strict_tolerance_MPa']
                and max(row['maximum_steel_utilization'] for row in rows) <= 1.
                and section['endpoint_compression_utilization'] <= 1.)
    return dict(report=report_path.name, report_sha256=TestHash(report_path),
                fields_sha256=TestHash(report_path.with_suffix('.npz')), dense_operator_sha256=TestHash(operator),
                concrete_points=concrete_count, boundary_points=selection['dense_boundary_points'], force_points=force_count,
                endpoint_coordinate_pairs=int(coordinates.size//2), prefix_commits=len(prefix),
                successful_equilibrium_and_material_checks=bool(verified), rows=rows, **section)


def TestMain():
    """Изолирует каждый путь в собственном процессе OpenSees, сохраняя незавершение при превышении бюджета."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', type=Path, required=True)
    parser.add_argument('--dense', type=Path, required=True)
    parser.add_argument('--helpers', type=Path, default=Path('tmp/material-consistency'))
    parser.add_argument('--reports', type=Path, nargs='+', required=True)
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--worker', action='store_true', help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.worker:
        try:
            row = TestReplay(args, args.reports[0])
            args.output.write_text(json.dumps(row, indent=2, allow_nan=False)+'\n', encoding='utf-8')
        except Exception:
            args.output.with_suffix('.error.txt').write_text(traceback.format_exc(), encoding='utf-8')
            raise
        return
    guard = run_path(str(Path(__file__).with_name('Test-CoupledMaterialPartition.py')))['TestFreeMemory']
    if args.output.exists():
        raise FileExistsError(args.output)
    folder = args.helpers / args.output.stem
    folder.mkdir()
    result = dict(status='running', strict_tolerance_MPa=1.e-6, paths=[], capacity_confirmed=False)
    def TestSave():
        temporary = args.output.with_suffix('.writing.json')
        temporary.write_text(json.dumps(result, indent=2, allow_nan=False)+'\n', encoding='utf-8')
        temporary.replace(args.output)
    TestSave()
    for source in args.reports:
        reserve = guard()
        start = perf_counter()
        destination = folder / source.name
        command = [sys.executable, '-B', __file__, '--case', str(args.case), '--dense', str(args.dense),
                   '--helpers', str(args.helpers), '--reports', str(source), '--output', str(destination), '--worker']
        try:
            child = subprocess.run(command, timeout=60, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                   creationflags=subprocess.CREATE_NO_WINDOW)
            row = dict(report=source.name, exit_code=child.returncode)
            if child.returncode == 0:
                row.update(json.loads(destination.read_bytes()))
            else:
                error = destination.with_suffix('.error.txt')
                row['error'] = error.read_text(encoding='utf-8') if error.exists() else 'worker exited without receipt'
        except subprocess.TimeoutExpired:
            row = dict(report=source.name, exit_code=None, timeout_seconds=60)
        row.update(elapsed_s=perf_counter()-start, memory_before=reserve)
        result['paths'].append(row)
        TestSave()
    result['status'] = 'verified' if all(r.get('successful_equilibrium_and_material_checks') for r in result['paths']) else 'incomplete'
    TestSave()
    print(result['status'], len(result['paths']))
    if result['status'] != 'verified':
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
