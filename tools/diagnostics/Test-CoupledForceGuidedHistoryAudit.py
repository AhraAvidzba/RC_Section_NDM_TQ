"""ДЛЯ ТЕСТОВ: независимый повтор истории прямоугольного λ*Mx в нативном ASD и контроль всех бетонных точек."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


ROOT = Path(__file__).resolve().parents[2]


def TestMain():
    """Проверяет исходный префикс, реальные доли постоянной нагрузки, равновесие и предельную меру; NumFail не становится пределом."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--folder', type=Path, required=True)
    parser.add_argument('--exact-prefix', type=int, default=46)
    args = parser.parse_args()
    folder = args.folder
    if (folder/'Scope.npz').is_file():
        with np.load(folder/'Scope.npz') as data:
            scope = {name: data[name] for name in data.files}
        scope['nc'] = int(scope['nc'])
        scope['contract'] = json.loads((folder/'MaterialContract.json').read_bytes())
        scope['path'] = folder/'Reference'
        scope['values'] = [(kind, *row) for kind in ('T', 'C') for row in scope['curve_'+kind]]
        origin_sha = json.loads((folder/'Fixture.json').read_bytes())['origin_archive_sha256']
    else:
        scope, _, origin_sha = run_path(str(ROOT/'tools/diagnostics/Test-CoupledNativeMetricContinuation.py'))['TestInitialization']()
    dependencies = folder/'NativeAudit'
    if not dependencies.is_dir():
        dependencies = ROOT/'tmp/material-consistency'
    manual = not (folder/'LoadTrace.bin').is_file()
    if manual:
        history = np.load(folder/'SourceHistory.npy')
        packets = [np.fromfile(folder/f'ForceControl{phase}.bin', dtype='<f8') for phase in range(3)]
        assert all(len(packet) == 74 and packet[0] == 1. for packet in packets)
        fields = np.vstack((history[:, :60], packets[1][14:], packets[2][14:]))
        trace = np.vstack((scope['history'][:46, :2], [1., packets[1][1]], [1., packets[2][1]]))
        count = len(fields)
    else:
        raw = (folder/'History.bin').read_bytes()
        width, = struct.unpack_from('<i', raw)
        assert width == 60
        fields = np.frombuffer(raw, '<f8', offset=4).reshape(-1, width)
        raw = (folder/'LoadTrace.bin').read_bytes()
        count, = struct.unpack_from('<i', raw)
        trace = np.frombuffer(raw, '<f8', offset=4).reshape(count, 2)
    assert count == len(fields) and 2 <= args.exact_prefix <= min(count, len(scope['history']))
    np.testing.assert_array_equal(fields[:args.exact_prefix], scope['history'][:args.exact_prefix, 2:])
    np.testing.assert_array_equal(trace[:args.exact_prefix], scope['history'][:args.exact_prefix, :2])
    case = folder/'NativeIndependent'
    (case/'Native').mkdir(parents=True, exist_ok=True)
    (case/'Input').mkdir(exist_ok=True)
    (case/'Input/MaterialContract.json').write_text(json.dumps(scope['contract']), encoding='utf-8')
    (case/'Native/MainCapacity.Operators.csv').write_bytes((scope['path']/'Operators.csv').read_bytes())
    ctx = run_path(str(dependencies/'Native-TestASDForceContext.py'))['TestForceContext'](case, scope['nc'])
    ctx.fy_t = np.where(ctx.long[None, :], scope['fyt'], 240.)
    ctx.fy_c = np.where(ctx.long[None, :], scope['fyc'], 240.)
    ctx.H = 100./(1.-100./ctx.E)
    operators = np.array([scope['B']+side*.001*scope['slope'] for side in (-1, 0, 1)])
    steel_axes = ctx.axis[ctx.TestForcePointCount:]
    longitudinal = steel_axes[:, 2] == 1.
    compression_limit, tension_limit, concrete_limit = map(float, np.fromfile(folder/'Limits.bin', '<f8'))
    assert compression_limit > 0. and tension_limit > 0. and concrete_limit == .001
    prepared = {}
    for kind in ('T', 'C'):
        table = np.array([row[1:] for row in scope['values'] if row[0] == kind], float)
        for column, suffix in enumerate(('e', 's', 'q')):
            prepared[kind+suffix] = table[:, column].tolist()
        prepared[kind+'q'][0] = 0.
    kernel = run_path(str(dependencies/'TestASDClosedVectorKernel.py'))['TestASDClosedVectorKernel'](scope['contract'], prepared)
    state = kernel.InitialTest((3, len(scope['points'])))
    offset = np.array([-100000., 2.e6, 1.5e6, 1.105e6, 12000., -9000.])
    direction = np.array([0., -8.e6, 0., 0., 0., 0.])
    projection = np.zeros(60)
    if manual:
        movement = fields[45]-fields[44]
        projection = scope['metric']@movement/np.sqrt(movement@scope['metric']@movement)
        guide_advance = float(projection@(packets[0][14:]-fields[45]))
    rows = []
    for index, (field, (fraction, factor)) in enumerate(zip(fields, trace), 1):
        control_target = 0.
        control_projection = np.zeros(60)
        if manual and index > 46:
            control_projection = projection
            control_target = float(projection@fields[45])+(index-46)*guide_advance/2.
        _, errors, actual, _ = ctx.EvaluateTest(field, factor, fraction*offset, direction, control_projection, control_target, 0.)
        _, trial = kernel.SingleTest(operators@field, state)
        concrete_measure = trial[2][1, :, :scope['nc']]
        critical_station, critical_point = np.unravel_index(np.argmax(concrete_measure), concrete_measure.shape)
        use = float(concrete_measure[critical_station, critical_point])/concrete_limit
        strains = operators@field
        steel_strains = np.einsum('spc,pc->sp', strains[:, scope['nc']:], steel_axes)
        steel_limits = np.where(longitudinal[None, :], np.where(steel_strains < 0., compression_limit, tension_limit), .02)
        steel_use = np.abs(steel_strains)/steel_limits
        tolerance = .0001+.001*float(max(abs((ctx.L@(fraction*offset+factor*direction))[:56])))
        row = dict(index=index, offset_fraction=float(fraction), lambda_value=float(factor),
                   errors_MPa=errors.tolist(), tolerance_MPa=tolerance, concrete_use=use,
                   critical_concrete_point=int(critical_point)+1, critical_station=int(critical_station)-1,
                   longitudinal_use=float(steel_use[:, longitudinal].max()), hoop_use=float(steel_use[:, ~longitudinal].max()),
                   forces=actual.tolist(), passed=bool(max(errors) <= tolerance and use <= 1. and steel_use.max() <= 1.))
        if index > 46:
            movement = fields[index-2]-fields[index-3]
            tangent = scope['metric']@movement/np.sqrt(movement@scope['metric']@movement)
            difference = field-fields[index-2]
            advance = float(tangent@difference)
            distance = float(np.sqrt(max(0., difference@scope['metric']@difference)))
            row.update(directional_advance=advance, distance=distance, locality=distance/advance if advance else None)
        rows.append(row)
        ctx.ResponseTest(field, True)
        state = trial
    ctx.CloseTest()
    input_names = ('Input.bin', 'Limits.bin', 'SourceHistory.npy', 'SpatialArc.bin', 'ForceControl0.bin', 'ForceControl1.bin', 'ForceControl2.bin') if manual else ('Input.bin', 'Limits.bin', 'History.bin', 'LoadTrace.bin')
    proof = dict(records=rows, passed=all(row['passed'] for row in rows), exact_prefix_count=args.exact_prefix,
                 original_prefix_fields_and_loads_exact=True,
                 original_46_fields_and_loads_exact=bool(count >= 46 and np.array_equal(fields[:46], scope['history'][:46, 2:]) and np.array_equal(trace[:46], scope['history'][:46, :2])),
                 physical_limit_certified=False, origin_archive_sha256=origin_sha,
                 input_sha256={name: hashlib.sha256((folder/name).read_bytes()).hexdigest()
                               for name in input_names})
    reference_use = float(packets[2][3]) if manual else struct.unpack('<33d', (folder/'Result.bin').read_bytes())[20]
    proof['terminal_use_error_vs_vba'] = abs(rows[-1]['concrete_use']-reference_use)
    proof['passed'] = proof['passed'] and proof['terminal_use_error_vs_vba'] <= 1.e-10
    (folder/'NativeHistoryVerification.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    print(json.dumps({key: value for key, value in proof.items() if key != 'records'}, indent=2), flush=True)
    print('terminal', rows[-1], flush=True)
    if not proof['passed']:
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
