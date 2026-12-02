"""Контроль сильного хомута при шести пропорциональных усилиях на 225 силовых точках."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic
from zipfile import ZipFile

import numpy as np


TOOLS = Path(__file__).resolve().parent
ROOT = TOOLS.parents[1]
ARCHIVE = ROOT/'docs/reports/Coupled6DHoopMaterialD8S37.5_2026-12-01.zip'
READ = run_path(str(TOOLS/'Test-CoupledArchivedDirections.py'))
CONTROL = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))
MINIMAX = run_path(str(TOOLS/'Test-CoupledMyMinimaxCompression.py'))


def prepare(folder, cold, archive_path):
    """Берёт операторы для фактического шага хомута и проверяет усилия по каталогу регрессии."""
    audit = json.loads(archive_path.with_suffix('.json').read_bytes())
    assert hashlib.sha256(archive_path.read_bytes()).hexdigest().upper() == audit['archive_sha256']
    fixture = folder/'Fixture'
    (fixture/'Reference').mkdir(parents=True)
    with ZipFile(ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip') as archive:
        for name in archive.namelist():
            if name == 'Full/Fixture/Scope.npz' or name.startswith('Full/Fixture/NativeAudit/') and name.endswith('.py'):
                target = fixture/name.removeprefix('Full/Fixture/')
                target.parent.mkdir(exist_ok=True)
                target.write_bytes(archive.read(name))
    with ZipFile(archive_path) as archive:
        (fixture/'Reference/Operators.csv').write_bytes(archive.read('Cold/Native/MainCapacity.Operators.csv'))
        (fixture/'MaterialContract.json').write_bytes(archive.read('Cold/Input/MaterialContract.json'))
        steel = json.loads(archive.read('Cold/Input/SteelContract.json').decode('utf-8-sig'))
        header, offset, direction, trace, fields = READ['TestReadReference'](archive.read('Cold/Native/'+audit['history_file']))
        _, limit, _, _ = struct.unpack('<iddi', archive.read('Cold/Input/PhysicalLimits.bin'))
    assert tuple(header[:3]) == (60, 309, 289) and limit == .0035
    if cold is not None:
        assert json.loads((cold/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
        cases = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases']
        case = cases['All6' if audit['spacing_mm'] == 37.5 else 'All6Hoop']
        direction = np.array(case['loads'], dtype=float)
        expected = struct.pack('<6dii5d', *direction, case['path'], case['order'], audit['hoop_diameter_mm'],
                               case.get('spacing_mm', 37.5), 0., 0., 0.)
        assert (cold/'Input.bin').read_bytes() == expected and not (cold/'Limits.bin').exists()
        fields = READ['TestReadMatrix'](cold/'History.bin', 60)
        trace = READ['TestReadMatrix'](cold/'LoadTrace.bin', 2)
    model = CONTROL['TestFrozenASDReference'](fixture, concrete_count=int(header[2]), compression_limit=limit, history=(fields, trace))
    assert np.count_nonzero(model.coords[:model.nc, 2]) == 225 and np.all(offset == 0.)
    model.direction = direction
    model.offset = offset
    for bars, name in ((model.long, 'A400'), (~model.long, 'A240')):
        grade = steel['grades'][name]
        model.fyt[:, bars] = grade['tension_yield_MPa']
        model.fyc[:, bars] = grade['compression_yield_MPa']
        assert grade['compression_limit'] == (.018 if name == 'A400' else .02)
        assert grade['tension_limit'] == (.025 if name == 'A400' else .02)
    model.state = model.kernel.InitialTest((3, len(model.coords)))
    model.plastic = np.zeros((3, 20))
    model.back = np.zeros_like(model.plastic)
    return model


def check_point(native, model, field, factor):
    """Проверяет пробное состояние двумя реализациями до записи истории обеих моделей."""
    _, errors, actual, native_stress = native.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
    _, dense_errors, bound, concrete, steel, _ = model.TestEvaluate(field, factor)
    dense_stress, _, _ = model.TestResponse(field)
    gap = float(np.max(abs(dense_stress-native_stress)))
    if not np.all(np.isfinite(np.r_[errors, dense_errors, actual, bound, concrete, steel, gap, factor])):
        raise ValueError('Неконечное число при независимой проверке равновесия или напряжений.')
    if max(max(errors), max(dense_errors)) > bound or max(concrete, steel) > 1. or gap > 1.e-6:
        raise ValueError(f'Проверка поля не пройдена: {factor}, {errors}, {dense_errors}, {bound}, {concrete}, {steel}, {gap}')
    return dict(factor=float(factor), compression_use=concrete, steel_use=steel,
                forces=actual.tolist(), residual_MPa=float(max(errors)), bound_MPa=float(bound), stress_difference_MPa=gap)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--cold', type=Path, help='Каталог нового холодного All6, по умолчанию используется архивная история.')
    parser.add_argument('--seconds', type=float, default=120.)
    parser.add_argument('--step', type=float, default=.000035)
    parser.add_argument('--replay-hoop', action='store_true', help='Проверить только сохранённую историю полного All6 с шагом хомута 150 мм.')
    args = parser.parse_args()
    if args.replay_hoop and args.cold is None:
        parser.error('Для проверки хомута требуется каталог фактических полей --cold.')
    if not 0. < args.seconds <= 240. or not 0. < args.step <= .0035:
        parser.error('Для исследовательского продолжения требуются положительные время до 240 с и шаг до 0,0035.')
    args.out.mkdir(parents=True, exist_ok=False)
    archive_path = ARCHIVE.with_name('Coupled6DHoopMaterialD8S150Q0.5_2026-12-01.zip') if args.replay_hoop else ARCHIVE
    model = prepare(args.out, args.cold, archive_path)
    native = CONTROL['TestCreateNativeContext'](model, 0, args.out)
    proof = dict(reference=archive_path.name, cold_source=str(args.cold) if args.cold else 'archived',
                 prefix=[], extension=[], attempts=[], material_reached=False, cold_vba_limit_confirmed=False)
    fields, factors = [], []
    try:
        assert np.array_equal(model.op, native.op) and np.array_equal(model.fyt, native.fy_t)
        for field, (_, factor) in zip(model.fields, model.trace, strict=True):
            proof['prefix'].append(check_point(native, model, field, factor))
            native.ResponseTest(field, True)
            model.TestResponse(field, True)
        if args.replay_hoop:
            proof['replay_only'] = True
            return
        anchor, factor = model.fields[-1], model.trace[-1, 1]
        previous = proof['prefix'][-1]
        metric = MINIMAX['CORNER']['TestMetric'](model)
        basis = MINIMAX['CORNER']['TestEquilibriumTangent'](model, metric).basis
        step = args.step
        start = monotonic()
        while monotonic()-start < args.seconds:
            raw = model.TestRawCompression(anchor)[:, :model.nc]
            point = np.unravel_index(raw.argmax(), raw.shape)
            target = min(raw[point]+step, .995*model.compression_limit)
            if target <= raw[point]+1.e-10:
                break
            solver = MINIMAX['TestMinimax'](model, basis, anchor, factor, target, target-raw[point], point)
            solution, info, iterations = solver.TestSolve(min(start+args.seconds, monotonic()+20.))
            proof['attempts'].append(dict(target=float(target), point=int(point[1])+1, station=int(point[0])-1,
                                          accepted=solution is not None, result=info, iterations=iterations))
            if solution is None:
                step *= .5
                if step < args.step/32:
                    break
                continue
            field, factor = solution
            row = check_point(native, model, field, factor)
            if row['compression_use'] >= .99 and row['compression_use'] > previous['compression_use']:
                endpoint = MINIMAX['TestTerminalSensitivity'](model, field, factor, row['compression_use'], previous)
                # Уточнение выполняется от той же принятой истории, до записи конечного поля.
                proof['terminal_trials'] = [endpoint]
                for _ in range(3):
                    if endpoint['local_accuracy_passed'] or monotonic() >= start+args.seconds:
                        break
                    ratio = endpoint['required_lambda_accuracy']/endpoint['combined_lambda_estimate']
                    solution, info, iterations = solver.TestSolve(
                        min(start+args.seconds, monotonic()+20.), seed=(field, factor), score_limit=.7*ratio*info['score'])
                    proof['attempts'].append(dict(target=float(target), terminal_refinement=True,
                                                  accepted=solution is not None, result=info, iterations=iterations))
                    if solution is None:
                        break
                    candidate, multiplier = solution
                    checked = check_point(native, model, candidate, multiplier)
                    if checked['compression_use'] < .99 or checked['compression_use'] <= previous['compression_use']:
                        break
                    refined = MINIMAX['TestTerminalSensitivity'](model, candidate, multiplier, checked['compression_use'], previous)
                    proof['terminal_trials'].append(refined)
                    if refined['combined_lambda_estimate'] >= endpoint['combined_lambda_estimate']:
                        break
                    field, factor, row, endpoint = candidate, multiplier, checked, refined
                proof['endpoint'] = endpoint
                proof['material_reached'] = True
            native.ResponseTest(field, True)
            model.TestResponse(field, True)
            fields.append(field)
            factors.append(factor)
            proof['extension'].append(row)
            print(len(fields), factor, row['compression_use'], flush=True)
            if proof['material_reached']:
                break
            anchor, previous = field, row
            step = min(4*args.step, 1.5*step)
        proof['extension_seconds'] = monotonic()-start
    finally:
        native.CloseTest()
        (args.out/'Proof.json').write_text(json.dumps(proof, indent=2, allow_nan=False), encoding='utf-8')
        np.savez_compressed(args.out/'Fields.npz', fields=fields, factors=factors)
    print('Проверено полей', len(proof['prefix']), '+', len(fields), 'материал', proof['material_reached'], flush=True)


if __name__ == '__main__':
    main()
