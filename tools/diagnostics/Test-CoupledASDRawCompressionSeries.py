"""ДЛЯ ТЕСТОВ: продолжает текущую меру сжатия на независимой копии точной истории и проверяет каждое принятое равновесие OpenSees."""
import argparse
import hashlib
from datetime import datetime
import json
import os
from pathlib import Path
from runpy import run_path
from time import monotonic
from uuid import uuid4
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc')


def TestResumeHistory(folder, prefix, seen=None, source=None):
    """Восстанавливает все звенья продолженного пути без потери промежуточной истории и циклических ссылок."""
    seen = set() if seen is None else seen
    key = str(folder.resolve())
    if key in seen:
        raise ValueError('Циклическая ссылка в истории исследовательского продолжения.')
    seen.add(key)
    proof = json.loads((folder/'Proof.json').read_bytes())
    assert proof['initial_prefix'] == prefix
    if source != proof.get('input_sha256'):
        raise ValueError('Исходные состояния, нагрузки или материалы продолжения различаются.')
    result = []
    if proof.get('resumed_path'):
        result.extend(TestResumeHistory(Path(proof['resumed_path']), prefix, seen, source))
    values = np.load(folder/'Accepted.npy')
    assert values.ndim == 2 and values.shape[1] == 61 and len(values) == proof['accepted_count'] and np.isfinite(values).all()
    result.extend(values)
    return result


def TestMain():
    """Не заменяет холодный VBA-поиск: исследует доступность равновесной ветви с неизменными материалами и явным управлением."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--increment', type=float, default=1.e-5)
    parser.add_argument('--seconds', type=float, default=240.)
    parser.add_argument('--prefix', type=int)
    parser.add_argument('--case', type=Path, help='Каталог записи холодного решения контрольного прямоугольника.')
    parser.add_argument('--fixture', type=Path, help='Каталог операторов и материалов этого контрольного сечения.')
    parser.add_argument('--out', type=Path, help='Новый каталог результатов.')
    parser.add_argument('--resume', type=Path)
    parser.add_argument('--predictor', action='store_true')
    parser.add_argument('--tangent', action='store_true', help='Собрать касательную из производных в материальных точках.')
    parser.add_argument('--minimax', action='store_true', help='Уточнить неудовлетворительную пробу по наибольшей проверяемой невязке.')
    args = parser.parse_args()
    assert 0. < args.seconds <= 240. and 0. < args.increment <= 1.e-4
    if (args.case is None) != (args.fixture is None):
        parser.error('Для другой нагрузки укажите одновременно --case и --fixture.')
    first = monotonic()
    work = args.out.resolve() if args.out else BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'RawCompressionSeries-'+uuid4().hex[:8])
    work.mkdir(parents=True, exist_ok=False)
    (work/'SeriesSource.py').write_bytes(Path(__file__).read_bytes())
    (work/'ControlSource.py').write_bytes((ROOT/'tools/diagnostics/Test-CoupledASDStrainControl.py').read_bytes())
    print(work, flush=True)
    api = run_path(str(ROOT/'tools/diagnostics/Test-CoupledASDStrainControl.py'))
    source = None
    if args.case is None:
        with ZipFile(ROOT/'tests/fixtures/CoupledForceGuidedMx_20261202.zip') as fixture:
            fixture.extractall(work/'Fixture')
        model = api['TestFrozenASDReference'](work/'Fixture')
        if args.prefix is None: args.prefix = 58
    else:
        reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledASDStepIntegration.py'))
        model, _, _ = reader['model_from_case'](args.case, args.fixture)
        paths = ('History.bin', 'LoadTrace.bin', 'Limits.bin', 'Input.bin', 'ReferenceSteel.bin', 'LambdaAccuracy.bin')
        source = {p: hashlib.sha256((args.case/p).read_bytes()).hexdigest() for p in paths}
        source.update({'fixture/'+p.relative_to(args.fixture).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest()
                       for p in sorted(args.fixture.rglob('*')) if p.is_file()})
        if args.prefix is None: args.prefix = len(model.trace)
    if not 2 <= args.prefix <= len(model.trace) or not np.all(model.trace[args.prefix-2:args.prefix, 0] == 1.):
        raise ValueError('Опорные состояния должны принадлежать участку с полностью приложенной постоянной нагрузкой.')
    model.TestReset(args.prefix)
    ctx = api['TestCreateNativeContext'](model, args.prefix, work)
    anchor, factor = model.anchor.copy(), model.factor
    previous_field = model.fields[args.prefix-2].copy()
    previous_factor = float(model.trace[args.prefix-2, 1])
    previous_coordinates = model.previous_state[2][1].copy()
    resumed = []
    if args.resume is not None:
        resumed = TestResumeHistory(args.resume, args.prefix, source=source)
        for candidate in resumed:
            previous_field, previous_factor = anchor.copy(), factor
            previous_coordinates = model.state[2][1].copy()
            ctx.ResponseTest(candidate[:60], True)
            model.TestResponse(candidate[:60], True)
            anchor, factor = candidate[:60].copy(), float(candidate[60])
    historical = model.state[2][1, :, :model.nc]
    station, point = map(int, np.unravel_index(np.argmax(historical), historical.shape))
    tangent = None
    if args.tangent:
        tangent_api = run_path(str(ROOT/'tools/diagnostics/Test-CoupledShearReturn.py'))
        tangent = tangent_api['TestCompressionTangent'](model, station, point)
    rows, accepted = [], []
    outcome = 'NumFail'
    step = args.increment
    proof = dict(kind='independent_raw_compression_series', input_sha256=source, initial_prefix=args.prefix, resumed_path=str(args.resume) if args.resume else None,
                 resumed_count=len(resumed), predictor=args.predictor, material_tangent=args.tangent, minimax=args.minimax,
                 point=point+1, station=station-1,
                 source_sha256={name: hashlib.sha256((work/name).read_bytes()).hexdigest() for name in ('SeriesSource.py', 'ControlSource.py')},
                 physical_limit_certified=False, cold_vba_limit_certified=False, records=rows)
    for iteration in range(128):
        remaining = args.seconds-(monotonic()-first)
        if remaining <= 0.:
            outcome = 'TimeLimit'
            break
        target = float(model.state[2][1, station, point])+step
        prediction = None
        progress = float(model.state[2][1, station, point])-float(previous_coordinates[station, point])
        if args.predictor and progress > 0.:
            ratio = step/progress
            prediction = np.r_[anchor+ratio*(anchor-previous_field), factor+ratio*(factor-previous_factor)]
        candidate, row = api['TestSolveRawControl'](model, anchor, factor, station, point, target, min(12., remaining),
                                                   initial=prediction, physical_tangent=tangent)
        remaining = args.seconds - (monotonic() - first)
        if args.minimax and candidate is not None and row['outcome'] != 'EquilibriumCandidate' and remaining >= 1.:
            previous = row
            candidate, row = api['TestMinimaxControl'](model, anchor, factor, station, point, target, candidate,
                                                       min(12., remaining))
            row['least_squares'] = previous
        row.update(iteration=iteration+1, target=target, step=step, accepted=False)
        if candidate is not None:
            np.save(work/f'Candidate{iteration+1}.npy', candidate)
        if row['outcome'] == 'EquilibriumCandidate':
            field, trial_factor = candidate[:60], float(candidate[60])
            _, errors, forces, _ = ctx.EvaluateTest(field, trial_factor, model.offset, model.direction, np.zeros(60), 0., 0.)
            row['native_errors_MPa'] = errors.tolist()
            row['native_forces'] = forces.tolist()
            if max(errors) > row['tolerance_MPa']:
                outcome = 'NativeEquilibriumRejected'
                rows.append(row)
                break
            if max(row['concrete_use'], row['steel_use']) > 1.:
                step *= .5
                row['reason'] = 'MaterialExceeded'
            else:
                row['accepted'] = True
                accepted.append(candidate.copy())
                previous_field, previous_factor = anchor.copy(), factor
                previous_coordinates = model.state[2][1].copy()
                ctx.ResponseTest(field, True)
                model.TestResponse(field, True)
                anchor, factor = field.copy(), trial_factor
                if max(row['concrete_use'], row['steel_use']) >= .99:
                    outcome = 'MaterialNeighborhoodReached'
                    rows.append(row)
                    break
                step = min(args.increment, step*1.25)
        else:
            step *= .5
        rows.append(row)
        proof.update(outcome=outcome, seconds=monotonic()-first, accepted_count=len(accepted))
        (work/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        if accepted:
            np.save(work/'Accepted.npy', np.array(accepted))
        print({key: row.get(key) for key in ('iteration', 'outcome', 'lambda_value', 'concrete_use', 'seconds', 'accepted')}, flush=True)
        if step < args.increment/16.:
            outcome = 'FiniteStepExhausted'
            break
    if accepted:
        np.save(work/'Accepted.npy', np.array(accepted))
        values = np.array([row[-1] for row in accepted])
        proof['accepted_maximum_lambda'] = float(values.max())
        proof['terminal_lambda'] = float(values[-1])
    proof.update(outcome=outcome, seconds=monotonic()-first, accepted_count=len(accepted))
    if accepted:
        coordinates = np.empty((3, model.nc, 2))
        saved_stderr = os.dup(2)
        try:
            with (work/'NativeCoordinateReadback.log').open('wb') as log:
                os.dup2(log.fileno(), 2)
                for side in range(3):
                    for p in range(model.nc):
                        coordinates[side, p] = ctx.ops.NDTest('GetResponse', int(side*len(model.coords)+p+1), 'equivalentTotalStrain')
        finally:
            os.dup2(saved_stderr, 2)
            os.close(saved_stderr)
        np.save(work/'NativeTerminalCoordinates.npy', coordinates)
        error = float(np.max(abs(coordinates[:, :, 1]-model.state[2][1, :, :model.nc])))
        proof['terminal_native_coordinate_error'] = error
        proof['terminal_native_concrete_use'] = float(coordinates[:, :, 1].max())/model.compression_limit
        proof['terminal_native_material_passed'] = bool(error < 1.e-10 and proof['terminal_native_concrete_use'] <= 1.)
        if not proof['terminal_native_material_passed']:
            proof['outcome'] = 'NativeMaterialRejected'
    (work/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    ctx.CloseTest()
    print('FINAL', {key: value for key, value in proof.items() if key != 'records'}, flush=True)
    if proof['outcome'] != 'MaterialNeighborhoodReached' or not proof.get('terminal_native_material_passed'):
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
