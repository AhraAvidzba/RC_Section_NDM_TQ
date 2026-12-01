"""Продолжает проверенную историю OpenSees с полевой либо совместной метрикой поля и нагрузки."""
import argparse
from datetime import datetime
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
from time import monotonic
from uuid import uuid4
from zipfile import ZipFile

import numpy as np
from scipy.optimize import least_squares


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc')
ORIGIN = BASE/'20261201-215353-ColdForceMx-77b516ae'


def TestInitialization():
    """Восстанавливает неизменную постановку из сохранённого сценария с проверкой его границы."""
    archive = ROOT/'docs/reports/Coupled6DMxArcAndClosedASD_2026-12-01.zip'
    with ZipFile(archive) as source:
        text = source.read('Reproduce/cold_rotate_after53.ps1').decode('utf-8-sig').replace('\r\n', '\n')
    code = text.split("@'\n", 1)[1].split('case=work/"RotateAfter53"', 1)[0]
    scope = {'__name__': 'TestFrozenMetricInitialization'}
    exec(compile(code, str(archive)+'::initialization', 'exec'), scope)
    return scope, code, hashlib.sha256(archive.read_bytes()).hexdigest()


def TestPrefix(scope):
    """Возвращает только принятые состояния префикса, включая ранее проверенный поворот."""
    states = [np.r_[row[2:], row[1]] for row in scope['history'][:44]]
    states.extend(np.load(ORIGIN/name) for name in (
        'IndependentRebase/anchor45.npy', 'IndependentRebase/trial_01_2.npy', 'IndependentTangent/trial_01_2.npy'))
    with np.load(ORIGIN/'Directional47/Trials.npz') as station:
        states.append(station['arc_0.04'])
    states.extend(np.load(ORIGIN/'ReducedAfter48/Accepted.npy'))
    states.extend(np.load(ORIGIN/'RotateAfter53/Accepted.npy'))
    states = np.array(states)
    assert states.shape == (68, 61) and abs(states[-1, -1]-14.698842607444687) < 1.e-12
    return states


def TestMain():
    """Исследует одну метрику отдельным процессом OpenSees и сохраняет все исходы, включая NumFail."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--mode', choices=('Field', 'Combined', 'Load'), required=True)
    parser.add_argument('--load-step', type=float, default=.015)
    parser.add_argument('--seconds', type=float, default=240.)
    args = parser.parse_args()
    if not 0 < args.seconds <= 240.:
        parser.error('Бюджет нового опыта должен быть положительным и не больше 240 с.')
    if not np.isfinite(args.load_step) or args.load_step <= 0.:
        parser.error('Начальный прирост нагрузки должен быть конечным и положительным.')
    started = monotonic()
    search_seconds = max(1., args.seconds-15.)
    folder = BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'Metric'+args.mode+'-'+uuid4().hex[:8])
    folder.mkdir()
    print(folder, flush=True)
    source, initializer, archive_sha = TestInitialization()
    (folder/'Initialization.py').write_text(initializer, encoding='utf-8')
    for sub in ('Input', 'Native'):
        (folder/sub).mkdir()
    (folder/'Input/MaterialContract.json').write_text(json.dumps(source['contract'], indent=2)+'\n', encoding='utf-8')
    (folder/'Native/MainCapacity.Operators.csv').write_bytes((source['path']/'Operators.csv').read_bytes())
    kernels = run_path(str(ROOT/'tmp/material-consistency/Native-TestASDForceContext.py'))
    ctx = kernels['TestForceContext'](folder, source['nc'])
    ctx.ops.logFile(str(folder/'NativeMessages.log'), '-noEcho')
    ctx.fy_t = np.where(ctx.long[None, :], source['fyt'], 240.)
    ctx.fy_c = np.where(ctx.long[None, :], source['fyc'], 240.)
    ctx.H = 100./(1.-100./ctx.E)
    metric = source['metric']
    history = TestPrefix(source)
    np.save(folder/'Prefix.npy', history)
    input_values = struct.unpack('<6dii5d', (source['path']/'Input.bin').read_bytes())
    load = np.array(input_values[:6])
    direction = np.zeros(6)
    direction[1] = load[1]
    offset = load-direction
    x, y = input_values[-2:]
    offset[1] += y*offset[0]
    offset[2] += x*offset[0]
    offset[3] += x*offset[5]-y*offset[4]
    steel_c, steel_t, concrete_limit = struct.unpack('<3d', (source['path']/'Limits.bin').read_bytes())

    # Полное независимое спектральное поле включает нулевые веса и не создаёт Response в горячем цикле OpenSees.
    all_operators = np.array([source['B']+side*.001*source['slope'] for side in (-1, 0, 1)])
    prepared = {}
    for kind in ('T', 'C'):
        table = np.array([row[1:] for row in source['values'] if row[0] == kind], float)
        for column, suffix in enumerate(('e', 's', 'q')):
            prepared[kind+suffix] = table[:, column].tolist()
        prepared[kind+'q'][0] = 0.  # Экспорт Stresses(0) содержит нижний уровень; исходный узел эффективной ветви остаётся нулём.
    vector_kernel = run_path(str(ROOT/'tmp/material-consistency/TestASDClosedVectorKernel.py'))['TestASDClosedVectorKernel'](
        source['contract'], prepared)
    shadow_state = vector_kernel.InitialTest((3, len(source['points'])))
    shadow_nominal = None
    command = ['ASDConcrete3D', 30000., .2]
    for kind, rows in source['contract']['uniaxial_tables'].items():
        for column, label in enumerate(('e', 's', 'd')):
            command.extend(['-'+kind+label, *(row[column] for row in rows)])
    command += ['-tangent']
    def TestUtilization(field, commit=False):
        """Проверяет все физические бетонные точки и оба знака деформаций продольной и поперечной стали."""
        nonlocal shadow_state, shadow_nominal
        nominal, state = vector_kernel.SingleTest(all_operators@field, shadow_state)
        usage = float(np.max(state[2][1, :, :source['nc']]))/concrete_limit
        if commit:
            shadow_state = state
            shadow_nominal = nominal
        strains = ctx.op@field
        bar = np.einsum('spc,pc->sp', strains[:, ctx.TestForcePointCount:], ctx.axis[ctx.TestForcePointCount:])
        limits = np.where(ctx.long[None, :], np.where(bar >= 0., steel_t, steel_c), .02)
        return max(usage, float(np.max(abs(bar)/limits)))

    for point in history:
        ctx.ResponseTest(point[:60], True)
        TestUtilization(point[:60], True)
    before, current = history[-2:].copy()
    distances = np.array([np.sqrt(max(0., d[:60]@metric@d[:60])) for d in np.diff(history[-5:], axis=0)])
    delta_lambda = abs(np.diff(history[-5:, -1]))
    ratios = distances[delta_lambda > 0.]/delta_lambda[delta_lambda > 0.]
    psi = float(np.median(ratios)) if args.mode == 'Combined' else 0.
    scale = np.r_[.001/np.max(abs(ctx.op), axis=(0, 1, 2))[:56], np.ones(5)]
    directions = (np.eye(61)*scale[None, :])[:60]
    load_column = -(ctx.L@direction)*np.r_[np.ones(56), np.full(4, 30000.)]
    zero = np.zeros(60)
    records, accepted = [], []
    outcome = 'NumFail'

    def TestSquare(delta):
        """Сохраняет одну неизменную метрику на весь новый опыт."""
        return max(0., float(delta[:60]@metric@delta[:60]+psi*psi*delta[-1]*delta[-1]))

    radius = args.load_step if args.mode == 'Load' else 1.55*np.sqrt(TestSquare(current-before))
    proof = dict(mode=args.mode, psi=psi, seconds_limit=args.seconds, search_seconds_limit=search_seconds, prefix_states=len(history),
                 prefix_sha256=hashlib.sha256((folder/'Prefix.npy').read_bytes()).hexdigest(),
                 initializer_archive_sha256=archive_sha, trials=records)

    def TestSave():
        """Записывает промежуточный журнал без объявления незавершённого опыта успешным."""
        proof.update(outcome=outcome, seconds=monotonic()-started, accepted_states=len(accepted))
        (folder/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        if accepted:
            np.save(folder/'Accepted.npy', np.array(accepted))

    def TestTravel(old, prior, rad):
        """Решает исходные 60 уравнений и квадратную дугу; направление прогнозирует численная нулевая мода."""
        if args.mode == 'Load':
            return TestLoad(old, prior, rad)
        local_started = monotonic()
        step = max(3.e-8, min(1.e-6, 1.e-6*rad/1.7e-8))
        progress = old-prior
        projection = np.r_[metric@progress[:60], psi*psi*progress[-1]]/np.sqrt(TestSquare(progress))
        best, last, last_result = None, None, None

        def TestForce(point):
            """Оставляет историю неподвижной при каждом запросе корректора."""
            if monotonic()-started > search_seconds or monotonic()-local_started > 14.:
                raise TimeoutError()
            return ctx.EvaluateTest(point[:60], point[-1], offset, direction, zero, 0., 0.)

        def TestJacobian(point):
            """Дифференцирует полную секционную систему, сохраняя точную колонку выбранного пути нагрузки."""
            columns = [(TestForce(point+d*step)[0][:60]-TestForce(point-d*step)[0][:60])/(2*step)
                       for d in directions]
            return np.column_stack((*columns, load_column*scale[-1]))

        def TestResidual(q):
            """Проверяет слабые уравнения, связи и шесть интегральных усилий отдельно от дуги."""
            nonlocal best, last, last_result
            if last is not None and np.array_equal(last, q):
                return last_result
            point = q*scale
            residual, errors, forces, _ = TestForce(point)
            control = (TestSquare(point-old)-rad*rad)/(2*rad)
            errors[-1] = 30000.*abs(control)
            if best is None or max(errors) < max(best[1]):
                best = (point.copy(), errors.copy(), forces.copy())
            last, last_result = q.copy(), np.r_[residual[:60], 30000.*control]
            return last_result

        def TestControlledJacobian(q):
            """Добавляет аналитическую производную фактически выбранной расширенной метрики."""
            point = q*scale
            delta = point-old
            row = 30000.*np.r_[metric@delta[:60], psi*psi*delta[-1]]/rad*scale
            return np.vstack((TestJacobian(point), row))

        reason = 'Time budget'
        try:
            _, singular, right = np.linalg.svd(TestJacobian(old), full_matrices=True)
            tangent = right[-1]*scale
            tangent /= np.sqrt(TestSquare(tangent))
            if projection@tangent < 0.:
                tangent *= -1.
            seed = old+rad*tangent
            fit = least_squares(TestResidual, seed/scale, jac=TestControlledJacobian, method='trf',
                                ftol=1.e-12, gtol=1.e-12, xtol=1.e-12, max_nfev=55)
            reason = fit.message
        except TimeoutError:
            pass
        if best is None:
            return None, dict(reason=reason, accepted=False)
        point, errors, forces = best
        delta = point-old
        actual = np.sqrt(TestSquare(delta))
        admissible = (max(errors) <= 1.e-6 and projection@delta >= .2*rad and
                      abs(actual-rad) <= min(1.e-10, .005*rad) and point[-1] > 0.)
        record = dict(lambda_value=point[-1], radius=rad, actual_radius=actual, advance=float(projection@delta),
                      errors_MPa=errors.tolist(), forces=forces.tolist(), accepted=bool(admissible), reason=reason,
                      seconds=monotonic()-local_started)
        if admissible:
            ctx.ResponseTest(point[:60])
            usage = TestUtilization(point[:60])
            record['material_utilization'] = usage
            if usage > 1.:
                record['accepted'] = False
        return point, record

    def TestLoad(old, prior, increment):
        """Ищет равновесие при большей фиксированной нагрузке; найденный корень сам по себе не подтверждает путь или пик."""
        local_started = monotonic()
        target_lambda = old[-1]+increment
        best, last, last_result = None, None, None

        def TestForce(q):
            """Сохраняет одну исходную материальную историю при всех итерациях фиксированной нагрузки."""
            nonlocal best, last, last_result
            if monotonic()-started > search_seconds or monotonic()-local_started > 14.:
                raise TimeoutError()
            if last is not None and np.array_equal(last, q):
                return last_result
            point = np.r_[q*scale[:60], target_lambda]
            residual, errors, forces, _ = ctx.EvaluateTest(point[:60], point[-1], offset, direction, zero, 0., 0.)
            if best is None or max(errors) < max(best[1]):
                best = (point.copy(), errors.copy(), forces.copy())
            last, last_result = q.copy(), residual[:60].copy()
            return last_result

        def TestNativeJac(q):
            """Использует реальные касательные OpenSees и независимую касательную стали."""
            TestForce(q)
            ctx.ResponseTest(q*scale[:60])
            return kernels['TestNativeJacobian'](ctx, q*scale[:60])*scale[None, :60]

        def TestDifferenceJac(q):
            """Проверяет полный разностный резерв, если нативная касательная не завершила поиск."""
            step = 1.e-6
            return np.column_stack([(TestForce(q+np.eye(60)[i]*step)-TestForce(q-np.eye(60)[i]*step))/(2*step)
                                    for i in range(60)])

        reason = 'Time budget'
        try:
            seed = old[:60]/scale[:60]
            initial_residual = TestForce(seed)
            correction = np.linalg.lstsq(TestNativeJac(seed), -initial_residual, rcond=1.e-12)[0]
            physical = np.r_[correction*scale[:60], 0.]
            field_level = np.sqrt(TestSquare(np.r_[old[:60], 0.]))
            distance = np.sqrt(TestSquare(physical))
            if distance > .25*field_level > 0.:
                correction *= .25*field_level/distance
            seed = seed+correction
            for jacobian in (TestNativeJac, TestDifferenceJac):
                fit = least_squares(TestForce, seed, jac=jacobian, method='trf',
                                    ftol=1.e-12, gtol=1.e-12, xtol=1.e-12, max_nfev=70)
                reason = fit.message
                if best is not None and max(best[1]) <= 1.e-6:
                    break
                if best is not None:
                    seed = best[0][:60]/scale[:60]
        except TimeoutError:
            pass
        if best is None:
            return None, dict(reason=reason, accepted=False)
        point, errors, forces = best
        admissible = max(errors) <= 1.e-6 and point[-1] > old[-1]
        record = dict(lambda_value=point[-1], requested_delta_lambda=increment,
                      physical_distance=np.sqrt(TestSquare(point-old)), errors_MPa=errors.tolist(),
                      forces=forces.tolist(), accepted=bool(admissible), reason=reason,
                      seconds=monotonic()-local_started, path_and_peak_not_certified=True)
        if admissible:
            ctx.ResponseTest(point[:60])
            usage = TestUtilization(point[:60])
            record['material_utilization'] = usage
            if usage > 1.:
                record['accepted'] = False
        return point, record

    try:
        for index in range(80):
            passed = False
            for attempt in range(4):
                point, record = TestTravel(current, before, radius)
                record.update(step=index+1, attempt=attempt+1)
                records.append(record)
                TestSave()
                if record['accepted']:
                    ctx.ResponseTest(point[:60], True)
                    TestUtilization(point[:60], True)
                    accepted.append(point)
                    before, current = current, point
                    radius *= 1.55
                    passed = True
                    print(index+1, current[-1], record['material_utilization'], record['seconds'], flush=True)
                    if record['material_utilization'] >= .99:
                        outcome = 'Material proximity witness; global peak not certified'
                    break
                radius *= .5
                if monotonic()-started > search_seconds:
                    break
            if outcome != 'NumFail' or not passed or monotonic()-started > search_seconds:
                break
        if monotonic()-started > search_seconds:
            outcome = 'Time budget; physical limit not certified'
        # Один окончательный нативный повтор всех физических точек проверяет независимый контроль границ.
        fields = np.vstack((history[:, :60], np.array(accepted)[:, :60])) if accepted else history[:, :60]
        native_coordinates = np.empty((2, 3, source['nc']))
        native_nominal = np.empty((3, source['nc'], 6))
        for side in range(3):
            for point in range(source['nc']):
                tag = 10001+side*source['nc']+point
                ctx.ops.nDMaterial(command[0], tag, *command[1:])
                for position, field in enumerate(fields):
                    xx, yy, zz, xy, xz, yz = all_operators[side, point]@field
                    ctx.ops.NDTest('SetStrain', tag, xx, yy, zz, xy, yz, xz)
                    if position < len(fields)-1:
                        ctx.ops.NDTest('CommitState', tag)
                native_coordinates[:, side, point] = ctx.ops.NDTest('GetResponse', tag, 'equivalentTotalStrain')
                native_nominal[side, point] = np.asarray(ctx.ops.NDTest('GetStress', tag))[[0, 1, 2, 3, 5, 4]]
        coordinate_error = np.max(abs(native_coordinates-shadow_state[2][:, :, :source['nc']]), axis=(1, 2))
        stress_error = float(np.max(abs(native_nominal-shadow_nominal[:, :source['nc']])))
        agreement = bool(coordinate_error[1] <= 1.e-10 and stress_error <= 1.e-7)
        proof['native_material_readback'] = dict(points=3*source['nc'], coordinate_error=coordinate_error.tolist(),
                                               stress_error_MPa=stress_error, matched=agreement,
                                               concrete_utilization=float(np.max(native_coordinates[1]))/concrete_limit)
        np.savez_compressed(folder/'NativeMaterialReadback.npz', coordinates=native_coordinates, nominal=native_nominal)
        if not agreement:
            outcome = 'Material readback mismatch; no physical limit claim'
        TestSave()
    finally:
        ctx.CloseTest()
    print(outcome, folder, flush=True)


def TestQuietWorker():
    """Сохраняет Python-диагностику, закрывая только шумный нативный stderr собственного дочернего процесса."""
    folder = BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'MetricWorker-'+uuid4().hex[:8])
    folder.mkdir()
    log = folder/'Worker.log'
    environment = dict(os.environ, NDM_METRIC_QUIET_WORKER='1')
    seconds = float(sys.argv[sys.argv.index('--seconds')+1]) if '--seconds' in sys.argv else 240.
    with log.open('wb') as stream:
        process = subprocess.Popen([sys.executable, *sys.argv], stdout=stream, stderr=subprocess.PIPE,
                                   env=environment, creationflags=subprocess.CREATE_NO_WINDOW)
        process.stderr.close()
        try:
            code = process.wait(timeout=seconds+30.)
        except subprocess.TimeoutExpired:
            process.kill()
            process.wait(timeout=10.)
            print('Own metric worker exceeded its process budget:', log)
            raise SystemExit(1)
    lines = log.read_text('utf-8', errors='replace').splitlines()
    visible = [line for line in lines if len(line) < 500 and not line.lstrip().startswith(
        ('NdMaterialOutput', 'matType =', 'matTag =', 'ResponseType '))]
    print('\n'.join(visible[-30:]))
    print('Worker exit:', code, 'log:', log)
    raise SystemExit(code)


if __name__ == '__main__':
    if os.environ.get('NDM_METRIC_QUIET_WORKER') == '1':
        sys.stderr = sys.stdout
        TestMain()
    else:
        TestQuietWorker()
