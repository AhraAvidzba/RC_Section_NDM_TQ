"""Проверяет продолжение по средней растягивающей координате ASD на контрольном прямоугольнике."""

import argparse
import hashlib
import json
import struct
from pathlib import Path
from runpy import run_path

import numpy as np
from scipy.optimize import least_squares, root


HERE = Path(__file__).resolve().parent
REFERENCE = run_path(str(HERE / 'Test-CoupledASDStrainControl.py'))
READER = run_path(str(HERE / 'Test-CoupledVBARawCompression.py'))
SHOULDERS = run_path(str(HERE / 'Test-CoupledPathPeakRefinement.py'))
TANGENT = run_path(str(HERE / 'Test-CoupledShearReturn.py'))['TestTangent']
METRIC = run_path(str(HERE / 'Test-CoupledSteelCorner.py'))['TestMetric']


def mean_tension(model, weights, state):
    """Средняя по площади бетона внутренняя координата растяжения в центральном сечении."""
    return float(weights @ state[2][0, 1, :model.nc])


def correct(model, weights, seed, factor, target, step):
    """Решает 60 уравнений равновесия и одно уравнение для приращения внутренней координаты."""
    scales = model.scale[:60]
    modulus = model.kernel.E
    load_column = -(model.L @ model.direction) * np.r_[np.ones(56), np.full(4, 30000.)]

    def residual(q):
        field = seed + scales*q[:60]
        equations, _, _, _, _, state = model.TestEvaluate(field, factor+q[-1])
        return np.r_[equations, modulus*(mean_tension(model, weights, state)-target)]

    def jacobian(q):
        field = seed + scales*q[:60]
        strains = model.op @ field
        columns = []
        delta = 2.e-10
        for perturbation in np.eye(6)*delta:
            plus = model.kernel.SingleTest(strains+perturbation, model.state)[1]
            minus = model.kernel.SingleTest(strains-perturbation, model.state)[1]
            columns.append((plus[2][0, 1, :model.nc]-minus[2][0, 1, :model.nc])/(2.*delta))
        derivative = np.einsum('p,cp,pcd->d', weights, columns, model.op[1, :model.nc])
        return np.vstack((np.column_stack((TANGENT(model, field)*scales, load_column)),
                          np.r_[modulus*derivative*scales, 0.]))

    solved = root(residual, np.zeros(61), jac=jacobian, method='hybr', options={'maxfev': 120, 'xtol': 1.e-10})
    errors = abs(residual(solved.x))
    if max(errors[:-1]) > 1.e-6 or errors[-1] > .001*modulus*step:
        solved = least_squares(residual, solved.x, jac=jacobian, x_scale='jac', max_nfev=100,
                               ftol=1.e-12, xtol=1.e-12, gtol=1.e-12)
    return seed+scales*solved.x[:60], float(factor+solved.x[60])


def interpolate_guide(coordinate, coordinates, fields, loads):
    """Интерполяция даёт только начальное приближение для исходных уравнений."""
    j = max(1, np.searchsorted(coordinates, coordinate))
    share = (coordinate-coordinates[j-1])/(coordinates[j]-coordinates[j-1])
    return fields[j-1]+share*(fields[j]-fields[j-1]), loads[j-1]+share*(loads[j]-loads[j-1])


def select_rising_interval(model, weights, fields, loads, drop):
    """Выбирает восходящий интервал с наибольшим принятым приростом средней координаты до наблюдаемой вершины."""
    try:
        _, peak, _ = SHOULDERS['drop_interval'](loads, drop)
    except ValueError:
        peak = int(loads[:, 1].argmax())
    model.TestReset(1)
    means = [mean_tension(model, weights, model.state)]
    for field in fields[1:peak+1]:
        _, state, _ = model.TestResponse(field, True)
        means.append(mean_tension(model, weights, state))
    increments = np.diff(means)
    eligible = [i for i in range(1, len(increments))
                if loads[i, 0] == loads[i+1, 0] == 1. and loads[i+1, 1] > loads[i, 1]
                and increments[i-1] > 0. and increments[i] > 0.]
    if not eligible:
        raise ValueError('Нет восходящего интервала с растущей материальной координатой при полной постоянной нагрузке.')
    index = max(eligible, key=lambda i: increments[i])
    return index+1, float(increments[index])


def run(case, fixture, out, start, step, count, project_equilibrium=False, bisections=0, guide=None,
        retry_predictors=False, auto_divisions=None):
    """Начинает со строго заданной истории. Только допустимые равновесия продвигают материал."""
    fields, loads, drop = SHOULDERS['read_history'](case)
    limits = struct.unpack('<3d', (case/'Limits.bin').read_bytes())
    if limits[:2] != (.018, .025):
        raise ValueError('Нужны контрольные пределы стали для заданного прямоугольника.')
    model = REFERENCE['TestFrozenASDReference'](fixture, history=(fields, loads), compression_limit=limits[2])
    READER['TestApplyInputPath'](model, case)
    READER['TestApplySteelReadback'](model, case)
    weights = model.coords[:model.nc, 2]
    if not np.isfinite(weights).all() or np.any(weights < 0.) or weights.sum() <= 0.:
        raise ValueError('Квадратура должна иметь неотрицательные веса и положительную площадь бетона.')
    weights = weights/weights.sum()
    if auto_divisions is not None:
        if auto_divisions < 1 or start is not None or step is not None:
            raise ValueError('Для автоматического выбора укажите только положительное число делений интервала.')
        start, interval = select_rising_interval(model, weights, fields, loads, drop)
        step = interval/auto_divisions
    if not 1 < start <= len(fields) or loads[start-1, 0] != 1.:
        raise ValueError('Нужен полный префикс постоянной нагрузки.')
    model.TestReset(start-1)
    previous_use = mean_tension(model, weights, model.state)
    current = fields[start-1].copy()
    model.TestResponse(current, True)
    initial = mean_tension(model, weights, model.state)
    increment = initial - previous_use
    if increment <= 0.:
        raise ValueError('Выбранный исходный шаг не увеличивал среднюю координату растяжения.')
    previous = fields[start-2]
    factor = float(loads[start-1, 1])
    prior_factor = float(loads[start-2, 1])
    highest = float(max(loads[:start, 1]))
    digest = hashlib.sha256()
    for name in ('Input.bin', 'Limits.bin', 'ReferenceSteel.bin'):
        digest.update((case/name).read_bytes())
    digest.update(fields[:start].tobytes())
    digest.update(loads[:start].tobytes())
    prefix_hash = digest.hexdigest()
    if guide is not None:
        saved = json.loads((guide/'Result.json').read_bytes())
        if saved['prefix_sha256'] != prefix_hash or saved['prefix_states'] != start:
            raise ValueError('Ориентир и расчёт должны начинаться с одной принятой истории и одного сечения.')
        solved = [r for r in saved['records'] if r['accepted']]
        guide_coordinates = np.array([initial, *(r['coordinate'] for r in solved)])
        guide_loads = np.array([factor, *(r['factor'] for r in solved)])
        guide_fields = np.vstack((current, np.load(guide/'Fields.npy', allow_pickle=False)))
        if len(guide_fields) != len(guide_coordinates) or np.any(np.diff(guide_coordinates) <= 0):
            raise ValueError('Повреждена последовательность полей ориентира.')
    metric = METRIC(model)
    accepted, records = [], []
    native = REFERENCE['TestCreateNativeContext'](model, start, out)
    try:
        pending = [(initial+i*step, 0) for i in range(count, 0, -1)]
        while pending:
            target, level = pending.pop()
            actual_coordinate = mean_tension(model, weights, model.state)
            requested = target-actual_coordinate
            if requested <= 0.:
                raise ValueError('Следующая цель должна увеличивать материальную координату.')
            multiplier = requested/increment
            secant = current + multiplier*(current-previous), factor + multiplier*(factor-prior_factor)
            guesses = [('secant', *secant)]
            if guide is not None and initial < target <= guide_coordinates[-1]:
                seed, predicted = interpolate_guide(target, guide_coordinates, guide_fields, guide_loads)
                guesses.insert(0, ('guide', seed, predicted))
                if retry_predictors:
                    old_field, old_factor = interpolate_guide(actual_coordinate, guide_coordinates, guide_fields, guide_loads)
                    guesses.append(('guide_increment', current+(seed-old_field), factor+(predicted-old_factor)))
            if retry_predictors:
                guesses.append(('current', current, factor))
            else:
                guesses = guesses[:1]
            for name, seed, predicted in guesses:
                field, trial = correct(model, weights, seed, predicted, target, requested)
                _, errors, tolerance, concrete, steel, state = model.TestEvaluate(field, trial)
                _, independent, _, _ = native.EvaluateTest(field, trial, model.offset, model.direction, np.zeros(60), 0., 0.)
                error = float(np.max(np.r_[errors, independent]))
                coordinate = mean_tension(model, weights, state)
                control_error = abs(coordinate-target)/requested
                advance = metric @ (field-current)
                incoming = metric @ (current-previous)
                denom = np.linalg.norm(advance)*np.linalg.norm(incoming)
                cosine = float(advance@incoming/denom) if denom else None
                allowed = .1*tolerance if project_equilibrium else min(1.e-6, .1*tolerance)
                accepted_step = bool(np.isfinite([trial, error, concrete, steel, control_error]).all() and
                                     trial >= 0. and error <= allowed and
                                     max(concrete, steel) <= 1. and coordinate > actual_coordinate and control_error <= .001)
                records.append(dict(probe=len(records)+1, depth=level, predictor=name, target=target, coordinate=coordinate,
                                    factor=trial, residual_MPa=error, tolerance_MPa=allowed, relative_control_error=control_error,
                                    concrete_use=concrete, steel_use=steel, tensor_cosine=cosine,
                                    tensor_advance=float(np.linalg.norm(advance)), accepted=accepted_step))
                if accepted_step:
                    break
            if not accepted_step:
                midpoint = actual_coordinate + requested/2.
                if level < bisections and actual_coordinate < midpoint < target:
                    pending.extend(((target, level+1), (midpoint, level+1)))
                    continue
                break
            model.TestResponse(field, True)
            native.ResponseTest(field, True)
            accepted.append(field)
            previous, current = current, field
            prior_factor, factor = factor, trial
            increment = coordinate-actual_coordinate
            highest = max(highest, factor)
            if factor <= (1.-drop)*highest:
                break
    finally:
        native.CloseTest()
    summary = dict(prefix_states=start, prefix_sha256=prefix_hash, initial_coordinate=initial, step=step, accepted=len(accepted),
                   bisections=bisections, guided=guide is not None, retry_predictors=retry_predictors,
                   project_equilibrium=project_equilibrium, auto_divisions=auto_divisions,
                   peak=highest, terminal=factor, actual_drop_percent=100.*(1.-factor/highest),
                   capacity_certified=False, records=records)
    np.save(out/'Fields.npy', np.array(accepted).reshape(-1, 60))
    (out/'Result.json').write_text(json.dumps(summary, indent=2, allow_nan=False), encoding='utf-8')
    print(json.dumps({k: v for k, v in summary.items() if k != 'records'}), flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ('case', 'fixture', 'out'):
        parser.add_argument('--'+key, type=Path, required=True)
    parser.add_argument('--start', type=int, help='Номер последнего принятого состояния, начиная с 1.')
    parser.add_argument('--step', type=float)
    parser.add_argument('--auto-divisions', type=int,
                        help='Выбрать восходящий интервал по принятой истории и разделить его прирост на указанное число.')
    parser.add_argument('--count', type=int, default=128)
    parser.add_argument('--bisections', type=int, default=0, help='Допустимая глубина деления неудачного шага.')
    parser.add_argument('--guide', type=Path, help='Поля ранее решённого участка для начального приближения.')
    parser.add_argument('--retry-predictors', action='store_true',
                        help='При неудаче проверить другие предикторы с той же принятой историей.')
    parser.add_argument('--project-equilibrium', action='store_true',
                        help='Использовать силовой допуск постпиковой дуги VBA. По умолчанию действует дополнительный потолок 10⁻⁶ МПа.')
    args = parser.parse_args()
    if args.auto_divisions is None:
        if args.start is None or args.step is None or not np.isfinite(args.step) or args.step <= 0:
            parser.error('Задайте --start и положительный --step либо --auto-divisions.')
    elif args.start is not None or args.step is not None or args.auto_divisions < 1:
        parser.error('--auto-divisions требует положительного числа делений и самостоятельно выбирает начало и шаг.')
    if args.count < 1 or args.bisections < 0:
        parser.error('Число шагов должно быть положительным, глубина дробления — неотрицательной.')
    args.out.mkdir(parents=True, exist_ok=False)
    run(args.case, args.fixture, args.out, args.start, args.step, args.count, args.project_equilibrium,
        args.bisections, args.guide, args.retry_predictors, args.auto_divisions)
