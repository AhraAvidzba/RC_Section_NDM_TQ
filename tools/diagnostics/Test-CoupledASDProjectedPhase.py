"""ДЛЯ ТЕСТОВ. Доверительный прогноз по равновесию на принятой истории ASD."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
import argparse

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import least_squares


GUIDE = run_path(str(Path(__file__).with_name('Test-CoupledASDGuidedContraction.py')))
SENSITIVITY = GUIDE['SENS']
FULL = 'PointedGuidedGate20261219/PointedFull59/full-59-1'
QUICK = 'PointedGuidedGate20261219/Cases/peak-59-1'


def phase_coordinates(model, states):
    """Фиксирует проекцию шага на секущую и исключает её из координат поправки."""
    accepted, prior = states[-1], states[-2]
    base = model.coordinates(accepted[2:], accepted[1])
    previous = model.coordinates(prior[2:], prior[1])
    phase = np.r_[model.b.axis, np.zeros(model.size - model.n)]
    secant = base - previous
    secant /= phase @ secant
    norms = np.linalg.norm(model.mechanical_jacobian(base), axis=0)
    scales = np.median(norms[:model.n]) / norms
    scales[:model.n] = 1.
    basis = scales[:, None] * null_space((phase * scales)[None, :])
    return base, secant, basis


def projected_seed(model, forecast, basis, width, linearize_at=None):
    """Решает одну демпфированную линейную задачу в касательной к управляющей плоскости."""
    if linearize_at is None:
        linearize_at = forecast
    jacobian = model.mechanical_jacobian(linearize_at)
    jac = jacobian @ basis
    residual = model.evaluate(linearize_at)[4] + jacobian @ (forecast - linearize_at)
    left, spectrum, right = np.linalg.svd(jac, full_matrices=False)
    coefficients = left.T @ residual
    radius = .5 * width
    low, high = 0., max(spectrum[0], np.linalg.norm(residual) / radius)
    for _ in range(35):
        damping = .5 * (low + high)
        trial = -right.T @ (spectrum / (spectrum**2 + damping**2) * coefficients)
        if np.linalg.norm(trial) > radius:
            low = damping
        else:
            high = damping
    return -right.T @ (spectrum / (spectrum**2 + high**2) * coefficients)


def correct(model, api, forecast, basis, width, guess, evaluations):
    """Применяет одинаковую нелинейную поправку и независимо проверяет фактическое поле."""
    def residual(q):
        return model.evaluate(forecast + basis @ q)[4]

    def jacobian(q):
        return model.mechanical_jacobian(forecast + basis @ q) @ basis

    def stop(intermediate_result):
        point = forecast + basis @ intermediate_result.x
        if np.max(abs(model.evaluate(point)[4])) <= .95 and np.linalg.norm(point[:model.n]) <= 2 * width:
            raise StopIteration()

    initial = float(np.max(abs(residual(guess))))
    solved = least_squares(residual, guess, jac=jacobian, method='trf', x_scale='jac',
                           max_nfev=evaluations, callback=stop)
    point = forecast + basis @ solved.x
    row = api['inspect'](model, point)
    error = max(row['equilibrium'].values())
    use = max(row[name] for name in ('concrete', 'longitudinal', 'hoop'))
    valid = error <= 1. and use <= 1. and row['factor'] > 0. and row['cosine'] >= .5 and row['length'] <= 2 * width
    return dict(row, accepted=bool(valid), error=error, initial=initial, evaluations=solved.nfev), point


def compare(root, engine, case):
    """Сравнивает стартовые приближения на одних и тех же префиксах, фазах и длинах шага."""
    quick = root / QUICK
    ref = root / GUIDE['REF']
    raw = SENSITIVITY['DATA']['ORDER']['fields'](case)
    saved_quick = SENSITIVITY['DATA']['ORDER']['fields'](quick)
    np.testing.assert_array_equal(raw[:len(saved_quick)], saved_quick)
    trace = np.loadtxt(quick / 'TestFieldCorrection.tsv')
    api = engine['A']
    inputs = api['make'](case, ref, 38)
    hits = []
    for anchor in range(38, 43):
        model = engine['T']['model'](inputs)
        base, secant, basis = phase_coordinates(model, inputs[-1])
        drift = max(api['inspect'](model, base)['equilibrium'].values())
        print(f'Опора {anchor}, невязка её повторной пробы {drift:.3f}')
        widths = np.unique(trace[(trace[:, 0] == anchor) & (trace[:, 3] == 0.), 2])[::-1]
        selected = (0, -2, -1) if anchor in (40, 42) else (0, -1)
        for index in selected:
            width = 1000. * widths[index] / model.b.last_length
            forecast = base + width * secant
            projection = projected_seed(model, forecast, basis, width)
            accepted = []
            for name, guess in (('секущая', np.zeros(basis.shape[1])), ('поправка', projection)):
                row, _ = correct(model, api, forecast, basis, width, guess, 42)
                print(f'{anchor:2d} {width:6.3f} {name:8s} {row["initial"]:8.3f} → {row["error"]:8.4f} '
                      f'λ={row["factor"]:9.5f} n={row["evaluations"]:2d} допустимо={row["accepted"]}')
                accepted.append(row['accepted'])
            if accepted == [False, True]:
                hits.append(anchor)
            assert accepted != [True, False]
        inputs = api['commit'](inputs, dict(factor=raw[anchor, 1], field=raw[anchor, 2:], accepted=True))
    assert hits == [38, 38, 39, 41]


def advance(root, engine, case, prefix, nominal, count, use_sphere=False):
    """Проверяет последовательную историю с её собственными принятыми состояниями."""
    api = engine['A']
    ref = root / GUIDE['REF']
    raw = SENSITIVITY['DATA']['ORDER']['fields'](case)
    peak_index = np.argmax(raw[:prefix, 1])
    peak, peak_error = uncertainty_at(case, ref, engine, raw, peak_index)
    shoulder = uncertainty_at(case, ref, engine, raw, peak_index - 1)
    previous = uncertainty_at(case, ref, engine, raw, prefix - 1)
    # OpenSees хранит активный набор материалов глобально. Восстанавливаем префикс последним.
    inputs = api['make'](case, ref, prefix)
    print(f'Префикс {prefix}, первый шаг {nominal:g}, максимум префикса {peak:.6f}, '
          f'ошибка пика {peak_error:.4f}, левая опора {shoulder[0]:.6f} ± {shoulder[1]:.4f}')
    if use_sphere:
        model = engine['T']['model'](inputs)
        first, point = bridge_sphere(model, api, inputs[-1])
        assert first['accepted']
        previous = first['factor'], float(np.sum(SENSITIVITY['sensitivity'](model, point)[4]))
        inputs = api['commit'](inputs, first)
        print(f'Принято сферическое равновесие λ={first["factor"]:.6f}, длина {first["length"]:.6f}')
    for step in range(1, count + 1):
        model = engine['T']['model'](inputs)
        base, secant, basis = phase_coordinates(model, inputs[-1])
        row, point = advance_phase(model, api, base, secant, basis, nominal)
        if row is None:
            print(f'Численная остановка перед шагом {step}')
            break
        uncertainty = float(np.sum(SENSITIVITY['sensitivity'](model, point)[4]))
        if row['factor'] > peak:
            peak, peak_error = row['factor'], uncertainty
            shoulder = previous
        previous = (row['factor'], uncertainty)
        lower = peak - peak_error
        support = shoulder[0] - shoulder[1]
        if peak - support <= .02 * peak:
            lower = max(lower, support)
        separation = .95 * lower - (row['factor'] + uncertainty)
        inputs = api['commit'](inputs, row)
        print(f'{step:2d} λ={row["factor"]:9.5f} слабые и силы {row["error"]:.4f}, '
              f'сжатие {row["concrete"]:.4f}, ошибка λ {uncertainty:.4f}, запас спада {separation:.4f}')


def uncertainty_at(case, reference, engine, states, index):
    """Считывает линейную оценку λ в точке с её собственной предысторией."""
    model = engine['T']['model'](engine['A']['make'](case, reference, index))
    factor = states[index, 1]
    coords = model.coordinates(states[index, 2:], factor)
    return factor, float(np.sum(SENSITIVITY['sensitivity'](model, coords)[4]))


def advance_phase(model, api, base, secant, basis, nominal):
    """Сокращает пробную ширину при отказе, сохраняя исходную историю."""
    for fraction in (1., .5, .25, .125):
        width = nominal * fraction
        forecast = base + width * secant
        projection = projected_seed(model, forecast, basis, width)
        for guess in (projection, np.zeros(basis.shape[1])):
            row, point = correct(model, api, forecast, basis, width, guess, 36)
            if row['accepted']:
                return row, point
    return None, None


def bridge(root, engine, case):
    """Проверяет связь быстрого спада с его опорой при уменьшении фазы на той же истории."""
    api = engine['A']
    inputs = api['make'](case, root / GUIDE['REF'], 41)
    model = engine['T']['model'](inputs)
    base, secant, basis = phase_coordinates(model, inputs[-1])
    width = .65
    forecast = base + width * secant
    row, tail = correct(model, api, forecast, basis, width, projected_seed(model, forecast, basis, width), 36)
    assert row['accepted']
    for substep, local in ((.6, True), (.325, False), (.125, False)):
        forecast = base + substep * secant
        chord = base + (substep / width) * (tail - base)
        guess = np.linalg.lstsq(basis, chord - forecast, rcond=None)[0]
        row, tail = correct(model, api, forecast, basis, substep, guess, 64)
        ratio = row['length'] / substep
        assert row['error'] <= 1. and (ratio <= 2.) == local and row['accepted'] == local
        width = substep
        print(f'Фаза {substep:g}, λ={row["factor"]:.6f}, невязка {row["error"]:.3g}, '
              f'длина к ширине {ratio:.4f}, допустимо={row["accepted"]}')


def bridge_sphere(model, api, states):
    """Ищет цепочку приближений к опоре по полной длине смещения при фиксированной истории."""
    origin, secant, basis = phase_coordinates(model, states)
    forecast = origin + .65 * secant
    row, tail = correct(model, api, forecast, basis, .65, projected_seed(model, forecast, basis, .65), 36)
    assert row['accepted']
    nearest = row, tail
    length = np.linalg.norm(tail[:model.n])
    jac = model.mechanical_jacobian(origin)
    scale = np.median(np.linalg.norm(jac[:, :model.n], axis=0)) / np.linalg.norm(jac[:, model.n:], axis=0)
    for fraction in (.9, .8, .7, .6, .5, .4, .3, .2, .1):
        radius = length * fraction
        point = solve_sphere(model, origin, tail, scale, radius)
        row = api['inspect'](model, point)
        error = max(row['equilibrium'].values())
        use = max(row[name] for name in ('concrete', 'longitudinal', 'hoop'))
        if error <= 1. and use <= 1. and row['factor'] > 0. and row['cosine'] > 0.:
            tail = point
            if row['cosine'] >= .5:
                nearest = dict(row, accepted=True), point
        print(f'Радиус {radius:.6f}, λ={row["factor"]:.6f}, невязка {error:.5f}, '
              f'косинус направления {row["cosine"]:.5f}')
    return nearest


def solve_sphere(model, origin, seed, scale, radius):
    """Исключает уравнение сферы через нормирование поля, сохраняя исходные уравнения равновесия."""
    n = model.n
    direction = seed[:n] / np.linalg.norm(seed[:n])
    tangent = null_space(direction[None, :])
    initial = np.r_[np.zeros(n - 1), (seed[n:] - origin[n:]) / scale]

    def coordinates(q):
        vector = direction + tangent @ q[:n - 1]
        norm = np.linalg.norm(vector)
        unit = vector / norm
        return np.r_[radius * unit, origin[n:] + scale * q[n - 1:]], unit, norm

    def residual(q):
        return model.evaluate(coordinates(q)[0])[4]

    def jacobian(q):
        point, unit, norm = coordinates(q)
        projection = np.zeros((model.size, model.size - 1))
        projection[:n, :n - 1] = (radius / norm) * (tangent - np.outer(unit, unit @ tangent))
        projection[n:, n - 1:] = np.diag(scale)
        return model.mechanical_jacobian(point) @ projection

    result = least_squares(residual, initial, jac=jacobian, method='trf', x_scale='jac', max_nfev=56)
    return coordinates(result.x)[0]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument('--prefix', type=int, choices=(38, 39, 41))
    modes.add_argument('--bridge', action='store_true')
    modes.add_argument('--sphere', action='store_true')
    parser.add_argument('--width', type=float, default=1.3, choices=(1.3, .65, .325))
    args = parser.parse_args()
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = SENSITIVITY['load'](root)
        for label in ('GuidedContraction', 'PointedFullGuided'):
            GUIDE['BAND']['EVENT']['load_evidence'](root, f'CoupledStandard{label}20261219.zip')
        case = root / FULL
        if args.bridge:
            bridge(root, engine, case)
        elif args.sphere:
            advance(root, engine, case, 41, args.width, 7, use_sphere=True)
        elif args.prefix is not None:
            advance(root, engine, case, args.prefix, args.width, 7)
        else:
            compare(root, engine, case)


if __name__ == '__main__':
    main()
