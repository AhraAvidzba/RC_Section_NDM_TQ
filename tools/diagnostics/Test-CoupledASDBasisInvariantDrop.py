"""ДЛЯ ТЕСТОВ. Сверяет выбор масштабов и поправку спада при вращении координат поля."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from time import perf_counter
import argparse

import numpy as np
from scipy.linalg import null_space


DROP = run_path(str(Path(__file__).with_name('Test-CoupledASDCondensedDrop.py')))
GUIDE = DROP['GUIDE']


def prepare(model, origin, rotation):
    """Нормирует нагрузку и реакции по среднеквадратичному влиянию деформаций."""
    physical = model.n
    transform = np.eye(model.size)
    transform[:physical, :physical] = rotation
    phase = np.r_[model.b.axis, np.zeros(model.size - physical)]
    weak = model.mechanical_jacobian(origin)[:model.s.physical] @ transform
    norms = np.linalg.norm(weak, axis=0)
    scale = np.ones(model.size)
    normal = np.linalg.norm(weak[:, :physical]) / np.sqrt(physical)
    scale[physical:] = normal / norms[physical:]
    phase_basis = transform @ (scale[:, None] * null_space((scale * (phase @ transform))[None, :]))
    left, strength, right = np.linalg.svd(model.mechanical_jacobian(origin)[:model.s.physical] @ phase_basis,
                                          full_matrices=False)
    return phase, phase_basis @ right.T, left, strength


def candidates(strength):
    """Рассматривает разделы в нижней части спектра в порядке размера относительного скачка."""
    size = len(strength)
    limits = range(size - 1, max(size // 2, 1), -1)
    return sorted(limits, key=lambda count: strength[count - 1] / max(strength[count], np.finfo(float).tiny),
                  reverse=True)


def rank_for_radius(basis, left, strength, residual, physical, radius):
    """Оставляет запас области доверия для нелинейного уточнения и мягкой поправки."""
    projected = left.T @ residual
    increments = basis[:physical] * (-projected / strength)[None, :]
    predicted = np.linalg.norm(np.cumsum(increments, axis=1), axis=0)
    eligible = np.flatnonzero(predicted[:-1] <= .3 * radius)
    return int(eligible[-1] + 1) if len(eligible) else 0


def correct(engine, inputs, captured, target, rotation, scan=False):
    """Ищет локальное поле с подтверждаемой верхней нагрузкой без изменения истории."""
    model = engine['T']['model'](inputs)
    api = engine['A']
    origin = model.coordinates(captured[2:], captured[1])
    width = np.linalg.norm(origin[:model.n])
    radius = .5 * width
    phase, basis, left, strength = prepare(model, origin, rotation)
    best = None
    if scan:
        partitions = candidates(strength)
    else:
        weak = model.evaluate(origin)[4][:model.s.physical]
        rank = rank_for_radius(basis, left, strength, weak, model.n, radius)
        if rank <= len(strength) // 2:
            return None
        partitions = (rank,)
    for outer in ((.05, .025, .10) if scan else (.10, .05)):
        for attempts, strong_count in enumerate(partitions, 1):
            strong_rows = left[:, :strong_count].T
            strong = basis[:, :strong_count]
            soft = basis[:, strong_count:]
            field = DROP['equilibrate_stiff'](model, origin, origin, strong_rows, strong, radius)
            if field is None:
                continue
            result = DROP['reduce_uncertainty'](model, api, origin, field, phase, strong_rows, strong, soft, radius, outer)
            if result is None:
                continue
            row, trial, error = result
            upper = row['factor'] + error
            if best is None or best['upper'] > upper:
                best = dict(upper=upper, factor=row['factor'], error=error, material=row['concrete'],
                            soft=len(strength) - strong_count, tries=attempts, ratio=outer, row=row, phase=phase,
                            trial=trial, origin=origin, radius=radius, n=model.n)
            if upper < target:
                return best
    return best


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--steps', nargs='+', type=int, default=(48, 49, 50, 51, 52, 53))
    parser.add_argument('--scan', action='store_true', help='Сравнить с перебором разделов по скачкам спектра.')
    args = parser.parse_args()
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        GUIDE['BAND']['EVENT']['load_evidence'](root, 'CoupledStandardPointedFullGuided20261219.zip')
        case = root / DROP['FULL']
        states = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
        reference = root / GUIDE['REF']
        # Нижняя граница предшествующего равновесия уже восстановлена и проверена независимо.
        lower = DROP['recorded_lower'](engine, case, reference, states, 38)
        for step in args.steps:
            outcomes = []
            for label in ('исходный', 'повёрнутый'):
                inputs = engine['A']['make'](case, reference, step - 1)
                count = engine['T']['model'](inputs).n
                rotation = np.eye(count)
                if label == 'повёрнутый':
                    rotation, _ = np.linalg.qr(np.random.default_rng(42).standard_normal((count, count)))
                start = perf_counter()
                best = correct(engine, inputs, states[step - 1], .95 * lower, rotation, args.scan)
                seconds = perf_counter() - start
                if best is None:
                    outcomes.append(None)
                    print(step, label, 'допустимая поправка отсутствует', round(seconds, 3), flush=True)
                    continue
                assert abs(best['phase'] @ (best['trial'] - best['origin'])) < 1.e-10
                assert np.linalg.norm((best['trial'] - best['origin'])[:best['n']]) <= best['radius']
                passed = best['upper'] < .95 * lower
                if passed:
                    assert len(engine['A']['commit'](inputs, dict(best['row'], accepted=True))[-1]) == step
                values = [best[key] for key in ('factor', 'error', 'upper', 'soft', 'tries', 'ratio')]
                outcomes.append((passed, values))
                print(step, label, 'подтверждено' if passed else 'оценка выше порога',
                      *[round(x, 6) for x in values], round(seconds, 3), flush=True)
            assert (outcomes[0] is None) == (outcomes[1] is None)
            if outcomes[0] is not None:
                assert outcomes[0][0] == outcomes[1][0]
                np.testing.assert_allclose(outcomes[0][1], outcomes[1][1], rtol=2.e-5, atol=2.e-5)
            if step == 52:
                assert outcomes[0] is not None and outcomes[0][0]


if __name__ == '__main__':
    main()
