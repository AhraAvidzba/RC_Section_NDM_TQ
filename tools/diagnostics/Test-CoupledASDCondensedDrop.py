"""ДЛЯ ТЕСТОВ. Уточняет правое плечо пика на сохранённой истории ASD."""

from pathlib import Path
from runpy import run_path
from struct import pack
from tempfile import TemporaryDirectory
from time import perf_counter
import argparse

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import linprog


GUIDE = run_path(str(Path(__file__).with_name('Test-CoupledASDGuidedContraction.py')))
SENSITIVITY = GUIDE['SENS']
FULL = 'PointedGuidedGate20261219/PointedFull59/full-59-1'


def linear_subspaces(model, point, incoming):
    """Исключает фазовую поправку и разделяет слабые уравнения по сингулярным направлениям."""
    physical = model.n
    weak_count = model.s.physical
    field_length = np.linalg.norm(point[:physical])
    axis = point[:physical] / field_length if incoming else model.b.axis
    phase = np.r_[axis, np.zeros(model.size - physical)]
    weak_jacobian = model.mechanical_jacobian(point)[:weak_count]
    norms = np.linalg.norm(weak_jacobian, axis=0)
    scales = np.median(norms[:physical]) / norms
    scales[:physical] = 1.
    phase_basis = scales[:, None] * null_space((scales * phase)[None, :])
    left, _, right = np.linalg.svd(weak_jacobian @ phase_basis, full_matrices=False)
    return phase, phase_basis, left, right


def equilibrate_stiff(model, seed, origin, left, stiff, radius):
    """Решает сильные направления на той же истории, удерживая мягкие координаты."""
    n = model.n
    m = model.s.physical
    field = seed.copy()
    for _ in range(12):
        projected = left @ model.evaluate(field)[4][:m]
        if np.max(abs(projected)) <= 3.e-6:
            return field
        jacobian = left @ model.mechanical_jacobian(field)[:m] @ stiff
        move = stiff @ np.linalg.solve(jacobian, -projected)
        for part in (1., .5, .25, .125, .0625):
            trial = field + part * move
            if np.linalg.norm(trial[:n] - origin[:n]) > radius:
                continue
            trial_residual = left @ model.evaluate(trial)[4][:m]
            if np.linalg.norm(trial_residual) < np.linalg.norm(projected):
                field = trial
                break
        else:
            return None
    return None


def reduce_uncertainty(model, api, origin, field, phase, left, stiff, soft, radius, soft_ratio):
    """Уменьшает сопряжённую невязку в мягких координатах с повторным решением сильных."""
    physical = model.n
    weak = model.s.physical
    width = np.linalg.norm(origin[:physical])
    jacobian = model.mechanical_jacobian(field)
    projected = left @ jacobian[:weak]
    tangent = soft - stiff @ np.linalg.solve(projected @ stiff, projected @ soft)
    condensed = jacobian @ tangent
    _, _, _, adjoint, terms, _ = SENSITIVITY['sensitivity'](model, field, phase[:physical])
    weights = abs(adjoint[:weak])
    residual = model.evaluate(field)[4]
    target = model.evaluate(field)[2]
    tol = .999 * api['OPS']['tolerance'](target, model.s) / model.b.tol

    limits = np.c_[np.vstack([condensed, -condensed]), np.zeros((2 * len(residual), weak))]
    epigraph = np.c_[np.vstack([condensed[:weak], -condensed[:weak]]), -np.tile(np.eye(weak), (2, 1))]
    rhs = np.r_[tol-residual, tol+residual, -residual[:weak], residual[:weak]]
    dof = soft.shape[1]
    soft_radius = soft_ratio * width
    result = linprog(np.r_[np.zeros(dof), weights / np.max(weights)], A_ub=np.vstack((limits, epigraph)),
                     b_ub=rhs, bounds=[(-soft_radius, soft_radius)] * dof + [(.0001 / model.b.tol, None)] * weak,
                     method='highs-ds')
    if not result.success:
        return None
    baseline = model.evaluate(field)[1] + np.sum(terms)
    for part in (1., .5, .25, .125):
        trial = equilibrate_stiff(model, field + part * tangent @ result.x[:dof], origin, left, stiff, radius)
        if trial is None:
            continue
        row = api['inspect'](model, trial)
        uncertainty = float(np.sum(SENSITIVITY['sensitivity'](model, trial, phase[:physical])[4]))
        if valid_state(row, width) and row['factor'] + uncertainty < baseline:
            return row, trial, uncertainty
    return None


def valid_state(row, width):
    """Проверяет исходные уравнения, материалы, продвижение и расстояние поля."""
    use = max(row[key] for key in ('concrete', 'longitudinal', 'hoop'))
    return (max(row['equilibrium'].values()) <= 1. and use <= 1. and row['factor'] > 0.
            and row['length'] <= 2. * width and row['cosine'] >= .5)


def verify_witness(root, engine, case, states, step, incoming, soft_ratio, witness=None):
    """Подтверждает локальное правое плечо, сохраняя наблюдаемый максимум той же истории."""
    api = engine['A']
    ref = root / GUIDE['REF']
    captured = states[step-1]
    assert captured[0] == 1.
    inputs = api['make'](case, ref, step-1)
    model = engine['T']['model'](inputs)
    origin = model.coordinates(captured[2:], captured[1])
    width = np.linalg.norm(origin[:model.n])
    radius = .5 * width
    found = None
    start = perf_counter()
    phase, basis, left_basis, right_basis = linear_subspaces(model, origin, incoming)
    for dimension in range(4, 13):
        left = left_basis[:, :-dimension].T
        stiff = basis @ right_basis[:-dimension].T
        soft = basis @ right_basis[-dimension:].T
        equilibrated = equilibrate_stiff(model, origin, origin, left, stiff, radius)
        if equilibrated is not None:
            found = reduce_uncertainty(model, api, origin, equilibrated, phase, left, stiff, soft, radius, soft_ratio)
        if found is not None:
            break
    assert found is not None and dimension == 9
    row, trial, uncertainty = found
    assert abs(phase @ (trial-origin)) < 1.e-10
    assert np.linalg.norm(trial[:model.n] - origin[:model.n]) <= radius
    assert row['factor'] < states[step-2, 1]
    initial_error = float(np.sum(SENSITIVITY['sensitivity'](model, origin, phase[:model.n])[4]))
    # Принятие сверяет все тензоры отклика и фактическую равновесную нагрузку через OpenSees.
    verified = api['commit'](inputs, dict(row, accepted=True))
    assert len(verified[-1]) == step
    elapsed = perf_counter() - start
    upper = row['factor'] + uncertainty
    support_index, lower, adjacent = left_support(engine, case, ref, states[:step], upper)
    assert support_index == 39
    margin = .95 * lower - upper
    assert margin > 1.
    peak_index = peak_position(states[:step])
    peak = float(states[peak_index, 1])
    peak_lower = recorded_lower(engine, case, ref, states, peak_index)
    assert .95 * max(adjacent, peak_lower) < upper
    if witness is not None:
        save_witness(witness, states[:step], row)
    print(f'Фаза {"входящая" if incoming else "предыдущая"}, мягких направлений {dimension}, шаг {soft_ratio:.2f}, '
          f'λ={row["factor"]:.8f}, неопределённость {initial_error:.6f} → {uncertainty:.6f}, '
          f'невязка {max(row["equilibrium"].values()):.6f}, '
          f'радиус {np.linalg.norm(trial[:model.n]-origin[:model.n])/width:.6f}, '
          f'опора {support_index}, нижняя граница {lower:.6f}, запас спада {margin:.6f}, '
          f'максимум {peak:.6f}, нижняя граница пика {peak_lower:.6f}, '
          f'нижняя граница соседней опоры {adjacent:.6f}, локальная проверка {elapsed:.3f} с')


def save_witness(path, recorded, correction):
    """Записывает проверенный префикс и отдельное поле для сверки в VBA."""
    values = np.asarray(recorded, dtype='<f8')
    adjusted = np.asarray([1., correction['factor'], *correction['field']], dtype='<f8')
    with path.open('xb') as channel:
        channel.write(pack('<4sii', b'SCD1', values.shape[0], values.shape[1] - 2))
        channel.write(values.tobytes())
        channel.write(adjusted.tobytes())


def left_support(engine, case, reference, states, upper):
    """Выбирает нижнюю опору среди пройденных точек до наблюдаемого максимума."""
    peak = peak_position(states)
    lower = 0.
    support = 0
    adjacent = 0.
    for index in range(2, peak):
        factor = float(states[index, 1])
        if states[index, 0] != 1. or .95 * factor <= upper:
            continue
        bound = recorded_lower(engine, case, reference, states, index)
        if index == peak - 1:
            adjacent = bound
        if bound > lower:
            lower, support = bound, index + 1
    return support, lower, adjacent


def peak_position(states):
    """Возвращает максимум последовательности после приложения постоянной части."""
    loaded = np.flatnonzero(states[:, 0] == 1.)
    return int(loaded[np.argmax(states[loaded, 1])])


def recorded_lower(engine, case, reference, states, index):
    """Вычисляет нижнюю границу нагрузки по той же фазе и материальной истории."""
    api = engine['A']
    factor = states[index, 1]
    model = engine['T']['model'](api['make'](case, reference, index))
    coords = model.coordinates(states[index, 2:], factor)
    result = api['inspect'](model, coords)
    assert max(result['equilibrium'].values()) <= 1.
    return factor - float(np.sum(SENSITIVITY['sensitivity'](model, coords)[4]))


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--witness', type=Path)
    args = parser.parse_args()
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = SENSITIVITY['load'](root)
        GUIDE['BAND']['EVENT']['load_evidence'](root, 'CoupledStandardPointedFullGuided20261219.zip')
        case = root / FULL
        states = SENSITIVITY['DATA']['ORDER']['fields'](case)
        for soft_ratio in ((.05,) if args.witness else (.03, .05)):
            for incoming in (False, True):
                verify_witness(root, engine, case, states, 52, incoming, soft_ratio,
                               None if incoming else args.witness)


if __name__ == '__main__':
    main()
