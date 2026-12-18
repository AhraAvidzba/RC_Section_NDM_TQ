"""ДЛЯ ТЕСТОВ. Полная ветвь после ускорения и проверка фазовой оценки спада."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np
from scipy.optimize import linprog


TOOLS = Path(__file__).resolve().parent
GUIDE = run_path(str(TOOLS / 'Test-CoupledASDGuidedContraction.py'))
CASE = 'PointedGuidedGate20261219/PointedFull59/full-59-1'
REFERENCE = 'PointedDualE20261219/Cases/full-59-1'


def verify_full(root, case, engine):
    """Сверяет книгу, все поля, предельное состояние и повторно прочитанные усилия."""
    audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
    ref = root / GUIDE['REF']
    row, states, _ = GUIDE['verify'](case, root, audit, ref, 'PointedSection', 59, 'full')
    baseline = root / REFERENCE
    original = GUIDE['read'](baseline.parent / 'Latest.json')[0]
    assert len(states) == 71 and row['confirmed'] and row['status'] == 'OK'
    assert row['factor'] == original['factor'] and row['efforts'] == original['efforts']
    assert (case / 'TestAcceptedBranch.bin').read_bytes() == (baseline / 'TestAcceptedBranch.bin').read_bytes()
    verify_end_material(case, ref, engine, states)
    GUIDE['verify_attempts'](case)
    print(f"Полная ветвь {len(states)} точек, λ = {row['factor']:.9f}, {row['seconds']:.3f} с")
    return states


def verify_end_material(case, reference, engine, states):
    """Независимо проверяет деформацию и оценку конечного материального события."""
    review = run_path(str(TOOLS / 'ASDNativeEnd/Review-AdjointTolerance.py'))
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    detail, = review['QA']['CHECK']['MATERIAL'].findall(report)
    kind, point, station = map(int, detail[:3])
    use, error, strain, limit = (float(value.replace(',', '.')) for value in detail[3:])
    assert kind == 2 and limit == .0035 and abs(strain / limit - use) < 1.e-10
    assert .99 <= use <= 1.
    inputs = engine['A']['make'](case, reference, len(states) - 1)
    model = engine['T']['model'](inputs)
    coords = model.coordinates(states[-1, 2:], states[-1, 1])
    score = engine['assess'](model, coords, (station + 1) * inputs[0].nc + point - 1)
    assert abs(score['total'] - error) < 1.e-5 and score['ratio'] <= .02
    assert abs(score['use'] - use) < 1.e-7


def dual_lower_bound(equality, target, inequalities, result):
    """Ограничивает цель снизу множителями двойственной задачи для всех добавленных полупространств."""
    equality_dual = result.eqlin.marginals
    inequality_dual = np.minimum(result.ineqlin.marginals, 0.)
    coefficient = equality_dual @ equality + inequality_dual @ inequalities
    magnitude = abs(equality_dual) @ abs(equality) + abs(inequality_dual) @ abs(inequalities)
    rounding_margin = 64 * np.finfo(float).eps * (1. + magnitude)
    # Масштабирование сохраняет знак множителей и ограничивает коэффициенты задачей с целью sum(z).
    scale = max(1., float(np.max(coefficient + rounding_margin)))
    return float((target @ equality_dual) / scale)


def check_phase_relaxation(model, coordinates, required_error):
    """Нижняя оценка ошибки для фаз, направленных вдоль принятого приращения и касательной."""
    n = model.n
    jac = model.mechanical_jacobian(coordinates)
    residual = model.evaluate(coordinates)[4]
    weak = jac[:model.s.physical]
    incoming = coordinates[:n] / np.linalg.norm(coordinates[:n])
    scale = np.ones(model.size)
    scale[n] = np.median(np.linalg.norm(weak[:, :n], axis=0)) / np.linalg.norm(weak[:, n])
    _, _, vectors = np.linalg.svd(weak * scale, full_matrices=True)
    tangent = vectors[-1] * scale
    if tangent[:n] @ incoming < 0:
        tangent = -tangent
    tangent_field = tangent[:n] / np.linalg.norm(tangent[:n])
    directions = np.array([incoming, tangent_field])
    residual_box = np.maximum(abs(residual), .0001 / model.b.tol)
    scaled = jac / residual_box[:, None]
    opposed = np.hstack((scaled.T, -scaled.T))
    equality = opposed[n:]
    target = np.eye(model.size - n)[0]
    phase = -np.sign(tangent[n]) * opposed[:n]
    cuts = list(-directions @ phase)
    min_alignment = .5
    lower_bound = 0.
    # Каждая добавленная плоскость необходима для cos >= min_alignment.
    # Оптимум по этим плоскостям даёт нижнюю оценку без решения задачи с точной конической границей.
    for _ in range(80):
        inequalities = np.array(cuts)
        result = linprog(np.ones(2 * len(residual)), A_ub=inequalities, b_ub=np.zeros(len(cuts)),
                         A_eq=equality, b_eq=target, bounds=(0, None), method='highs-ds')
        assert result.success, result.message
        lower_bound = dual_lower_bound(equality, target, inequalities, result)
        if lower_bound > required_error + .0001:
            break
        normal = phase @ result.x
        normal_length = np.linalg.norm(normal)
        assert normal_length > 0.
        direction = normal / normal_length
        violated = directions @ direction < min_alignment - 1.e-8
        if not np.any(violated):
            break
        for row in (direction - directions[violated] / min_alignment) @ phase:
            cuts.append(row / np.max(abs(row)))
    return lower_bound, len(cuts)


def inspect_fast_drop(root, case, engine, states):
    """Пересчитывает оценки только на точках быстрого режима, где виден спад 5 %."""
    quick = root / 'PointedGuidedGate20261219/Cases/peak-59-1'
    quick_result, = GUIDE['read'](quick.parent / 'Latest.json')
    quick_fields = GUIDE['SENS']['DATA']['ORDER']['fields'](quick)
    assert quick_result['status'] == 'TimeOut' and len(quick_fields) == 53
    np.testing.assert_array_equal(quick_fields, states[:len(quick_fields)])
    target = .95 * quick_fields[:, 1].max()
    first = np.flatnonzero(quick_fields[:, 1] == quick_fields[:, 1].max())[0] + 1
    inputs = engine['A']['make'](case, root / GUIDE['REF'], first)
    checked = []
    for index in range(first, len(quick_fields)):
        field = quick_fields[index, 2:]
        factor = quick_fields[index, 1]
        allowance = target - factor
        if allowance >= 0.:
            model = engine['T']['model'](inputs)
            point = model.coordinates(field, factor)
            lower, cuts = check_phase_relaxation(model, point, allowance)
            assert lower > allowance, (index + 1, lower, allowance)
            checked.append(index + 1)
            print(f'Точка {index + 1}: λ = {factor:.6f}, запас {allowance:.6f}, '
                  f'нижняя оценка ошибки {lower:.6f}, плоскостей {cuts}')
        inputs = engine['A']['commit'](inputs, dict(factor=factor, field=field, accepted=True))
    assert checked == list(range(48, 54))


def measure_radius(root, case, engine, states):
    """Сравнивает малую окрестность равновесия с полной ньютоновской поправкой."""
    for step, sign in ((44, -1.), (52, 1.)):
        before = engine['A']['make'](case, root / GUIDE['REF'], step - 1)
        factor, field = states[step - 1, 1], states[step - 1, 2:]
        model = engine['T']['model'](before)
        coords = model.coordinates(field, factor)
        length = np.linalg.norm(coords[:model.n])
        phase = np.r_[coords[:model.n] / length, np.zeros(model.size - model.n)]
        jac = model.mechanical_jacobian(coords)
        residual = model.evaluate(coords)[4]
        weak = model.s.physical
        correction = np.linalg.solve(np.vstack((jac[:weak], phase)), -np.r_[residual[:weak], 0.])
        relative_step = np.linalg.norm(correction[:model.n]) / length
        assert relative_step > 1.
        print(f'Точка {step}: длина ньютоновской поправки к длине шага {relative_step:.4f}')
        for ratio in (.10, .25):
            envelope = radius_envelope(model, jac, residual, phase, length * ratio, sign)
            print(f'Точка {step}: радиус {ratio:.2f} шага, верхняя оценка |δλ| {envelope:.4f}')


def radius_envelope(model, jac, residual, phase, radius, sign):
    """Максимизирует одностороннюю поправку λ в многограннике, содержащем шар заданного радиуса."""
    n = model.n
    scaled = jac / np.maximum(abs(residual), .0001 / model.b.tol)[:, None]
    cuts = list(np.vstack((scaled, -scaled)))
    rhs = [1.] * len(cuts)
    bounds = [(-radius, radius)] * n + [(None, None)] * (model.size - n)
    objective = -sign * np.eye(model.size)[n]
    for _ in range(80):
        result = linprog(objective, A_eq=phase[None, :], b_eq=[0.],
                         A_ub=np.asarray(cuts), b_ub=rhs, bounds=bounds, method='highs-ds')
        assert result.success, result.message
        field_length = np.linalg.norm(result.x[:n])
        if field_length <= radius * 1.0001:
            break
        cuts.append(np.r_[result.x[:n] / field_length, np.zeros(model.size - n)])
        rhs.append(radius)
    return -float(result.fun)


def measure_conditioning(root, case, engine, states):
    """Сравнивает слабые уравнения с добавленной фазой при общем масштабировании."""
    for step in (34, 42, 44, 52):
        before = engine['A']['make'](case, root / GUIDE['REF'], step - 1)
        factor, field = states[step - 1, 1], states[step - 1, 2:]
        model = engine['T']['model'](before)
        point = model.coordinates(field, factor)
        weak = model.mechanical_jacobian(point)[:model.s.physical]
        if step == 34:
            column_scale = 1. / np.linalg.norm(weak, axis=0)
            row_scale = 1. / np.linalg.norm(weak * column_scale, axis=1)
        scaled = weak * column_scale * row_scale[:, None]
        phase = np.r_[point[:model.n], np.zeros(model.size - model.n)] * column_scale
        matrices = (np.delete(scaled, model.n, axis=1), scaled,
                    np.vstack((scaled, phase / np.linalg.norm(phase))))
        ratios = []
        for matrix in matrices:
            spectrum = np.linalg.svd(matrix, compute_uv=False)
            ratios.append(spectrum[-1] / spectrum[0])
        print(f'Точка {step}: σmin/σmax при заданной λ, с переменной λ и с фазой '
              f'{ratios[0]:.2e}, {ratios[1]:.2e}, {ratios[2]:.2e}')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        for label in ('AdjointSigns', 'GuidedContraction', 'PointedFullGuided'):
            GUIDE['BAND']['EVENT']['load_evidence'](root, f'CoupledStandard{label}20261219.zip')
        case = root / CASE
        states = verify_full(root, case, engine)
        inspect_fast_drop(root, case, engine, states)
        measure_radius(root, case, engine, states)
        measure_conditioning(root, case, engine, states)


if __name__ == '__main__':
    main()
