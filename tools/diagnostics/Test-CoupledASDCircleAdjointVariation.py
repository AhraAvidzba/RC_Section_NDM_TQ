"""ДЛЯ ТЕСТОВ. Уточняет опору пика ASD с учётом изменения сопряжённых весов."""

import argparse
import struct
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import NonlinearConstraint, minimize


TOOLS = Path(__file__).with_name('Test-CoupledASDCirclePeakSupport.py')
SUPPORT = run_path(str(TOOLS))
GUIDE = SUPPORT['GUIDE']
NATIVE = SUPPORT['NATIVE']['NATIVE']
SENSITIVITY = run_path(str(TOOLS.with_name('Test-CoupledASDPeakSensitivity.py')))['sensitivity']
ARCHIVE = Path('tests/fixtures/CoupledStandardCircleAdjointVariation20261219.zip')
AUTOMATIC = 'Circle49PeakAdjointDirect20261219'
SWITCHED = 'Circle49PeakAdjointColour20261219'
POINT = 63


def fixed_basis(model):
    """Исключает изменение множителя и сдвиг управляющей плоскости."""
    basis = np.zeros((model.size, model.size - 2))
    basis[:model.n, :model.n - 1] = null_space(model.b.axis[None, :])
    basis[model.n + 1:, model.n - 1:] = np.eye(model.size - model.n - 1)
    return basis


def gradient(model, field, step):
    """Дифференцирует оценку нагрузки, включая изменение сопряжённой системы."""
    matrix, jacobian, residual, weights, _, _ = SENSITIVITY(model, field)
    rows = model.s.physical
    floor = .0001 / model.b.tol
    residual = residual[:rows]
    bound_gradient = np.sign(weights) * np.maximum(abs(np.r_[residual, 0.]), floor)
    variation = np.linalg.solve(matrix, bound_gradient)
    direct = jacobian[:rows].T @ (abs(weights[:rows]) * np.sign(residual) * (abs(residual) > floor))
    length = np.linalg.norm(variation[:model.n])
    if length > 0.:
        # Производная A по полю свёрнута с решением прямой системы. В гладкой ветви
        # симметрия вторых производных даёт её через две касательные в направлении variation.
        increment = np.zeros(model.size)
        increment[:model.n] = variation[:model.n] * (step / length)
        plus = model.mechanical_jacobian(field + increment)[:rows]
        minus = model.mechanical_jacobian(field - increment)[:rows]
        direct -= (plus - minus).T @ weights[:rows] * (length / (2 * step))
    return direct


def improve(model, engine, original, seed, target, modes):
    """Ищет допустимую локальную поправку с полной нелинейной проверкой каждой принятой пробы."""
    basis = fixed_basis(model)
    jacobian = model.mechanical_jacobian(seed)[:model.s.physical] @ basis
    _, _, directions = np.linalg.svd(jacobian, full_matrices=False)
    width = np.linalg.norm(original[:model.n])
    radius = .15 * width
    reduced = .05 * width * (basis @ directions[-modes:].T)
    material = engine['K']['material_tangent']
    operators = engine['A']['OPS']
    forces = model.s.integrate / (model.s.scale[:, None, None] * model.b.tol)
    cap = .99 * operators['tolerance'](model.evaluate(seed)[2], model.s) / model.b.tol
    admitted = []

    def field(y):
        return seed + reduced @ y

    def objective(y):
        return float(sum(SENSITIVITY(model, field(y))[4]))

    def objective_gradient(y):
        return gradient(model, field(y), 1.e-5 * width) @ reduced

    def equilibrium(y):
        _, _, effort, strain, residual, _ = model.evaluate(field(y))
        recovered = np.einsum('npc,pc->n', model.s.integrate, model.dense.response(strain).copy()[1])
        return np.r_[residual[:model.s.physical], (recovered - effort) / (model.s.scale * model.b.tol)]

    def equilibrium_gradient(y):
        state = field(y)
        strain = model.evaluate(state)[3]
        jacobian = model.mechanical_jacobian(state)[:model.s.physical]
        tangent = material(model.dense, strain)[1] @ model.strain_basis[1]
        force = np.einsum('npc,pck->nk', forces, tangent) @ reduced[:model.n]
        return np.vstack([jacobian @ reduced, force])

    def distance(y):
        delta = (field(y) - original)[:model.n] / radius
        return delta @ delta

    def distance_gradient(y):
        return 2 * (field(y) - original)[:model.n] @ reduced[:model.n] / radius**2

    def accept(y):
        if distance(y) > 1. or np.max(abs(equilibrium(y))) > cap / .99:
            return
        record = engine['A']['inspect'](model, field(y))
        if maximum_use(record) > 1.:
            return
        value = objective(y)
        admitted.append((value, record))
        if value <= target:
            raise StopIteration

    try:
        accept(np.zeros(modes))
        final = minimize(objective, np.zeros(modes), method='SLSQP', jac=objective_gradient,
                         bounds=[(-.8, .8)] * modes,
                         constraints=[
                             NonlinearConstraint(equilibrium, -cap, cap, jac=equilibrium_gradient),
                             NonlinearConstraint(distance, 0., 1., jac=distance_gradient),
                         ],
                         callback=accept, options={'maxiter': 70, 'ftol': 1.e-6, 'eps': 1.e-4})
        accept(final.x)
    except StopIteration:
        pass
    return min(admitted, key=lambda row: row[0])


def maximum_use(record):
    """Объединяет проверенные показатели использования материала и равновесия."""
    return max(record['concrete'], record['longitudinal'], record['hoop'], *record['equilibrium'].values())


def proof_input(path, index, record):
    """Записывает одно поле в том же формате, который проверяет Excel."""
    field = record['field']
    with path.open('xb') as stream:
        stream.write(struct.pack(f'<ii{len(field)+1}d', index, len(field), record['factor'], *field))


def read_proof(path):
    """Возвращает только одну запись с проверенным размером и конечными компонентами."""
    data = path.read_bytes()
    index, dofs, factor = struct.unpack_from('<iid', data)
    assert 16 + 8 * dofs == len(data)
    field = np.frombuffer(data, dtype='<f8', offset=16)
    assert np.all(np.isfinite(field)) and np.isfinite(factor)
    return index, factor, field


def verify_excel(root, folder, model, states, target):
    """Сверяет выбор Excel с той же историей и повторяет отклик на принятой опоре."""
    case, raw, result, [support] = SUPPORT['load_case'](root, folder)
    assert result['status'] == 'OK' and result['confirmed'] and 0. < result['seconds'] < 240.
    peak = float(np.max(states[:, 1]))
    assert result['factor'] == raw['strength'][2][37] == peak
    np.testing.assert_array_equal(states, GUIDE['SENS']['DATA']['ORDER']['fields'](case))
    np.testing.assert_allclose(SUPPORT['NATIVE']['chart'](case)[:, 1], states[:, 1], rtol=0., atol=1.e-10)
    expected = np.asarray(raw['loadsAtPoint']) * [peak, 1., 1., 1., peak, peak]
    np.testing.assert_allclose(result['efforts'], expected, rtol=0., atol=1.e-9)
    assert support[4] == '1' and support[6] == 'lower bound' and int(support[0]) == POINT
    assert float(support[3]) <= target
    index, factor, field = read_proof(case / 'TestVerifiedPeakSupport.bin')
    assert index == POINT and factor == states[POINT - 1, 1]
    initial = model.coordinates(states[index - 1, 2:], factor)
    aligned = model.coordinates(field, factor)
    assert np.linalg.norm(aligned[:model.n] - initial[:model.n]) <= .2 * np.linalg.norm(initial[:model.n])
    print(folder, f'оценка VBA {float(support[3]):.6f}, максимум λ = {peak:.6f}')
    return case, aligned


def main(output):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, SUPPORT['ARCHIVE'])
        case = root / SUPPORT['ALIGNED'] / 'Cases/full-49-1'
        reference = root / 'Singles/Circle/full/Tplus'
        raw, *inputs = engine['A']['PAIR']['load_states'](case, reference, POINT - 1)
        assert raw['mask'] == 49 and raw['geometryFixture'] == 'Circle' and raw['full']
        states = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
        model = engine['T']['model'](inputs)
        factor = states[POINT - 1, 1]
        original = model.coordinates(states[POINT - 1, 2:], factor)
        target = float(factor - .98 * np.max(states[:, 1]))
        initial = float(sum(SENSITIVITY(model, original)[4]))
        if output is not None:
            best, seed = initial, original
            for modes in (24, 36, model.size - 2):
                estimate, record = improve(model, engine, original, seed, target, modes)
                print(f'Мод {modes}. Оценка {estimate:.6f} при допуске {target:.6f}.', flush=True)
                if estimate <= target:
                    proof_input(output, POINT, record)
                    return
                if estimate < best:
                    best = estimate
                    seed = model.coordinates(record['field'], record['factor'])
            raise AssertionError('Самостоятельное уточнение не подтвердило требуемую неопределённость.')
        NATIVE['load_runs'](root, ARCHIVE)
        assert 8.5 < initial < 8.6
        for folder in (AUTOMATIC, SWITCHED):
            proof_case, aligned = verify_excel(root, folder, model, states, target)
            assert maximum_use(engine['A']['inspect'](model, aligned)) <= 1.
            assert sum(SENSITIVITY(model, aligned)[4]) <= target
            index, factor, field = read_proof(proof_case.parents[1] / 'docs/regression/PeakSupportWitness.bin')
            assert index == POINT and factor == states[POINT - 1, 1]
            verified = model.coordinates(field, factor)
            assert maximum_use(engine['A']['inspect'](model, verified)) <= 1.
            score = float(sum(SENSITIVITY(model, verified)[4]))
            assert 0. < score <= target
            print(f'Независимая оценка {score:.6f} при допуске {target:.6f}.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--search-output', type=Path, help='Записать заново найденное поле для повтора в Excel.')
    main(parser.parse_args().search_output)
