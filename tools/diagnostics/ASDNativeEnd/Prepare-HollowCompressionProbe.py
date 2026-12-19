"""ДЛЯ ТЕСТОВ. Готовит общую фазу, прогноз и отдельное контрольное равновесие."""

import argparse
from pathlib import Path
from runpy import run_path
from struct import pack
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np
from scipy.linalg import null_space


BALANCED = run_path(str(Path(__file__).parents[1] / 'Test-CoupledASDBalancedPhase.py'))
GUIDE, NATIVE = (BALANCED[key] for key in ('GUIDE', 'NATIVE'))
EXPERIMENT = Path('tests/fixtures/CoupledStandardHollowStartStep20261219.zip')
OPERATORS = Path('tests/fixtures/CoupledStandardHollowMask21Output20261218.zip')
MAGIC = 0x31474348
PROJECTED = run_path(str(Path(__file__).parents[1] / 'Test-CoupledASDProjectedPhase.py'))


def load_group_code(checks):
    """Восстанавливает опубликованные исходники независимого фазового расчёта."""
    for name, folder in (('CoupledStandardCurrentCompressionGroup20261218.zip', 'Independent/'),
                         ('CoupledStandardHollowMxQyScale20261218.zip', '')):
        with ZipFile(Path('tests/fixtures') / name) as archive:
            for entry in archive.namelist():
                if entry.startswith(folder) and entry.endswith('.py'):
                    path = checks / Path(entry).name
                    if not path.exists():
                        path.write_bytes(archive.read(entry))
    return run_path(str(checks / 'Continue-ASDWithCompressionGroup20261218.py'))


def phase_basis(model, initial, point):
    """Готовит касательные координаты с отдельным масштабом множителя нагрузки."""
    gradient = model.material_jacobian(initial, point)
    jacobian = model.mechanical_jacobian(initial)
    norms = np.linalg.norm(jacobian, axis=0)
    scales = np.ones(model.size)
    scales[model.n:] = np.median(norms[:model.n]) / norms[model.n:]
    basis = scales[:, None] * null_space((gradient * scales)[None, :])
    normal = np.r_[gradient[:model.n], np.zeros(model.size - model.n)]
    normal /= np.linalg.norm(normal)
    return basis, normal, jacobian


def restore_forecast_phase(model, trial, normal, width, point, target):
    """Возвращает пробу в материальную фазу и проверяет пространственное продолжение."""
    for _ in range(6):
        gap = model.phase_value(trial, point) - target
        if abs(gap) <= 1.e-10:
            break
        slope = model.material_jacobian(trial, point) @ normal
        if slope <= 0.:
            break
        trial = trial - (gap / slope) * normal
    if abs(model.phase_value(trial, point) - target) > 1.e-10:
        return None
    length = np.linalg.norm(trial[:model.n])
    if length > 2. * width or model.b.axis @ trial[:model.n] < .5 * length:
        return None
    return trial


def damped_forecast(model, initial, width, point, target):
    """Демпфирует прогноз в касательной к материальной фазе и заново восстанавливает фазу."""
    basis, normal, _ = phase_basis(model, initial, point)
    correction = PROJECTED['projected_seed'](model, initial, basis, width)
    original_error = max(abs(model.evaluate(initial)[4]))
    best = initial
    best_error = original_error
    for fraction in (1., .5, .25, .125):
        trial = restore_forecast_phase(model, initial + fraction * (basis @ correction),
                                       normal, width, point, target)
        if trial is None:
            continue
        error = max(abs(model.evaluate(trial)[4]))
        if error < best_error:
            best, best_error = trial, error
    assert best_error < original_error
    print(f'Нормированная невязка прогноза {original_error:.6f} → {best_error:.6f}.')
    return best


def soft_forecast(model, initial, width, point, target, side):
    """Пробует заданную сторону наименее чувствительного направления касательной."""
    basis, normal, jacobian = phase_basis(model, initial, point)
    _, singular, right = np.linalg.svd(jacobian @ basis, full_matrices=False)
    direction = basis @ right[-1]
    physical = direction[:model.n]
    sign = np.sign(physical[np.argmax(abs(physical))])
    increment = side * sign * (.5 * width / np.linalg.norm(physical)) * direction
    for fraction in (1., .5, .25):
        trial = restore_forecast_phase(model, initial + fraction * increment, normal, width, point, target)
        if trial is not None:
            trial = model.balance_load(trial, width)
            print(f'Сторона слабого режима {side:+d}, доля приращения {fraction:.3f}, '
                  f'крайние сингулярные числа {singular[0]:.6g} и {singular[-1]:.6g}.')
            return trial
    raise ValueError('Не восстановлена фаза пространственной пробы.')


def prepare(destination, predictor='secant', steps=1, soft_side=0):
    """Использует только принятую историю для прогноза; найденное поле хранит отдельно."""
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, EXPERIMENT)
        ref = root / 'HollowReference'
        ref.mkdir()
        with ZipFile(OPERATORS) as archive:
            for name in ('TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'):
                (ref / name).write_bytes(archive.read('Reference/' + name))

        trial = root / 'Hollow34StepEconomy20261219/Normalized'
        exercise = GUIDE['read'](trial / 'EarlierCurrentCompressionContinuation.json')
        item = next(row for row in exercise['trials'] if row['accepted'])
        first = exercise['index']
        group = load_group_code(root / 'Checks')
        arc = group['ARC']
        section, law, dense, offset, direction, states, _ = arc['original_history'](
            trial / 'Cases/full-34-1', ref, first)
        coarse, axis, rate, scale = arc['build'](section, law, dense, offset, direction, states, 'window')
        model = group['CurrentCompressionGroup'](coarse.b, dense, explicit_reactions=False)
        model.b.axis = axis
        tangent = np.r_[axis, rate]
        model.set_group(np.zeros(model.size), tangent, exercise['group_size'], 'current')
        np.testing.assert_array_equal(model.indices + 1, item['points'])
        np.testing.assert_allclose(model.weights, item['weights'], rtol=2.e-13, atol=1.e-15)
        width = item['width'] / scale['scale']
        forecast = width * tangent * item['bracket']
        forecast = model.balance_load(forecast, width)
        if predictor == 'damped':
            for _ in range(steps):
                forecast = damped_forecast(model, forecast, width, int(model.indices[0]), item['target'])
        if soft_side:
            forecast = soft_forecast(model, forecast, width, int(model.indices[0]), item['target'], soft_side)
        field, guess, *_ = model.evaluate(forecast)
        base = model.phase_value(np.zeros(model.size), int(model.indices[0]))
        witness = np.array(item['field'])
        assert base == item['start'] and width > 0. and item['target'] > base
        assert len(field) == len(witness) == states.shape[1] - 2
        destination.mkdir(parents=True, exist_ok=True)
        (destination / 'CondensedPrefix.bin').write_bytes(
            pack('<ii', first, len(field)) + states.astype('<f8').tobytes())
        payload = bytearray(pack('<4i5d', MAGIC, len(field), len(model.indices), first - 15,
                                 item['width'] / 1000., dense.limit * base, dense.limit * item['target'],
                                 guess, item['factor']))
        for index, weight in zip(model.indices, model.weights):
            station, point = divmod(int(index), section.nc)
            payload.extend(pack('<iid', point + 1, station - 1, weight))
        payload.extend(field.astype('<f8').tobytes())
        payload.extend(witness.astype('<f8').tobytes())
        (destination / 'HollowCompressionProbe.bin').write_bytes(payload)
        print(f'Полей {first}, шаг {item["width"]:.6f} ‰, переданный прогноз λ = {guess:.9f}, '
              f'контрольное равновесие λ = {item["factor"]:.9f}.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('destination', type=Path)
    parser.add_argument('--predictor', choices=('secant', 'damped'), default='secant')
    parser.add_argument('--steps', type=int, choices=(1, 2), default=1)
    parser.add_argument('--soft-side', type=int, choices=(-1, 0, 1), default=0)
    args = parser.parse_args()
    if args.predictor == 'secant' and args.steps != 1:
        parser.error('Число поправок относится к демпфированному прогнозу.')
    prepare(args.destination, args.predictor, args.steps, args.soft_side)
