"""ДЛЯ ТЕСТОВ. Сверяет минимакс VBA с полной задачей по материальным границам."""

import argparse
from pathlib import Path
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory

import numpy as np
from scipy.optimize import linprog


SOFT = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowSoftModes.py')))
PREPARE, NATIVE, GUIDE, REFINE = (SOFT[name] for name in ('PREPARE', 'NATIVE', 'GUIDE', 'REFINE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowBranchPackets20261219.zip')
PACKETS = NATIVE['PILOT'] + '/DelayedLP'


def minimize(residual, jacobian, planes, limits, radius):
    """Строит эпиграф максимальной абсолютной невязки и проверяет оптимум."""
    count = jacobian.shape[1]
    matrix = np.vstack((
        np.column_stack((np.vstack((jacobian, -jacobian)), -np.ones(2 * len(residual)))),
        np.column_stack((planes, np.zeros(len(limits)))),
    ))
    rhs = np.r_[-residual, residual, limits]
    objective = np.r_[np.zeros(count), 1.]
    widths = [(-radius, radius)] * count + [(0., None)]
    result = linprog(objective, A_ub=matrix, b_ub=rhs, bounds=widths, method='highs')
    assert result.success, result.message
    return result.x[:-1], result.fun


def delayed_rows(residual, jacobian, planes, limits, radius):
    """Добавляет за проход до 24 нарушенных границ и проверяет все исходные строки."""
    indices = np.empty(0, dtype=int)
    examined = 0
    while True:
        examined += 1
        step, value = minimize(residual, jacobian, planes[indices], limits[indices], radius)
        violation = planes @ step - limits
        missing = np.flatnonzero(violation > 1.e-9)
        if not len(missing):
            return indices, step, value, examined
        assert not np.intersect1d(indices, missing).size
        worst = missing[np.argsort(-violation[missing], kind='stable')[:24]]
        indices = np.r_[indices, worst]


def compare_packet(folder, residual, matrix, planes, limits, radius, expected_count, native_selection):
    """Сверяет запись задачи, оптимум VBA и допустимость по всем границам."""
    data = (folder / 'LP.bin').read_bytes()
    rows, columns = unpack_from('<ii', data)
    assert matrix.shape == (rows, columns)
    values = np.frombuffer(data[8:], dtype='<f8')
    np.testing.assert_allclose(values[:rows * columns], matrix.ravel(), rtol=2.e-12, atol=1.e-8)
    np.testing.assert_allclose(values[rows * columns:rows * (columns + 1)], residual, atol=1.e-8)
    np.testing.assert_array_equal(values[-1 - columns:-1], np.full(columns, radius))
    data = (folder / 'Planes.bin').read_bytes()
    count, = unpack_from('<i', data)
    full_set = count == len(limits)
    assert full_set or (not native_selection and count == expected_count)
    material = np.frombuffer(data[4:], dtype='<f8')
    saved_planes = material[:count * columns].reshape(count, columns)
    saved_limits = material[count * columns:]
    data = (folder / 'Step.bin').read_bytes()
    pivots, seconds, value = unpack_from('<idd', data)
    actual = np.frombuffer(data[20:], dtype='<f8')
    assert pivots > 0 and seconds >= 0. and len(actual) == columns
    assert max(abs(actual)) <= radius and max(planes @ actual - limits) < 1.e-9
    assert max(saved_planes @ actual - saved_limits) < 1.e-9
    np.testing.assert_allclose(value, max(abs(residual + matrix @ actual)), rtol=1.e-9)
    expected, optimum = minimize(residual, matrix, planes, limits, radius)
    indices, sparse, sparse_value, _ = delayed_rows(residual, matrix, planes, limits, radius)
    examined = 1
    if full_set:
        np.testing.assert_allclose(saved_planes, planes, rtol=1.e-10, atol=1.e-10)
        np.testing.assert_allclose(saved_limits, limits, atol=1.e-12)
    else:
        np.testing.assert_allclose(saved_planes, planes[indices], rtol=1.e-10, atol=1.e-10)
        np.testing.assert_allclose(saved_limits, limits[indices], atol=1.e-12)
    if native_selection:
        examined, count, available = np.loadtxt(folder / 'DelayedRows.csv', delimiter=',', dtype=int)
        assert 0 < examined <= count <= available == len(limits)
    np.testing.assert_allclose([value, values[-1], sparse_value], optimum, rtol=1.e-9)
    np.testing.assert_allclose(actual, expected, rtol=1.e-9, atol=1.e-11)
    np.testing.assert_allclose(sparse, expected, rtol=1.e-9, atol=1.e-11)
    print(f'{folder.name}. Границ {count} из {len(limits)}, задач {examined}, '
          f'перестановок базиса в последней задаче VBA {pivots}, {seconds:.3f} с, норма {value:.9f}.')
    return actual


def verify_run(root, source):
    """Применяет обе поправки VBA последовательно к одной замороженной истории."""
    pilot = root / NATIVE['PILOT']
    build = GUIDE['read'](pilot / 'docs/regression/CodeUpdate.json')
    native = GUIDE['read'](source / 'NativeRun.json')
    assert native['ReadOnly'] and native['SourceSHA256'] == build['WorkbookSHA256']
    native_selection = native.get('DelayedRows', False)
    assert [row['Case'] for row in native['Results']] == ['Pass1', 'Pass2']
    assert all(row['Result'] == 'TOTAL_MINIMAX: passed=1; failed=0' for row in native['Results'])
    reference = root / 'HollowReference'
    NATIVE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', reference, (
        'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
    group = PREPARE['load_group_code'](root / 'Checks')
    arc = group['ARC']
    case = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
    section, law, dense, offset, direction, states, _ = arc['original_history'](case, reference, 48)
    coarse, axis, rate, _ = arc['build'](section, law, dense, offset, direction, states, 'window')
    model = group['CurrentCompressionGroup'](coarse.b, dense, explicit_reactions=False)
    model.b.axis = axis
    model.set_group(np.zeros(model.size), np.r_[axis, rate], 6, 'current')
    point = int(model.indices[0])
    initial = GUIDE['read'](pilot / 'NearBalance/Plan/Forecast.json')
    current = model.coordinates(np.asarray(initial['field']), initial['factor'])
    target = initial['controlled']
    width = 1.5
    radius = .003 * width
    for index, (length, fraction) in enumerate(((85, .125), (101, .0625)), 1):
        basis, normal, jacobian = PREPARE['phase_basis'](model, current, point)
        problem = REFINE['linearized_problem'](model, current, basis, jacobian, radius, group['TANGENT'])
        step = compare_packet(source / f'Pass{index}', *problem, radius, length, native_selection)
        corrected = current + fraction * (basis @ step)
        current = PREPARE['restore_forecast_phase'](model, corrected, normal, width, point, target)
        assert current is not None
    outcome = model.check(current, width, target, point)
    assert outcome['accepted'] and max(outcome['equilibrium'].values()) <= 1.
    np.testing.assert_allclose(outcome['factor'], 117.559138395915, rtol=1.e-9)
    print(f'Нелинейная проверка двух поправок VBA. λ = {outcome["factor"]:.9f}, '
          f'невязки {outcome["equilibrium"]}.')


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], NATIVE['ARCHIVE'], SOFT['ARCHIVE']):
            PREPARE['NATIVE']['load_runs'](root, archive)
        if source is not None:
            verify_run(root, source)
        else:
            PREPARE['NATIVE']['load_runs'](root, ARCHIVE)
            verify_run(root, root / PACKETS)
            verify_run(root, root / NATIVE['PILOT'] / 'AllFacesLP')
            verify_run(root, root / NATIVE['PILOT'] / 'AllFacesCold')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с результатами частного опыта.')
    main(parser.parse_args().source)
