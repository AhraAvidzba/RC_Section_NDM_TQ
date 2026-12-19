"""ДЛЯ ТЕСТОВ. Сверяет двухдиагональную доверительную поправку на матрицах ASD."""

import argparse
from math import copysign, hypot, sqrt
from pathlib import Path
from runpy import run_path
from struct import Struct
from tempfile import TemporaryDirectory

import numpy as np
from scipy.linalg import svd


PREVIOUS = run_path(str(Path(__file__).with_name('Test-CoupledASDColdCompressionBoundReuse.py')))
GUIDE, NATIVE, CASE = (PREVIOUS[name] for name in ('GUIDE', 'NATIVE', 'CASE'))
MATERIAL = PREVIOUS['MATERIAL']
ARCHIVE = Path('tests/fixtures/CoupledStandardProjectedTrustReduction20261219.zip')
PILOT = 'Circle49ProjectedTrustCostsCold20261219'
PACKET = Struct('<iii3d')


def packets(path):
    """Читает размеры, параметры и массивы в порядке записи VBA."""
    data = path.read_bytes()
    offset = 0
    while offset < len(data):
        count, index, revision, radius, incoming, damping = PACKET.unpack_from(data, offset)
        offset += PACKET.size
        assert 1 <= count <= 1024 and radius > 0. and damping > 0.
        length = count * count + 2 * count
        values = np.frombuffer(data, dtype='<f8', count=length, offset=offset)
        offset += length * 8
        assert np.all(np.isfinite(values))
        matrix = values[:count * count].reshape(count, count)
        residual, direction = values[-2 * count:].reshape(2, count)
        yield index, revision, radius, incoming, damping, matrix, residual, direction
    assert offset == len(data)


def reflector(column):
    """Строит единичную нормаль Хаусхолдера с устойчивым выбором знака."""
    vector = column.copy()
    length = float(np.linalg.norm(vector))
    if length == 0.:
        return vector
    vector[0] += copysign(length, vector[0])
    return vector / np.linalg.norm(vector)


def bidiagonalize(matrix, residual):
    """Приводит A к верхней двухдиагональной форме и поворачивает правую часть."""
    work = matrix.copy()
    rhs = -residual.copy()
    right = []
    for column in range(matrix.shape[1]):
        vector = reflector(work[column:, column])
        trailing = work[column:, column:]
        trailing -= 2. * np.outer(vector, vector @ trailing)
        rhs[column:] -= 2. * vector * (vector @ rhs[column:])
        if column + 1 < matrix.shape[1]:
            vector = reflector(work[column, column + 1:])
            trailing = work[column:, column + 1:]
            trailing -= 2. * np.outer(trailing @ vector, vector)
            right.append(vector)
    return np.diag(work).copy(), np.diag(work, k=1).copy(), rhs[:matrix.shape[1]], right


def damped_bidiagonal(diagonal, upper, rhs, damping):
    """Вращениями добавляет регуляризацию и решает двухдиагональную систему без AᵀA."""
    count = len(diagonal)
    shift = sqrt(damping)
    r = np.empty(count)
    superdiag = np.empty(count - 1)
    projected = np.empty(count)
    carry = carry_rhs = 0.
    for i, amplitude in enumerate(diagonal):
        extra = hypot(shift, carry)
        condensed_rhs = (carry / extra) * carry_rhs
        r[i] = hypot(amplitude, extra)
        cosine, sine = amplitude / r[i], extra / r[i]
        projected[i] = cosine * rhs[i] + sine * condensed_rhs
        if i < count - 1:
            superdiag[i] = cosine * upper[i]
            carry = -sine * upper[i]
            carry_rhs = -sine * rhs[i] + cosine * condensed_rhs
    vector = projected
    vector[-1] /= r[-1]
    for i in range(count - 2, -1, -1):
        vector[i] = (vector[i] - superdiag[i] * vector[i + 1]) / r[i]
    inverse = vector.copy()
    inverse[0] /= r[0]
    for i in range(1, count):
        inverse[i] = (inverse[i] - superdiag[i - 1] * inverse[i - 1]) / r[i]
    derivative = -float(inverse @ inverse) / float(np.linalg.norm(vector))
    return vector, derivative


def lift(vector, right):
    """Возвращает только окончательную поправку в исходные координаты."""
    vector = vector.copy()
    for index in range(len(right) - 1, -1, -1):
        normal = right[index]
        tail = vector[index + 1:]
        tail -= 2. * normal * (normal @ tail)
    return vector


def compare(matrix, residual, damping, native):
    """Сопоставляет поправку, производную нормы и направление с SVD и штатным шагом."""
    # При положительной регуляризации координата полностью нулевого столбца равна нулю.
    active = np.any(matrix != 0., axis=0)
    assert np.any(active) and np.all(native[~active] == 0.)
    matrix, native = matrix[:, active], native[active]
    diagonal, upper, rhs, right = bidiagonalize(matrix, residual)
    vector, derivative = damped_bidiagonal(diagonal, upper, rhs, damping)
    projected = lift(vector, right)
    u, sigma, vt = svd(matrix, full_matrices=False)
    scale = sigma**2 + damping
    coefficients = -sigma * (u.T @ residual) / scale
    reference = vt.T @ coefficients
    norm = float(np.linalg.norm(reference))
    reference_derivative = -float((coefficients**2) @ (1. / scale)) / norm
    directional = projected * (np.linalg.norm(native) / np.linalg.norm(projected))
    return (np.linalg.norm(projected - reference) / norm,
            abs(derivative / reference_derivative - 1.),
            np.linalg.norm(directional - native) / np.linalg.norm(native))


def verify_rank_defect():
    """Проверяет зависимые активные столбцы и точно нулевую координату."""
    matrix = np.array([[1., 1., 0.], [2., 2., 0.], [0., 0., 0.]])
    residual = np.array([3., 6., 1.])
    for damping in (1.e-7, 1.e-3, 1.):
        value = -15. / (10. + damping)
        reference = np.array([value, value, 0.])
        difference = compare(matrix, residual, damping, reference)
        assert max(difference) < 1.e-6


def profile(case):
    """Сверяет тождество записей Excel и оценивает только измеренные вызовы."""
    timing = np.loadtxt(case / 'TestProjectedTrust.csv', delimiter=',', ndmin=2)
    assert timing.shape[1] == 15 and np.all(timing[:, 10:14] >= 0.)
    np.testing.assert_array_equal(timing[:, 0], np.arange(1, len(timing) + 1))
    sample = timing[timing[:, 14] == 1]
    data = list(packets(case / 'TestProjectedTrustPackets.bin'))
    assert len(sample) == len(data) and len(data) > 10
    errors = []
    for row, packet in zip(sample, data, strict=True):
        index, revision, radius, _, damping, matrix, residual, native = packet
        assert index == row[0] and revision == row[1]
        np.testing.assert_allclose([radius, damping], row[8:10], rtol=2.e-14, atol=0.)
        assert np.linalg.norm(native) <= 1.01 * radius
        errors.append(compare(matrix, residual, damping, native))
    maximum = np.max(errors, axis=0)
    print(f'Матриц {len(data)}, максимальное расхождение поправки с SVD {maximum[0]:.3g}, '
          f'производной {maximum[1]:.3g}, направления с VBA {maximum[2]:.3g}.')
    assert np.all(maximum < 1.e-6)
    print(f'Вызовов {len(timing)}, с регуляризацией {np.count_nonzero(timing[:, 9] > 0.)}, '
          f'итераций параметра {int(timing[:, 7].sum())}.')
    tangent, qr, correction, response = timing[:, 10:14].sum(axis=0)
    print(f'Сборка касательных {tangent:.3f} с, QR {qr:.3f} с, доверительное решение {correction:.3f} с, '
          f'пробный отклик {response:.3f} с.')


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    verify_rank_defect()
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREVIOUS['ARCHIVE'])
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        case, pilot, _, _ = PREVIOUS['COMPRESSION']['measure'](source, PILOT)
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        fields, _ = GUIDE['CTRL']['verify_material'](case, reference, audit)
        compare_case = root / PREVIOUS['LATE'] / CASE
        expected, = GUIDE['read'](compare_case.parent / 'Latest.json')
        assert pilot['confirmed'] and pilot['efforts'] == expected['efforts']
        np.testing.assert_array_equal(fields, GUIDE['SENS']['DATA']['ORDER']['fields'](compare_case))
        profile(case)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с опытным прогоном.')
    main(parser.parse_args().source)
