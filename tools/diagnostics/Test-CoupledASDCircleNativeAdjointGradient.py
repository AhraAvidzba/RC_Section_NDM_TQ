"""ДЛЯ ТЕСТОВ. Сверяет производную неопределённости нагрузки в VBA с разностями."""

import csv
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


SUPPORT = run_path(str(Path(__file__).with_name('Test-CoupledASDCirclePeakSupport.py')))
GUIDE = SUPPORT['GUIDE']
NATIVE = SUPPORT['NATIVE']['NATIVE']
ARCHIVE = Path('tests/fixtures/CoupledStandardCircleNativeAdjointGradient20261219.zip')
PROBE = 'Circle49NativeAdjointGradientB20261219'
WINDOW = 'Circle49NativeAdjointWindow20261219'


def verify_case(root, folder, states, indices):
    """Проверяет неизменную ветвь, статус и отсутствие публикации неподтверждённого предела."""
    case, raw, result, rows = SUPPORT['load_case'](root, folder)
    assert result['status'] == 'NumFail' and not result['confirmed'] and result['factor'] is None
    assert raw['strength'][2][37:44] == [None] * 7
    np.testing.assert_array_equal(states, GUIDE['SENS']['DATA']['ORDER']['fields'](case))
    assert [int(row[0]) for row in rows] == list(indices)
    for row in rows:
        assert row[1] == row[2] and row[4] == '0'
        assert abs(float(row[1]) - states[int(row[0]) - 1, 1]) < 1.e-11
        upper_error = float(row[3])
        allowed = float(row[1]) - .98 * max(states[:, 1])
        assert upper_error > allowed > 0.
    assert 0. < float(rows[-1][5]) < 240.
    with (case / 'TestPeakGradient.csv').open(encoding='ascii', newline='') as stream:
        derivatives = np.asarray(list(csv.reader(stream)), dtype=np.float64)
    assert np.all(np.isfinite(derivatives)) and np.all(derivatives[:, -1] > 0.)
    if folder == PROBE:
        assert derivatives.shape == (1, 4)
        analytic, differential = derivatives[0, 1:3]
        assert analytic < 0.
        np.testing.assert_allclose(analytic, differential, rtol=2.e-8, atol=1.e-9)
    else:
        assert derivatives.shape == (27, 5)
        np.testing.assert_array_equal(derivatives[:, 1], np.tile([0, 1, 19], len(indices)))
        np.testing.assert_allclose(derivatives[:, 0], np.repeat(states[np.asarray(indices) - 1, 1], 3),
                                   rtol=0., atol=1.e-11)
        relative = abs(derivatives[:, 2] - derivatives[:, 3]) / np.maximum(1., abs(derivatives[:, 3]))
        assert np.sum(relative < 1.e-4) >= 24 and relative.max() < .012
        print(f'Производных: {len(relative)}. Наибольшее расхождение {relative.max():.4%}.')
    print(folder, f'наименьшая оценка {min(float(row[3]) for row in rows):.6f}.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        NATIVE['load_runs'](root, SUPPORT['ARCHIVE'])
        NATIVE['load_runs'](root, ARCHIVE)
        case = root / SUPPORT['ALIGNED'] / 'Cases/full-49-1'
        states = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
        assert len(states) == 116
        verify_case(root, PROBE, states, [63])
        verify_case(root, WINDOW, states, range(68, 59, -1))


if __name__ == '__main__':
    main()
