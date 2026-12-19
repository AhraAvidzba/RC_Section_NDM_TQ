"""ДЛЯ ТЕСТОВ. Сверяет нижнюю опору максимума ASD на одной сохранённой истории."""

import csv
import struct
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


NATIVE = run_path(str(Path(__file__).with_name('Test-CoupledASDCircleNativeWitness.py')))
BRANCH, GUIDE = NATIVE['BRANCH'], NATIVE['GUIDE']
ARCHIVE = Path('tests/fixtures/CoupledStandardCirclePeakSupport20261219.zip')
PROBE = 'Circle49PeakPhaseAdmission20261219'
ALIGNED = 'Circle49PeakPhaseAligned20261219'
FIXED = 'Circle49PeakFixedLoad20261219'
TRUST = 'Circle49PeakTrustFixedLoad20261219'


def load_case(root, folder):
    """Читает вывод Excel и проверяет происхождение тестовой книги."""
    case = root / folder / 'Cases/full-49-1'
    raw = GUIDE['read'](case / 'InputToResults.json')
    result, = GUIDE['read'](case.parent / 'Latest.json')
    build = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged']
    assert raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert raw['mask'] == 49 and raw['geometryFixture'] == 'Circle' and raw['full']
    assert raw['actualForcePointCount'] == 100 and raw['compressionLimit'] == .0035
    with (case / 'TestMaterialPeakSupport.csv').open(encoding='ascii', newline='') as stream:
        rows = list(csv.reader(stream))
    return case, raw, result, rows


def verify_result(root, reference, audit):
    """Проверяет одинаковую историю до сжатия, опубликованный максимум и его нижнюю границу."""
    baseline, before, rejected, [probe] = load_case(root, PROBE)
    aligned, after, accepted, [support] = load_case(root, ALIGNED)
    assert rejected['status'] == 'NumFail' and not rejected['confirmed'] and rejected['factor'] is None
    assert accepted['status'] == 'OK' and accepted['confirmed'] and 0 < accepted['seconds'] < 240
    assert before['strength'][2][37:44] == [None] * 7
    states, material = GUIDE['CTRL']['verify_material'](aligned, reference, audit)
    np.testing.assert_array_equal(states, GUIDE['SENS']['DATA']['ORDER']['fields'](baseline))
    assert len(states) == 116 and .99 <= material[-1][0] <= 1.
    peak = float(np.max(states[:, 1]))
    assert np.argmax(states[:, 1]) + 1 == 68 and after['strength'][2][37] == accepted['factor'] == peak
    assert support[:3] == probe[:3] and support[4] == '1' and probe[4] == '0'
    assert support[6] == 'lower bound' and probe[6].startswith('drift=')
    assert int(support[0]) == 63
    np.testing.assert_allclose(float(support[2]), states[62, 1], atol=1.e-11, rtol=0.)
    lower = float(support[2]) - float(support[3])
    assert 1. < lower < peak and (peak-lower)/peak < .02
    np.testing.assert_allclose(NATIVE['chart'](aligned)[:, 1], states[:, 1], atol=1.e-10, rtol=0.)
    efforts = np.asarray(after['loadsAtPoint']) * [peak, 1., 1., 1., peak, peak]
    np.testing.assert_allclose(accepted['efforts'], efforts, atol=1.e-9, rtol=0.)
    np.testing.assert_array_equal(after['strength'][2][38:44], accepted['efforts'])
    witness = aligned.parents[1] / 'docs/regression/PeakSupportWitness.bin'
    index, dofs, factor = struct.unpack_from('<iid', witness.read_bytes())
    assert index == 63 and dofs == states.shape[1] - 2 and factor == states[62, 1]
    print(f'Проверено полей: {len(states)}. Максимум λ = {peak:.6f}. Нижняя опора λ = {lower:.6f}.')
    return states


def verify_automatic_trials(root, states):
    """Проверяет сохранение нагрузки и истории при двух автоматических поправках."""
    for folder in (FIXED, TRUST):
        case, raw, result, rows = load_case(root, folder)
        assert result['status'] == 'NumFail' and not result['confirmed'] and result['factor'] is None
        assert raw['strength'][2][37:44] == [None] * 7
        np.testing.assert_array_equal(states, GUIDE['SENS']['DATA']['ORDER']['fields'](case))
        assert len(rows) == 9
        for row, index in zip(rows, range(68, 59, -1), strict=True):
            assert row[4] == '0' and int(row[0]) == index and row[1] == row[2]
            np.testing.assert_allclose(float(row[1]), states[index - 1, 1], atol=1.e-11, rtol=0.)
        estimate, seconds = float(rows[0][3]), float(rows[-1][5])
        assert 0.02 * states[67, 1] < estimate < 6.
        assert 0. < seconds < 240.
        print(f'{folder}: оценка у максимума {estimate:.6f}, подтверждения нет.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        NATIVE['NATIVE']['load_runs'](root, ARCHIVE)
        states = verify_result(root, reference, audit)
        verify_automatic_trials(root, states)


if __name__ == '__main__':
    main()
