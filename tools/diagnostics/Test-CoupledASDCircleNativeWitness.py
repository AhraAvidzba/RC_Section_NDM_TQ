"""ДЛЯ ТЕСТОВ. Сверяет отклик VBA на независимых равновесиях кругового сечения."""

import argparse
import csv
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


BRANCH = run_path(str(Path(__file__).with_name('Test-CoupledASDCircleBranchChoice.py')))
GUIDE, NATIVE = (BRANCH[name] for name in ('GUIDE', 'NATIVE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardCircleNativePhase20261219.zip')
WITNESS = 'Circle49NativeMaterialWitness20261219/Cases/full-49-1'
PHASE = 'Circle49NativePhasePrefix20261219/Cases/full-49-1'
BAND = 'Circle49NativePhaseBand20261219/Cases/full-49-1'
BAND_WITNESS = 'Circle49NativePhaseBandWitness20261219/Cases/full-49-1'


def files(case):
    """Проверяет соответствие выгрузки исходным настройкам и локальной сборке."""
    result, = GUIDE['read'](case.parent / 'Latest.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert build['Modules'] == ['CCoupledFieldContinuation', 'CCoupledFieldPeakSearch']
    assert raw['full'] and raw['mask'] == 49 and raw['geometryFixture'] == 'Circle'
    assert raw['actualForcePointCount'] == 100 and raw['compressionLimit'] == .0035
    assert raw['steelLimits'] == [.025] * 4 and raw['searchSeconds'] == result['budget'] == 240
    assert raw['loadsAtPoint'] == [-100., -8., 3., 1., 12., -9.] and raw['offset'] == [15., -20.]
    assert raw['strength'][2][29] == 'OK' and raw['strength'][2][51] == result['status']
    return raw, result


def chart(case):
    """Читает данные графика из локальной книги или из сохранённого XML."""
    route = case / 'Route.xlsm'
    if route.exists():
        with route.open('rb') as stream:
            name, values = GUIDE['BAND']['EVENT']['CHART'](stream)
        assert name == 'Нагружение'
        return np.asarray(values)
    return BRANCH['STOCK']['chart'](case)


def verify_witness(root, case, reference, audit):
    """Сверяет значения из таблицы, графика и повторного вычисления материалов по полям."""
    raw, result = files(case)
    assert result['status'] == 'OK' and result['confirmed'] and 0. < result['seconds'] < 240.
    states, material = GUIDE['CTRL']['verify_material'](case, reference, audit)
    baseline = GUIDE['SENS']['DATA']['ORDER']['fields'](root / BRANCH['COMPRESSION'])
    n = BRANCH['REPLAY_PREFIX']
    np.testing.assert_array_equal(states[:n], baseline[:n])
    independent = GUIDE['read'](root / 'Checks/CircleIndependentContinuation.json')['attempts']
    last = GUIDE['read'](root / 'Checks/CircleIndependentSiblings.json')[-1]['refined']
    expected = [[1., row['factor'], *row['field']] for row in [*independent[:-1], last]]
    np.testing.assert_array_equal(states[n:], expected)
    curve = chart(case)
    assert len(states) == len(curve) == 103
    np.testing.assert_allclose(curve[:, 1], states[:, 1], rtol=0., atol=1.e-10)
    peak = float(np.max(states[:, 1]))
    assert np.argmax(states[:, 1]) + 1 == 74 and result['factor'] == raw['strength'][2][37] == peak
    expected_loads = np.asarray(raw['loadsAtPoint']) * [peak, 1., 1., 1., peak, peak]
    np.testing.assert_allclose(result['efforts'], expected_loads, rtol=0., atol=1.e-9)
    np.testing.assert_array_equal(raw['strength'][2][38:44], result['efforts'])
    with (case / 'TestMaterialWitness.csv').open(encoding='cp1251', newline='') as stream:
        witness = list(csv.reader(stream))
    assert len(witness) == 45
    for row in witness[:42]:
        assert row[2:4] == ['0', 'OK'] and 0. <= float(row[5]) <= 1.
    assert all(row[2] == '1' for row in witness[-3:])
    assert [row[3] for row in witness[-3:]] == ['оценка нагрузки', 'оценка нагрузки', 'OK']
    final = witness[-1]
    assert 0.99 <= float(final[6]) <= 1.
    np.testing.assert_allclose(float(final[6]), material[-1][0], atol=1.e-10, rtol=0.)
    end_error = (float(final[10]) + float(final[11])) / float(final[4])
    assert 0.0199 < end_error <= .02
    assert float(final[5]) <= 1. and final[7:10] == ['21', '-1', '2']
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Пик ветви; предел деформации бетона при сжатии.' in report
    print('Проверено полей', len(states), 'максимум λ', peak,
          'материальное окончание', final[4], 'относительная оценка', end_error)


def verify_phase(case, reference, audit, prefix):
    """Проверяет заново найденные поля, сохранение исходной истории и публикацию предела."""
    raw, result = files(case)
    states, material = GUIDE['CTRL']['verify_material'](case, reference, audit)
    np.testing.assert_array_equal(states[:len(prefix)], prefix)
    curve = chart(case)
    with (case / 'TestPhaseOnly.csv').open(encoding='ascii', newline='') as stream:
        attempts = np.asarray(list(csv.reader(stream)), dtype=np.float64)
    accepted = attempts[attempts[:, 3] == 1.]
    assert len(accepted) == len(states) - len(prefix) and len(accepted) > 0
    np.testing.assert_array_equal(accepted[:, 0], np.arange(len(prefix), len(states)))
    np.testing.assert_allclose(accepted[:, 5], states[len(prefix):, 1], rtol=0., atol=1.e-10)
    assert np.all(accepted[:, 8] <= 2. * accepted[:, 4] * (1. + 1.e-12))
    assert np.all(accepted[:, 9] >= .5 * np.maximum(accepted[:, 8], accepted[:, 4]))
    assert 0. < attempts[-1, 11] < 240.
    row = raw['strength'][2]
    peak = float(np.max(states[:, 1]))
    if result['status'] == 'OK':
        assert result['confirmed'] and row[37] == result['factor'] == peak
        assert len(states) == len(curve)
        np.testing.assert_allclose(curve[:, 1], states[:, 1], rtol=0., atol=1.e-10)
        np.testing.assert_allclose(row[38:44], np.asarray(raw['loadsAtPoint']) * [peak, 1., 1., 1., peak, peak],
                                   rtol=0., atol=1.e-9)
        assert accepted[-1, 10] == 1. and .99 <= material[-1][0] <= 1.
    else:
        assert result['status'] == 'NumFail' and not result['confirmed'] and result['factor'] is None
        assert all(value is None for value in [*result['efforts'], *row[37:44]])
        assert not np.any(accepted[:, 10])
        # При отказе проверочная ветвь хранится в двоичной записи, а штатный отчёт оставляет график заданного НДС.
        assert len(curve) == 13
        np.testing.assert_allclose(curve[:-1, 1], states[:12, 1], rtol=0., atol=1.e-10)
        assert curve[-1, 1] == 1.025
    print(case.parents[1].name, result['status'], len(states), 'состояний, λ', peak,
          'максимальное использование сжатия', max(item[0] for item in material), 'с', attempts[-1, 11])
    return states, attempts


def verify_band_witness(case, reference, audit, history):
    """Различает подтверждённое материальное окончание и неопределённость прежнего максимума."""
    raw, result = files(case)
    assert result['status'] == 'NumFail' and not result['confirmed'] and result['factor'] is None
    assert 'Предел не отделён от заданной нагрузки' in result['reason']
    assert all(value is None for value in [*result['efforts'], *raw['strength'][2][37:44]])
    states, material = GUIDE['CTRL']['verify_material'](case, reference, audit)
    assert len(states) == 116
    np.testing.assert_array_equal(states[:-1], history[:115])
    assert .998 <= material[-1][0] <= 1.
    with (case / 'TestMaterialWitness.csv').open(encoding='cp1251', newline='') as stream:
        first, final = csv.reader(stream)
    assert first[3] == 'оценка нагрузки' and final[3] == 'OK'
    end_error = (float(final[10]) + float(final[11])) / float(final[4])
    assert .019 < end_error <= .02
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Погрешность охватывает заданную нагрузку (lambda = 1)' in report
    assert 'предел 0.0035' in report
    print('Сжатие подтверждено с относительной оценкой', end_error,
          'максимум ветви не отделён от λ = 1')


def main(folder=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        for archive in (BRANCH['ARCHIVE'], BRANCH['CIRCLE']):
            NATIVE['load_runs'](root, archive)
        if folder is None:
            NATIVE['load_runs'](root, ARCHIVE)
        base = folder or root
        verify_witness(root, base / WITNESS, reference, audit)
        previous = GUIDE['SENS']['DATA']['ORDER']['fields'](root / BRANCH['COMPRESSION'])
        phase, attempts = verify_phase(base / PHASE, reference, audit, previous[:BRANCH['REPLAY_PREFIX']])
        assert len(phase) == 113 and attempts[-1, 6] >= .99 and attempts[-1, 3] == 0.
        if folder is None or (base / BAND).exists():
            band, _ = verify_phase(base / BAND, reference, audit, phase)
            if folder is None or (base / BAND_WITNESS).exists():
                verify_band_witness(base / BAND_WITNESS, reference, audit, band)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--folder', type=Path, help='Каталог с результатами запуска Excel.')
    main(parser.parse_args().folder)
