"""ДЛЯ ТЕСТОВ. Сверяет затраты продолжения и независимо проверяет поля опыта с ростом шага."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


PREVIOUS = run_path(str(Path(__file__).with_name('Test-CoupledASDCirclePeakCompressionSwitch.py')))
GUIDE, NATIVE, CASE = (PREVIOUS[name] for name in ('GUIDE', 'NATIVE', 'CASE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardCircleCompressionCost20261219.zip')
BASE = 'Circle49CompressionCosts20261219'
FEASIBLE = 'Circle49CompressionFeasible20261219'
WIDE = 'Circle49WidePhaseProfile20261219'


def measure(root, name):
    """Проверяет входы, статусы и непересекающиеся интервалы профильных проб."""
    case = root / name / CASE
    outcome, = GUIDE['read'](case.parent / 'Latest.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged']
    assert raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert len(raw['contours']) == 2 and raw['contours'][1][4] == 'Outer'
    assert raw['mask'] == outcome['mask'] == 49 and raw['searchSeconds'] == outcome['budget'] == 240
    assert raw['geometryFixture'] == 'Circle' and raw['actualForcePointCount'] == 100
    assert raw['full'] and raw['compressionLimit'] == .0035 and raw['steelLimits'] == [.025] * 4
    assert outcome['direct_status'] == 'OK'
    if outcome['confirmed']:
        assert outcome['status'] == 'OK' and raw['strength'][2][37] == outcome['factor']
        assert 0. < outcome['seconds'] <= 240.
        np.testing.assert_allclose(outcome['efforts'], np.asarray(raw['loadsAtPoint']) *
                                   [outcome['factor'], 1., 1., 1., outcome['factor'], outcome['factor']],
                                   atol=1.e-9, rtol=0.)
    else:
        assert outcome['status'] in {'TimeOut', 'NumFail'}
        assert raw['strength'][2][37:44] == [None] * 7 and raw['strength'][2][50] in (None, '')

    compression = np.loadtxt(case / 'TestCompressionCosts.csv', delimiter=',', ndmin=2)
    phase = np.loadtxt(case / 'TestCompressionPhaseCosts.csv', delimiter=',', ndmin=2)
    assert compression.shape[1] in (17, 19) and phase.shape[1] == 12
    assert np.all(compression[:, 7] >= compression[:, 6]) and np.all(compression[1:, 6] >= compression[:-1, 7])
    assert np.all(phase[:, 7] >= phase[:, 6]) and np.all(phase[:, 8] >= phase[:, 7])
    assert np.all(phase[1:, 6] >= phase[:-1, 8])
    parts = np.sum(compression[:, 8:12], axis=1)
    assert np.all(parts <= compression[:, 7] - compression[:, 6] + 1.e-9)
    print(f'{name}. {outcome["status"]}. Корректор сжатия {sum(compression[:, 7]-compression[:, 6]):.3f} с, '
          f'минимакс {sum(compression[:, 10]):.3f} с. Фазовых проб {len(phase)}, принято {int(sum(phase[:, 5]))}.')
    return case, outcome, compression, phase


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREVIOUS['ARCHIVE'])
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        baseline, materials = GUIDE['CTRL']['verify_material'](root / PREVIOUS['COLD'] / CASE, reference, audit)
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        _, standard, base_compression, base_phase = measure(source, BASE)
        assert standard['confirmed'] and standard['factor'] == max(baseline[:, 1])
        assert len(base_compression) == 24 and sum(base_compression[:, 5]) == 18
        assert len(base_phase) == 79 and sum(base_phase[:, 5]) == 56
        accepted = base_phase[base_phase[:, 5] == 1]
        np.testing.assert_allclose(accepted[:, 10], baseline[accepted[:, 0].astype(int), 1], atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(accepted[-1, 11], materials[-1][0], atol=1.e-10, rtol=0.)
        print(f'Независимо проверено полей исходной ветви {len(baseline)}.')
        _, feasible, feasibility, _ = measure(source, FEASIBLE)
        assert feasible['status'] == 'TimeOut' and len(feasibility) == 43
        assert sum(feasibility[:, 17]) == 170 and sum(feasibility[:, 18]) == 12

        wide_case, wide, compression, phase = measure(source, WIDE)
        np.testing.assert_array_equal(base_compression[:, :6], compression[:, :6])
        changed, = np.flatnonzero(phase[:, 2] < 0)
        assert tuple(phase[changed, :6]) == (80, 1, -1, 1, 1, 1)
        np.testing.assert_array_equal(phase[:changed, :6], base_phase[:changed, :6])
        np.testing.assert_array_equal(phase[:changed, 9:], base_phase[:changed, 9:])
        early_band = phase[(phase[:, 5] == 1) & (phase[:, 11] >= .99)][0]
        assert early_band[0] == 90 and early_band[7] < base_phase[(base_phase[:, 5] == 1) & (base_phase[:, 11] >= .99)][0, 7]
        assert np.isclose(max(phase[phase[:, 5] == 1, 11]), .999308255756636, atol=1.e-12)
        assert np.count_nonzero(phase[:, 8] - phase[:, 7] > 1.) == 7
        print(f'Одна укрупнённая проба принята. Фазовые проверки заняли {sum(phase[:, 8]-phase[:, 7]):.3f} с.')
        if (wide_case / 'TestAcceptedBranch.bin').exists():
            fields, material = GUIDE['CTRL']['verify_material'](wide_case, reference, audit)
            np.testing.assert_array_equal(fields[:60], baseline[:60])
            if wide['confirmed']:
                assert wide['factor'] == max(fields[:, 1]) and .99 <= material[-1][0] <= 1.
                score = PREVIOUS['MATERIAL']['PROBE']['terminal_score'](wide_case, reference, engine, fields)
                assert score['ratio'] <= .02
                print(f'Конечное сжатие {material[-1][0]:.6%}, оценка нагрузки {score["ratio"]:.6%}.')
            print(f'Независимо проверено полей {len(fields)}, максимум λ = {max(fields[:, 1]):.9f}.')
        else:
            assert wide['status'] == 'TimeOut'


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с тремя исходными прогонами.')
    main(parser.parse_args().source)
