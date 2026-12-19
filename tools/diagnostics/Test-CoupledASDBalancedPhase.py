"""ДЛЯ ТЕСТОВ. Сверяет фазовую поправку рабочего ASD на холодной ветви и двух контрольных путях."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TOOLS = Path(__file__).with_name('Test-CoupledASDExactLinearColdPhase.py')
PHASE = run_path(str(TOOLS))
GUIDE, NATIVE, PREVIOUS = (PHASE[name] for name in ('GUIDE', 'NATIVE', 'PREVIOUS'))
RECOVERY = run_path(str(TOOLS.with_name('Test-CoupledASDRecoveryTurn.py')))
ARCHIVE = Path('tests/fixtures/CoupledStandardBalancedPhase20261219.zip')
PILOT = 'Circle49BalancedPhaseIntegration20261219'


def verify_turn(case, fields):
    """Восстанавливает включение корректора по двум принятым секущим."""
    recorded, factor, previous, earlier, recent, preceding, distance, started = np.loadtxt(
        case / 'TestPhaseTurn.csv', delimiter=',')
    index = int(recorded)
    assert index == PHASE['PREFIX'] and started > 0. and 0. < distance <= recent
    np.testing.assert_allclose(fields[index-3:index, 1], [earlier, previous, factor], rtol=2.e-14)
    slope = (previous - factor) / recent
    prior_slope = (earlier - previous) / preceding
    np.testing.assert_allclose(distance, .5 * (recent + preceding) * slope / (prior_slope - slope), rtol=2.e-12)


def verify_circle_turn(pilot, root, reference, audit, engine):
    """Проверяет полученное без сохранённого префикса материальное окончание обоих режимов."""
    prepared = pilot / 'docs/regression'
    assert not (prepared / 'CondensedPrefix.bin').exists()
    assert not (prepared / 'PeakSupportWitness.bin').exists()
    continuation = (pilot / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
    assert 'TestLoadCondensedPrefix' not in continuation and 'PostTurnPhaseWidth(factor)' in continuation
    expected = root / PHASE['COLD'] / 'Cases/full-49-1'
    original = GUIDE['SENS']['DATA']['ORDER']['fields'](expected)
    pair = []
    for mode in ('full', 'peak'):
        case = pilot / f'Cases/{mode}-49-1'
        result, fields, indicators = PHASE['read_native'](case, reference, audit, mode)
        assert result['confirmed'] and len(fields) == len(original) == 60
        report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
        assert 'Предел деформации бетона при сжатии'.lower() in report.lower()
        PHASE['terminal'](case, reference, engine, result, fields, indicators)
        verify_turn(case, fields)
        np.testing.assert_array_equal(fields[:PHASE['PREFIX']], original[:PHASE['PREFIX']])
        np.testing.assert_allclose(fields[:, 1], original[:, 1], rtol=0., atol=1.e-4)
        pair.append(fields)
    np.testing.assert_array_equal(*pair)


def verify_circle_control(pilot, root, reference, audit):
    """Сверяет ранее подтверждённую материальную ветвь на другом пути круглого сечения."""
    latest = GUIDE['read'](pilot / 'Cases/Latest.json')
    build = GUIDE['read'](pilot / 'docs/regression/CodeUpdate.json')
    earlier = root / RECOVERY['CIRCLE'] / 'Circle59'
    old_rows = GUIDE['read'](earlier / 'Latest.json')
    for mode in ('full', 'peak'):
        result, = [row for row in latest if row['mask'] == 59 and row['mode'] == mode]
        case = pilot / 'Cases' / result['folder']
        raw = GUIDE['read'](case / 'InputToResults.json')
        old, = [row for row in old_rows if row['mode'] == mode]
        assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
        assert raw['actualForcePointCount'] == 100 and raw['mask'] == 59 and raw['geometryFixture'] == 'Circle'
        assert result['status'] == result['direct_status'] == 'OK' and result['confirmed']
        assert 0. < result['seconds'] <= result['budget']
        assert not (case / 'TestPhaseTurn.csv').exists()
        fields, indicators = GUIDE['CTRL']['verify_material'](case, reference, audit)
        curve = RECOVERY['STOCK']['chart'](earlier / old['folder'])
        assert len(fields) == len(curve) == 44 and indicators[-1][0] >= .99
        np.testing.assert_allclose(fields[:, 1], curve[:, 1], rtol=0., atol=1.e-10)
        np.testing.assert_allclose(result['efforts'], old['efforts'], rtol=0., atol=1.e-9)
        print(f'Круг N+Mx+T+Qx+Qy, {mode}. λ = {result["factor"]:.9f}, '
              f'{len(fields)} равновесий, {result["seconds"]:.3f} с.', flush=True)


def verify_pointed(pilot, root, reference, audit):
    """Сверяет трудный быстрый путь с подтверждённым пиком и фиксирует фактический исход попыток."""
    earlier = root / RECOVERY['CHECKED'] / 'Pointed59/peak-59-1'
    saved = GUIDE['read'](earlier.parent / 'Latest.json')
    expected, = [row for row in saved if row['mode'] == 'peak']
    full = root / 'PointedSlidingFull20261219/Cases/full-59-1'
    previous_fields = GUIDE['SENS']['DATA']['ORDER']['fields'](full)
    for label in ('PointedPeak', 'PointedPeakRepeat', 'PointedBaseline'):
        result, = GUIDE['read'](pilot / label / 'Latest.json')
        case = pilot / label / result['folder']
        raw = GUIDE['read'](case / 'InputToResults.json')
        build_name = 'SeedCodeUpdate.json' if label == 'PointedBaseline' else 'CodeUpdate.json'
        build = GUIDE['read'](pilot / 'docs/regression' / build_name)
        assert raw['source'].lower() == build['WorkbookSHA256'].lower()
        assert result['status'] in {'OK', 'TimeOut'} and result['direct_status'] == 'OK'
        assert raw['actualForcePointCount'] == 100 and raw['mask'] == 59 and raw['geometryFixture'] == 'PointedSection'
        assert result['budget'] == raw['searchSeconds'] == 120 and not raw['full']
        assert not (case / 'TestPhaseTurn.csv').exists()
        if result['confirmed']:
            assert result['status'] == 'OK' and 0. < result['seconds'] <= result['budget']
            assert result['factor'] == expected['factor'] and result['efforts'] == expected['efforts']
            RECOVERY['BASE']['support']((case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16'))
        else:
            assert result['status'] == 'TimeOut' and raw['strength'][2][37:44] == [None] * 7
            if label == 'PointedBaseline':
                workbook = case / 'Route.xlsm'
                if workbook.exists():
                    title, points = GUIDE['BAND']['EVENT']['CHART'](workbook)
                    assert title == 'Нагружение'
                    curve = np.asarray(points)
                else:
                    curve = RECOVERY['STOCK']['chart'](case)
                assert max(curve[:, 1]) == expected['factor']
                np.testing.assert_allclose(curve[:, 1], previous_fields[:len(curve), 1], rtol=0., atol=1.e-10)
            else:
                fields, _ = GUIDE['CTRL']['verify_material'](case, reference, audit)
                assert max(fields[:, 1]) == expected['factor']
                np.testing.assert_array_equal(fields, previous_fields[:len(fields)])
        print(f'Остроконечное сечение N+Mx+T+Qx+Qy, {label}. {result["status"]}.', flush=True)


def main(source=None):
    """Проверяет хеши зафиксированных данных и независимо повторяет историю материалов."""
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        for archive in (PREVIOUS['ARCHIVE'], PHASE['ARCHIVE'], RECOVERY['ARCHIVE'], RECOVERY['STOCK']['SLIDING']):
            NATIVE['load_runs'](root, archive)
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root / PILOT
        verify_circle_turn(source, root, reference, audit, engine)
        verify_circle_control(source, root, reference, audit)
        PHASE['verify_hollow'](root, source, audit)
        verify_pointed(source, root, root / GUIDE['REF'], audit)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с результатами отдельных книг.')
    main(parser.parse_args().source)
