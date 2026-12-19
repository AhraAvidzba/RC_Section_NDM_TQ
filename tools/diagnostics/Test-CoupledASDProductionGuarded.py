"""ДЛЯ ТЕСТОВ. Сверяет штатную сборку ASD с двумя ранее независимо проверенными ветвями."""

from pathlib import Path
from runpy import run_path
import re
from tempfile import TemporaryDirectory

import numpy as np


TOOLS = Path(__file__).resolve().parent
STOCK = run_path(str(TOOLS / 'Test-CoupledASDStockSlidingContraction.py'))
NATIVE, GUIDE = STOCK['NATIVE'], STOCK['GUIDE']
DATA = Path('tests/fixtures/CoupledStandardProductionGuarded20261219.zip')
FULL = 'PointedGuardedStockB20261219'
SHARED = 'PointedGuardedStockDrop20261219'
NUMBER = r'([0-9]+(?:[.,][0-9]+)?)'


def output(root, relative):
    """Повторно читает исходник сборки, постановку, статус, шесть усилий и график книги."""
    case = root / relative
    rows = GUIDE['read'](case.parent / 'Latest.json')
    row, = [item for item in rows if item['folder'] == case.name]
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    values = GUIDE['read'](case / 'SavedValues.json')['values']
    assert values['Capacity.CoupledRelativeTolerancePercent'] == ['2', '%']
    curve = STOCK['chart'](case)
    maximum = float(max(curve[:, 1]))
    GUIDE['BAND']['verify_worksheet'](root, relative, dict(shape=row['geometry'], mask=row['mask'], mode=row['mode'],
        data=row, curve=curve.tolist(), source=raw['source'].lower(), efforts=row['efforts'], maximum=maximum))
    if row['status'] == 'OK':
        assert row['confirmed'] and 0. < row['seconds'] <= row['budget'] and abs(row['factor'] - maximum) < 1.e-10
    else:
        assert row['status'] == 'TimeOut' and not row['confirmed'] and row['factor'] is None
        assert all(value is None for value in row['efforts'])
        assert abs(float(values['Coupled.Capacity.LowerLambda'][1]) - maximum) < 1.e-10
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    return row, curve, report


def support(report):
    """Извлекает проверенную нижнюю опору и верхнюю оценку после пика."""
    match, = re.findall(rf'Уточнено правое плечо lambda {NUMBER} с погрешностью {NUMBER}\. '
                        rf'Нижняя опора (\d+) даёт границу {NUMBER}\.', report)
    factor, error, index, lower = (float(value.replace(',', '.')) for value in match)
    assert 0. < factor + error <= .95 * lower
    return factor, error, int(index), lower


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        for archive in (DATA, STOCK['SLIDING'], STOCK['DATA']):
            NATIVE['load_runs'](root, archive)
        full = root / 'PointedSlidingFull20261219/Cases/full-59-1'
        original, = GUIDE['read'](full.parent / 'Latest.json')
        states = GUIDE['SENS']['DATA']['ORDER']['fields'](full)
        adaptive = root / 'PointedSlidingAuto20261219'
        NATIVE['verify_result'](adaptive, root, engine, audit, reference, full, states, original, expected_support=None)
        witness = np.loadtxt(adaptive / 'Cases/peak-59-1/TestCondensedAutoDrop.tsv')

        row, curve, report = output(root, f'{FULL}/Cases/full-59-1')
        assert row['status'] == 'OK' and row['efforts'] == original['efforts'] and len(curve) == 71
        np.testing.assert_array_equal(curve, STOCK['chart'](full))
        assert 'Предел деформации бетона при сжатии'.lower() in report.lower()
        failed, reached, _ = output(root, f'{FULL}/Cases/peak-59-1')
        assert failed['status'] == 'TimeOut' and max(reached[:, 1]) == max(curve[:, 1])
        order, order_path, _ = output(root, 'PointedGuardedStockOrdered20261219/Cases/peak-59-1')
        assert order['status'] == 'TimeOut'
        np.testing.assert_array_equal(order_path, curve[:len(order_path)])
        final, final_curve, _ = output(root, f'{SHARED}/VerifiedFull/full-59-1')
        assert final['status'] == 'OK' and final['efforts'] == row['efforts']
        np.testing.assert_array_equal(final_curve, curve)
        for folder in ('Cases', 'RepeatPeak'):
            fast, path, details = output(root, f'{SHARED}/{folder}/peak-59-1')
            assert fast['status'] == 'OK' and fast['efforts'] == original['efforts']
            assert 'спадом lambda на 5%' in fast['reason']
            np.testing.assert_array_equal(path, curve[:len(path)])
            assert len(path) == int(witness[0])
            np.testing.assert_allclose(support(details), witness[1:5], rtol=0., atol=1.e-8)
            print('Быстрый предел', folder, fast['factor'], 'с', fast['seconds'])
        hollow = root / 'PointedStockSliding20261219/HollowFull18/full-18-1'
        STOCK['verify_hollow'](root / FULL / 'HollowFull18/full-18-1', hollow, root)


if __name__ == '__main__':
    main()
