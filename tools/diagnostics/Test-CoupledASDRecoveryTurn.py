"""ДЛЯ ТЕСТОВ. Сверяет первую вершину круга и продолжение после восстановления нагрузки ASD."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


BASE = run_path(str(Path(__file__).with_name('Test-CoupledASDProductionGuarded.py')))
STOCK, NATIVE, GUIDE = (BASE[key] for key in ('STOCK', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardProductionCircle20261219.zip')
CIRCLE = 'PointedGuardedStockDrop20261219'
CHECKED = 'ProductionRecoveryTurn20261219'


def verify_circle(root):
    """Проверяет оба режима прежнего материального предела и восстановленный критерий спада."""
    incoming = root / 'historical/Circle59IncomingLimit20261218'
    previous = GUIDE['read'](incoming / 'Latest.json')
    pair = []
    for mode in ('full', 'peak'):
        row, curve, details = BASE['output'](root, f'{CIRCLE}/Circle59/{mode}-59-1')
        reference, = [item for item in previous if item['mode'] == mode]
        assert row['status'] == 'OK' and row['confirmed'] and row['efforts'] == reference['efforts']
        assert len(curve) == 44 and 'Предел деформации бетона при сжатии'.lower() in details.lower()
        historic = STOCK['chart'](incoming / f'{mode}-59-1')
        assert len(historic) == 43
        np.testing.assert_array_equal(curve[:42], historic[:42])
        pair.append(curve)
    np.testing.assert_array_equal(*pair)

    baseline, old_curve, _ = BASE['output'](root, 'Circle49BeforeGuard20261219/Cases/peak-49-1')
    failed, alternate, failed_details = BASE['output'](root, f'{CIRCLE}/CirclePeak49/peak-49-1')
    corrected, curve, details = BASE['output'](root, f'{CHECKED}/Cases/peak-49-1')
    assert baseline['status'] == corrected['status'] == 'OK' and failed['status'] == 'TimeOut'
    assert baseline['factor'] == corrected['factor'] and baseline['efforts'] == corrected['efforts']
    assert 'спадом lambda на 5%' in corrected['reason']
    np.testing.assert_array_equal(old_curve, curve)
    np.testing.assert_array_equal(old_curve[:42], alternate[:42])
    assert old_curve[42, 1] < old_curve[41, 1] < alternate[42, 1]
    assert 'Шагов с контролем роста сжатия' in failed_details and 'Шагов с контролем роста сжатия' not in details
    print('Круг, первая вершина λ =', corrected['factor'], 'предел за', corrected['seconds'], 'с')

    full = root / CHECKED / 'CircleFull49/full-49-1'
    result, = GUIDE['read'](full.parent / 'Latest.json')
    raw = GUIDE['read'](full / 'InputToResults.json')
    saved = GUIDE['read'](full / 'SavedValues.json')['values']
    full_curve = STOCK['chart'](full)
    row = raw['strength'][2]
    assert result['status'] == row[51] == 'NumFail' and not result['confirmed'] and result['factor'] is None
    assert raw['full'] and raw['mask'] == 49 and raw['geometryFixture'] == 'Circle'
    assert row[29] == 'OK' and row[34] == result['reason'] and 'Достигнуто λ = 0' in row[34]
    assert all(value is None for value in [*result['efforts'], *row[37:44], row[50]])
    assert float(saved['Coupled.Capacity.LowerLambda'][1]) == corrected['factor']
    assert len(full_curve) == 65 and full_curve[-1, 1] == 0.
    np.testing.assert_array_equal(full_curve[:len(curve)], curve)
    print('Круг, полный поиск дошёл до λ = 0 без предположения о предельных деформациях')


def verify_pointed(root, audit, reference):
    """Сверяет опыт раннего поворота и рабочую поправку на фактической ветви восстановления."""
    previous = root / 'PointedSlidingFull20261219/Cases/full-59-1'
    known, = GUIDE['read'](previous.parent / 'Latest.json')
    states = GUIDE['SENS']['DATA']['ORDER']['fields'](previous)
    early = root / 'PointedLeadCompressionTurn20261219/Cases/peak-59-1'
    result, trial, _ = GUIDE['verify'](early, root, audit, reference, 'PointedSection', 59, 'peak')
    assert result['status'] == 'TimeOut' and len(trial) >= 42
    np.testing.assert_array_equal(trial[:41], states[:41])
    outcome = np.loadtxt(early / 'TestLeadingCompressionTurn.tsv', ndmin=2)
    assert outcome.shape == (1, 6) and outcome[0, 0] == 41 and outcome[0, 3] == -1
    np.testing.assert_allclose(outcome[0, 1:3], trial[40:42, 1], atol=1.e-10, rtol=0.)
    assert abs(trial[41, 1] - states[41, 1]) > .01
    assert max(trial[:, 1]) < known['factor']

    assert states[40, 1] < states[41, 1] < max(states[:42, 1])
    for mode in ('full', 'peak'):
        row, curve, details = BASE['output'](root, f'{CHECKED}/Pointed59/{mode}-59-1')
        assert row['status'] == 'OK' and row['efforts'] == known['efforts']
        assert 'Шагов с контролем роста сжатия' in details
        np.testing.assert_array_equal(curve, STOCK['chart'](previous)[:len(curve)])
        if mode == 'peak':
            assert 'спадом lambda на 5%' in row['reason']
            BASE['support'](details)
        else:
            assert len(curve) == len(states)


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        for archive in (ARCHIVE, STOCK['SLIDING']):
            NATIVE['load_runs'](root, archive)
        GUIDE['BAND']['EVENT']['load_evidence'](root / 'historical', 'CoupledStandardIncomingLimit20261218.zip')
        verify_circle(root)
        verify_pointed(root, audit, reference)


if __name__ == '__main__':
    main()
