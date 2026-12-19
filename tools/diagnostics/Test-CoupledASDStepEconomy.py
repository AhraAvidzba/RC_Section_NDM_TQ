"""ДЛЯ ТЕСТОВ. Сверяет холодный поиск после изменения порядка проб ASD."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


BALANCED = run_path(str(Path(__file__).with_name('Test-CoupledASDBalancedPhase.py')))
FULL = run_path(str(Path(__file__).with_name('Test-CoupledASDPointedFullGuided.py')))
GUIDE, NATIVE, PHASE, RECOVERY = (BALANCED[key] for key in ('GUIDE', 'NATIVE', 'PHASE', 'RECOVERY'))
ARCHIVE = Path('tests/fixtures/CoupledStandardStepEconomy20261219.zip')
PILOT = 'PointedStepEconomy20261219'


def verify_pointed(group, build_path, reference, audit, expected_fields, mode):
    """Воспроизводит отклик материалов и проверяет усилия на сохранённой траектории."""
    row, = GUIDE['read'](group / 'Latest.json')
    case = group / row['folder']
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](build_path)
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert row['mode'] == mode and row['mask'] == raw['mask'] == 59 and row['direct_status'] == 'OK'
    assert raw['geometryFixture'] == 'PointedSection' and raw['actualForcePointCount'] == 100
    assert raw['compressionLimit'] == .0035 and raw['steelLimits'] == [.025] * 4
    assert row['budget'] == raw['searchSeconds'] == (240 if mode == 'full' else 120)
    fields, indicators = GUIDE['CTRL']['verify_material'](case, reference, audit)
    common = next((index for index, (observed, expected) in enumerate(zip(fields, expected_fields))
                   if not np.array_equal(observed, expected)), len(fields))
    if row['confirmed']:
        factor = row['factor']
        assert row['status'] == 'OK' and factor == max(fields[:, 1]) == raw['strength'][2][37]
        assert 0. < row['seconds'] <= row['budget']
        target = np.asarray(raw['loadsAtPoint']) * [factor, factor, 1., factor, factor, factor]
        np.testing.assert_allclose(row['efforts'], target, rtol=0., atol=1.e-9)
        np.testing.assert_allclose(raw['strength'][2][38:44], target, rtol=0., atol=1.e-9)
    else:
        assert row['status'] == 'TimeOut' and raw['strength'][2][37:44] == [None] * 7
    weak = max(item[2]['weak'] for item in indicators)
    force = max(item[2]['force'] for item in indicators)
    elapsed = f'{row["seconds"]:.3f} с' if row['confirmed'] else f'лимит {row["budget"]} с'
    print(f'{group.parent.name}/{group.name}. {row["status"]}, {len(fields)} полей, '
          f'{common} совпадений от начала, λmax = {max(fields[:, 1]):.9f}, невязки {weak:.6f}/{force:.6f}, {elapsed}.')
    return row, case, fields, indicators


def verify_trial_order(previous, current):
    """Выделяет две пропущенные пробы с тем же результатом шага."""
    original = np.loadtxt(previous / 'TestCompressionCosts.csv', delimiter=',', ndmin=2)
    reordered = np.loadtxt(current / 'TestCompressionCosts.csv', delimiter=',', ndmin=2)
    original = original[original[:, 0] == 69.]
    reordered = reordered[reordered[:, 0] == 69.]
    np.testing.assert_array_equal(original[:, :3], [[69, 1, 0], [69, .5, 0], [69, 2, 0], [69, 1, 1]])
    np.testing.assert_array_equal(original[[0, -1], :6], reordered[:, :6])
    assert np.count_nonzero(original[:, 5]) == 1 and original[-1, 5] != 0.
    skipped = original[1:3]
    print(f'Пропущенные пробы. {sum(skipped[:, 7] - skipped[:, 6]):.3f} с, '
          f'{int(sum(skipped[:, 12]))} касательных, {int(sum(skipped[:, 16]))} симплекс-поворотов.')


def verify_turn(case, fields, indicators, accepted):
    """Сверяет шаги по нагрузке и приближение к предельной деформации."""
    events = np.loadtxt(case / 'TestTurnWitness.csv', delimiter=',', ndmin=2)
    assert len(events) > 0
    for index, prior, factor, trial, _, _, kept, _ in events:
        index = int(index)
        np.testing.assert_allclose(fields[index-2:index, 1], [prior, factor], rtol=2.e-14)
        assert bool(kept) == accepted
        if accepted:
            np.testing.assert_allclose(fields[index, 1], trial, rtol=2.e-14)
            before, after = (max(record[0], *record[1].values()) for record in indicators[index-1:index+1])
            assert factor - trial > .02 * factor or (trial < factor and .95 <= before < after)
        else:
            assert factor - trial <= .02 * factor
        print(f'Проверка смены фазы после поля {index}. Снижение {factor-trial:.6f}, порог {.02*factor:.6f}.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        for archive in (BALANCED['PREVIOUS']['ARCHIVE'], BALANCED['ARCHIVE'], RECOVERY['STOCK']['SLIDING'], ARCHIVE):
            NATIVE['load_runs'](root, archive)
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        old = root / 'PointedSlidingFull20261219/Cases/full-59-1'
        expected = GUIDE['SENS']['DATA']['ORDER']['fields'](old)
        pilot = root / PILOT
        witness = pilot / 'TurnWitness'
        build = Path('docs/regression/CodeUpdate.json')
        baseline = verify_pointed(pilot / 'Baseline', pilot / build, reference, audit, expected, 'peak')
        verify_pointed(pilot / 'LocalPhase/Cases', pilot / 'LocalPhase' / build, reference, audit, expected, 'peak')
        guarded = verify_pointed(pilot / 'GuardedDecline/Cases', pilot / 'GuardedDecline' / build,
                                 reference, audit, expected, 'peak')
        verify_pointed(witness / 'Cases', witness / 'SlopeEvidence/CodeUpdate.json', reference, audit, expected, 'peak')
        verify_trial_order(baseline[1], guarded[1])
        initial_build = witness / 'LoadEvidence/CodeUpdate.json'
        fast, case, fields, indicators = verify_pointed(witness / 'LoadWitness', initial_build,
                                                       reference, audit, expected, 'peak')
        assert len(fields) == 52 and fast['confirmed']
        np.testing.assert_array_equal(fields, expected[:len(fields)])
        verify_turn(case, fields, indicators, True)
        support = RECOVERY['BASE']['support']((case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16'))
        prior = root / 'PointedSlidingAuto20261219/Cases/peak-59-1/RC_Section_NDM_execution_report.txt'
        np.testing.assert_allclose(support, RECOVERY['BASE']['support'](prior.read_text(encoding='utf-16')), rtol=2.e-12)
        failed, _, alternate, _ = verify_pointed(witness / 'PointedFull', initial_build,
                                                 reference, audit, expected, 'full')
        assert failed['status'] == 'TimeOut'
        np.testing.assert_array_equal(alternate[:67], expected[:67])
        assert not np.array_equal(alternate[67], expected[67])
        full, case, full_fields, indicators = verify_pointed(witness / 'MaterialFull', witness / build,
                                                            reference, audit, expected, 'full')
        assert len(full_fields) == 71 and full['confirmed'] and full['efforts'] == fast['efforts']
        np.testing.assert_array_equal(full_fields[:-1], expected[:-1])
        assert abs(full_fields[-1, 1] / expected[-1, 1] - 1.) < .002
        assert abs(indicators[-1][0] - .996552) < 1.e-6
        verify_turn(case, full_fields, indicators, True)
        FULL['verify_end_material'](case, reference, engine, full_fields)

        circle = witness / 'CircleControl/peak-49-1'
        circle_reference = root / 'Singles/Circle/full/Tplus'
        row, = GUIDE['read'](circle.parent / 'Latest.json')
        raw = GUIDE['read'](circle / 'InputToResults.json')
        assert raw['source'].lower() == GUIDE['read'](initial_build)['WorkbookSHA256'].lower()
        assert row['confirmed'] and raw['mask'] == 49 and raw['actualForcePointCount'] == 100
        assert 0. < row['seconds'] <= row['budget'] == 120
        circle_fields, indicators = GUIDE['CTRL']['verify_material'](circle, circle_reference, audit)
        circle_previous = root / BALANCED['PILOT'] / 'Cases/peak-49-1'
        np.testing.assert_array_equal(circle_fields, GUIDE['SENS']['DATA']['ORDER']['fields'](circle_previous))
        assert indicators[50][0] < .95
        verify_turn(circle, circle_fields, indicators, False)
        PHASE['terminal'](circle, circle_reference, engine, row, circle_fields, indicators)


if __name__ == '__main__':
    main()
