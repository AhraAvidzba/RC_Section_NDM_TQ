"""ДЛЯ ТЕСТОВ. Сверяет быстрый отсев знаковых переходов и результат поиска ASD."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TOOLS = Path(__file__).resolve().parent
PROBES = run_path(str(TOOLS / 'Test-CoupledASDMaterialEndProbes.py'))
NATIVE, GUIDE, FULL = (PROBES[k] for k in ('NATIVE', 'GUIDE', 'FULL'))
ARCHIVE = Path('tests/fixtures/CoupledStandardPrincipalConeScreen20261219.zip')
CASE = 'Cases/full-59-1'


def screen_counts(case, audit, station_points):
    """Проверяет число спектров, повторных чтений и плоскостей по всем трём станциям."""
    log = np.loadtxt(case / 'TestConeScreen.tsv', ndmin=2)
    assert log.shape[1] == 7 and len(log) > 0
    fresh, cached, skipped, evaluated, planes, mode, elapsed = log.T
    assert np.all(mode == (-1. if audit else 0.)) and np.all(log[:, :5] >= 0.)
    assert np.all(fresh + cached == station_points) and np.all(elapsed >= 0.)
    assert np.all(evaluated + (0. if audit else skipped) == station_points)
    assert skipped.sum() > 0. and cached.sum() > 0.
    cost = np.loadtxt(case / 'TestNativeConeCost.tsv', delimiter='\t', ndmin=2)
    assert planes.sum() == np.maximum(cost[:, 15] - 4., 0.).sum()
    print(case.parents[1].name, 'обходов', len(log), 'правых спектров отсечено', int(skipped.sum()),
          'левых спектров взято из кэша', int(cached.sum()), 'плоскостей', int(planes.sum()))
    return log


def verify_core(root, audit, reference, expected):
    """Проверяет прерванную ветвь из сборки без продолжения линейного базиса."""
    case = root / 'PointedGuardedColdCore20261219' / CASE
    row, states, material = GUIDE['verify'](case, root, audit, reference, 'PointedSection', 59, 'full')
    assert row['status'] == 'TimeOut' and not row['confirmed'] and row['budget'] == 240
    assert row['factor'] is None and all(value is None for value in row['efforts'])
    assert len(states) == 116 and .98 < max(values[0] for values in material) < .99
    np.testing.assert_array_equal(states[:46], expected[:46])
    assert not np.array_equal(states[46], expected[46])
    assert abs(max(states[:, 1]) - max(expected[:, 1])) < 1.e-10
    print('Сокращённая сборка', len(states), 'равновесий, сжатие до', max(values[0] for values in material))


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        for archive in (ARCHIVE, PROBES['ARCHIVE'], PROBES['BASELINE']):
            NATIVE['load_runs'](root, archive)
        baseline = root / 'PointedSlidingFull20261219' / CASE
        expected = GUIDE['SENS']['DATA']['ORDER']['fields'](baseline)
        original, = GUIDE['read'](baseline.parent / 'Latest.json')
        verify_core(root, audit, reference, expected)
        for name, check in (('PointedGuardedColdScreenAuditB20261219', True), ('PointedMaterialEndScreen20261219', False)):
            case = root / name / CASE
            row, states, _ = GUIDE['verify'](case, root, audit, reference, 'PointedSection', 59, 'full')
            assert row['status'] == 'OK' and row['confirmed'] and row['efforts'] == original['efforts']
            assert (case / 'TestAcceptedBranch.bin').read_bytes() == (baseline / 'TestAcceptedBranch.bin').read_bytes()
            FULL['verify_end_material'](case, reference, engine, states)
            section = engine['A']['make'](case, reference, len(states) - 1)[0]
            screen_counts(case, check, 3 * section.nc)
            if not check:
                previous = root / 'PointedStandardMaterialEndGuard20261219' / CASE
                assert (case / 'TestConeRaw.bin').read_bytes() == (previous / 'TestConeRaw.bin').read_bytes()
                assert (case / 'TestDual.bin').read_bytes() == (previous / 'TestDual.bin').read_bytes()
                np.testing.assert_array_equal(np.loadtxt(case / 'TestDual.tsv')[:, :10], np.loadtxt(previous / 'TestDual.tsv')[:, :10])
                PROBES['LINEAR']['verify'](case)


if __name__ == '__main__':
    main()
