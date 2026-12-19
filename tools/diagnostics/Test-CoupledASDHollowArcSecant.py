"""ДЛЯ ТЕСТОВ. Повторяет проверку полей ASD после отклонённой фазовой поправки."""

import csv
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


PROBE = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowWindow104Directions.py')))
WINDOW = PROBE['WINDOW']
P, BASE, PREPARE, NATIVE, GUIDE = (WINDOW[key] for key in ('P', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowArcSecant20261220.zip')
CONTROL = 'HollowCold48ArcBaselineTrace'
REPEATED_CONTROL = 'HollowCold48ArcControlAfterSecant'
SECANT = 'HollowCold48ArcSecantTrace'
RESERVE = 'HollowCold48ArcSecantWithReserve'
COLD = 'HollowColdArcSecantAutomatic20261220'
DIRECT = 'HollowColdArcSecantDirectFirst20261220'
RESUMED = 'HollowColdArcSecantFrom76'


def verify_warm(pilot, arc, state):
    """Сверяет исходную историю, старый отказ и два вновь найденных равновесия."""
    prefix = state[-2]
    for label, count, factor in ((CONTROL, 0, None), (REPEATED_CONTROL, 0, None),
                                 (SECANT, 1, 119.606432688555), (RESERVE, 1, 119.462870556607)):
        rows = PROBE['verify_probe'](pilot, label, prefix, arc, state, count, (0,))
        case = pilot / label / 'Cases/full-34-1'
        run = GUIDE['read'](case / 'NativeRun.json')
        assert run['TraceArcCorrections'] and run['RecomputeArcBasis']
        assert run.get('ArcSecantRepair', False) == bool(count)
        assert run['SlabProjectionReserve'] == (label == RESERVE)
        trials = np.loadtxt(case / 'TestArcTrials.csv', delimiter=',', ndmin=2)
        ordinary = trials[:, 1] > 0
        if not count:
            final = trials[trials[:, 0] == 1.]
            assert ordinary.all() and len(final) == 89
            assert np.count_nonzero(final[:, 7] >= final[:, 4]) == 61
            assert np.count_nonzero(final[:, 7] < 0.) == 7
        else:
            assert np.any(~ordinary & (trials[:, 7] >= 0.) & (trials[:, 7] < trials[:, 4]))
            np.testing.assert_allclose(rows[0, 6], factor, rtol=0., atol=1.e-10)
            assert rows[0, 6] > prefix[-1, 1]
            print(f'{label}. Подтверждено равновесие λ = {rows[0, 6]:.9f}.')


def verify_new_linear_failure(root, pilot):
    """Воспроизводит новый линейный отказ на тех же входах и проверяет найденный минимум."""
    reader = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowArcBasis.py')))
    path = pilot / SECANT / 'Cases/full-34-1/TestFailedArcLinearizations.bin'
    (problem,) = reader['read_problems'](path.read_bytes())
    stage, *data = problem
    expected = reader['solve_problem'](*data)
    for name in ('Current', 'Harris', 'Rebuild', 'RebuildStrict'):
        log = root / 'LinearReplay' / f'Results-SecantFailure{name}.csv'
        with log.open(encoding='utf-8-sig', newline='') as stream:
            row, = [line for line in csv.reader(stream) if line]
        assert stage == float(row[1]) == 1.
        assert (row[2].strip() == 'True') == (name == 'RebuildStrict')
        if name == 'RebuildStrict':
            np.testing.assert_allclose(float(row[3]), expected, atol=1.e-8, rtol=0.)


def verify_continuation(arc, initial, ref, pilot):
    """Повторяет холодную ветвь и сверяет поля каждого дополнительного прогона."""
    fields, rows, status = WINDOW['verify_vba_case'](
        arc, arc['original_history'](initial, ref, 48), pilot, COLD, 48, 240, cold=True)
    assert status == 'TimeOut' and len(rows) == 28
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 6]], [137.318332921856, .474188808385485],
                               atol=1.e-10, rtol=0.)
    direct, steps, status = WINDOW['verify_vba_case'](
        arc, arc['original_history'](initial, ref, 48), pilot, DIRECT, 48, 240, cold=True)
    assert status == 'TimeOut' and len(steps) == 45
    np.testing.assert_allclose([max(direct[:, 1]), steps[-1, 6]], [134.906549595773, .764529371241881],
                               atol=1.e-10, rtol=0.)
    stages = np.loadtxt(pilot / DIRECT / 'Cases/full-34-1/TestDefectStages.csv', delimiter=',', ndmin=2)
    attempts = stages[stages[:, 0] == 0.]
    assert len(attempts) == 45 and np.count_nonzero(attempts[:, 7]) == 32
    resumed, material, status = WINDOW['verify_vba_case'](
        arc, arc['original_history'](initial, ref, 48), pilot, RESUMED, len(fields), 240,
        ending_material=('растяжения хомута', 'hoop'))
    np.testing.assert_array_equal(resumed[:len(fields)], fields)
    assert status == 'OK' and len(material) == 35
    np.testing.assert_allclose([max(resumed[:, 1]), material[-1, 5], material[-1, 6]],
                               [137.318332921856, 129.558415679728, .996041674291674], atol=1.e-10, rtol=0.)


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], P['ARCHIVE'], ARCHIVE):
            NATIVE['load_runs'](root, archive)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        arc = PREPARE['load_group_code'](root / 'Checks')['ARC']
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        state = arc['original_history'](initial, ref, 48)
        verify_warm(pilot, arc, state)
        verify_new_linear_failure(root, pilot)
        verify_continuation(arc, initial, ref, pilot)


if __name__ == '__main__':
    main()
