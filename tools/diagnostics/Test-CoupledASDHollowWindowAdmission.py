"""ДЛЯ ТЕСТОВ. Сверяет запуск корректора из непрерывной и восстановленной истории."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


ROOT = Path(__file__).parent
NATIVE = run_path(str(ROOT / 'Test-CoupledASDHollowYieldTurnNative.py'))
STUDY = NATIVE['STUDY']
WINDOW = STUDY['HOLLOW']['WINDOW']
WARM = 'HollowReplayPhaseAdmission70CurrentCore20261220'
COLD = 'HollowColdYieldRefreshAdmissionTrace20261220'
FIXED = 'HollowColdYieldRefreshRestoredScales20261220'


def verify_case(pilot, label, reference, group, state):
    """Проверяет префикс, повторно принимает состояния и читает журнал проб поля 70."""
    area = pilot / label
    case = area / 'Cases/full-34-1'
    passport = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['TraceWindowAdmission']
    states = WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin')
    common = 49 if label == FIXED else 70
    np.testing.assert_array_equal(states[:common], reference[:common])
    WINDOW['take_fields'](group['ARC'], state, states)
    if passport['ResumeAcceptedWindow']:
        packet = WINDOW['read_field_trace'](area / 'docs/regression/CondensedPrefix.bin')
        np.testing.assert_array_equal(packet, reference[:70])
    assert passport['Strength'][51] == 'TimeOut'
    assert all(value is None for value in [*passport['Strength'][37:44], passport['Strength'][50]])

    trials = np.loadtxt(case / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    if label == FIXED:
        verify_restored_scales(case, reference, trials, states)
        return
    combined = trials[(trials[:, 0] == 70.) & (trials[:, 3] == 2.)]
    np.testing.assert_array_equal(combined[:, 1], np.arange(4))
    np.testing.assert_allclose(combined[:, 4], 1.49879209682556e-5 * .5**np.arange(4),
                               rtol=1.e-13, atol=0.)
    preparation = [row.split('\t') for row in (case / 'TestWindowPreparation.tsv')
                   .read_text(encoding='cp1251').splitlines() if row.startswith('70\t2\t')]
    np.testing.assert_array_equal([float(row[3]) for row in preparation], combined[:, 6])
    seeds = np.loadtxt(case / 'TestWindowSeedAdmission.csv', delimiter=',', ndmin=2)
    seeds = seeds[np.isclose(seeds[:, 1], reference[69, 1], atol=1.e-10, rtol=0.)]
    if label == WARM:
        assert len(states) == 73 and len(seeds) == 4
        assert np.all(seeds[:, -1] == 1) and np.all(combined[:, 6] > 0)
        assert combined[-1, 8] == 1
    elif label == COLD:
        np.testing.assert_array_equal(states, reference)
        assert len(seeds) == 4 and np.all(seeds[:, -1] == 0) and np.all(combined[:, 6] == 0)
        assert np.all(seeds[:, 7] / seeds[:, 3] > 1.e9)
        assert np.all(seeds[:, 10] > 2. * seeds[:, 9])
        assert all(int(row[4]) == 0 for row in preparation)
    print(f'{label}. Полей {len(states)}, максимум λ = {max(states[:, 1]):.9f}.')
    print('Сборок корректора на четырёх ширинах поля 70', *combined[:, 6].astype(int))
    for row in preparation:
        print(' | '.join(row[2:]))


def verify_restored_scales(case, reference, trials, states):
    """Проверяет первый прогноз после направленной пробы в исправленной холодной сборке."""
    seeds = np.loadtxt(case / 'TestWindowSeedAdmission.csv', delimiter=',', ndmin=2)
    first, = seeds[np.isclose(seeds[:, 1], reference[48, 1], atol=1.e-10, rtol=0.)][:1]
    np.testing.assert_allclose(first[6:8], np.repeat(first[2], 2), rtol=1.e-7, atol=0.)
    assert first[-1] == 1
    assert np.any((trials[:, 0] == 49.) & (trials[:, 3] == 2.) & (trials[:, 6] > 0))
    print(f'{FIXED}. Полей {len(states)}, максимум λ = {max(states[:, 1]):.9f}.')
    print(f'Первый прогноз после поворота. Запрошено {first[2]:.9g}, получено {first[6]:.9g}.')


def main():
    """Загружает контрольную серию и проверяет каждый запрошенный запуск."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('runs', nargs='*', default=[WARM])
    args = parser.parse_args()
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        group, initial, ref = STUDY['load_study'](root)
        pilot = root / STUDY['HOLLOW']['BASE']['PILOT']
        reference = WINDOW['read_field_trace'](
            pilot / NATIVE['REFRESH'] / 'Cases/full-34-1/TestAcceptedBranch.bin')
        for label in args.runs:
            state = group['ARC']['original_history'](initial, ref, 48)
            verify_case(pilot, label, reference, group, state)


if __name__ == '__main__':
    main()
