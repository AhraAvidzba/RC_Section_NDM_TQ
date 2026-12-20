"""ДЛЯ ТЕСТОВ. Сравнивает порядок фазовых проб после скачка исходной невязки."""

from pathlib import Path
from runpy import run_path
from struct import unpack
from tempfile import TemporaryDirectory

import numpy as np


ROOT = Path(__file__).parent
ADMISSION = run_path(str(ROOT / 'Test-CoupledASDHollowWindowAdmission.py'))
CHECKPOINT = run_path(str(ROOT / 'ASDNativeEnd/Prepare-WindowCheckpoint.py'))
STUDY, WINDOW = ADMISSION['STUDY'], ADMISSION['WINDOW']
STOCK = 'HollowWindowContraction57StockReplay20261220'
CONTRACTION = 'HollowWindowContraction57ResidualSpike20261220'
PREFIX = 57


def verify_run(pilot, label, reference, packet, group, state):
    """Повторно принимает историю и измеряет переход от того же сохранённого поля."""
    area = pilot / label
    case = area / 'Cases/full-34-1'
    passport = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['ResumeAcceptedWindow']
    assert passport['SearchSeconds'] == 80
    assert passport.get('DeferWideWindowOnSpike', False) == (label == CONTRACTION)
    original, control = packet
    assert (area / 'docs/regression/CondensedPrefix.bin').read_bytes() == original
    assert (area / 'docs/regression/WindowCheckpoint.bin').read_bytes() == control
    states = WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin')
    np.testing.assert_array_equal(states[:PREFIX], reference[:PREFIX])
    WINDOW['take_fields'](group['ARC'], state, states)
    trials = np.loadtxt(case / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    transition = trials[trials[:, 0] == PREFIX]
    np.testing.assert_allclose(transition[-1, 9], states[PREFIX, 1], atol=1.e-10, rtol=0.)
    assert transition[-1, 8] == 1.
    elapsed = transition[-1, 11] - transition[0, 10]
    print(f'{label}. Переход {PREFIX}→{PREFIX+1} {elapsed:.3f} с, '
          f'новых равновесий {len(states) - PREFIX}, максимум λ = {max(states[:, 1]):.9f}.')
    return states, transition, elapsed


def main():
    """Сверяет два прогона Excel с одной историей и исходными проверками равновесия."""
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    source = ADMISSION['FIXED']
    packet = CHECKPOINT['prepare_checkpoint'](CHECKPOINT['ARCHIVE'], source, PREFIX)
    _, _, initial_width, _, _, _, last_norm, _ = unpack('<2id3idi', packet[1])
    with TemporaryDirectory() as working:
        root = Path(working)
        group, initial, ref = STUDY['load_study'](root)
        pilot = root / STUDY['HOLLOW']['BASE']['PILOT']
        reference = WINDOW['read_field_trace'](pilot / source / 'Cases/full-34-1/TestAcceptedBranch.bin')
        checked = []
        for label in (STOCK, CONTRACTION):
            state = group['ARC']['original_history'](initial, ref, 48)
            checked.append(verify_run(pilot, label, reference, packet, group, state))

    baseline, shortened = checked
    slow, fast = baseline[1], shortened[1]
    np.testing.assert_array_equal(slow[:, [1, 3, 8]], [
        [0., 2., 0.], [0., 1., 0.], [1., 2., 0.], [1., 1., 0.], [2., 2., 1.]])
    np.testing.assert_array_equal(fast[:, [1, 3, 8]], [[-3., 3., 0.], [-2., 2., 1.]])
    np.testing.assert_allclose(fast[:, 4], initial_width * np.array([1., .25]), rtol=1.e-13)
    assert fast[0, 7] > 4. * last_norm and fast[0, 6] <= 13.
    np.testing.assert_allclose(fast[0, 7], slow[0, 7], atol=1.e-8, rtol=0.)
    np.testing.assert_allclose(shortened[0][PREFIX], baseline[0][PREFIX], atol=1.e-9, rtol=0.)
    print('Нормы невязок. Предыдущее окно', last_norm, 'новый прогноз', fast[0, 7])
    print(f'Ускорение локального перехода {baseline[2] / shortened[2]:.2f} раза.')


if __name__ == '__main__':
    main()
