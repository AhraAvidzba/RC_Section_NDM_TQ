"""ДЛЯ ТЕСТОВ. Сравнивает порядок фазовых проб после скачка исходной невязки."""

import argparse
from pathlib import Path
from runpy import run_path
from struct import unpack
from tempfile import TemporaryDirectory

import numpy as np
from scipy.optimize import least_squares


ROOT = Path(__file__).parent
ADMISSION = run_path(str(ROOT / 'Test-CoupledASDHollowWindowAdmission.py'))
CHECKPOINT = run_path(str(ROOT / 'ASDNativeEnd/Prepare-WindowCheckpoint.py'))
STUDY, WINDOW = ADMISSION['STUDY'], ADMISSION['WINDOW']
STOCK = 'HollowWindowContraction57StockReplay20261220'
CONTRACTION = 'HollowWindowContraction57ResidualSpike20261220'
COLD_INITIAL = 'HollowColdInitialResidualContraction20261220'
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


def verify_cold_contraction(pilot, reference, group, state, initial_width, last_norm):
    """Проверяет холодный проход с отложенной поправкой на исходной ширине."""
    area = pilot / COLD_INITIAL
    case = area / 'Cases/full-34-1'
    passport = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['ContractOnInitialResidual']
    assert passport['ColdYieldEntrance'] and passport['SearchSeconds'] == 240
    assert not passport['ResumeAcceptedWindow'] and not list((area / 'docs/regression').glob('*.bin'))
    strength = passport['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut'
    assert all(value is None for value in [*strength[37:44], strength[50]])
    states = WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin')
    np.testing.assert_array_equal(states[:PREFIX], reference[:PREFIX])
    np.testing.assert_allclose(states[PREFIX], reference[PREFIX], atol=1.e-9, rtol=0.)
    arc = group['ARC']
    WINDOW['take_fields'](arc, state, states[:-1])
    section, law, dense, offset, direction, _, _ = state
    final = arc['CHECK']['verify_trial'](section, law, dense, states[-1, 2:], offset + states[-1, 1] * direction)
    assert final['accepted'] and max(final['equilibrium'].values()) <= 1.
    trials = np.loadtxt(case / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    transition = trials[trials[:, 0] == PREFIX]
    np.testing.assert_array_equal(transition[:, [1, 3, 8]], [[-2., 2., 0.], [-1., 2., 1.]])
    assert transition[0, 6] == 1. and transition[0, 7] > 4. * last_norm
    np.testing.assert_allclose(transition[:, 4], initial_width * np.array([1., .25]), rtol=1.e-13)
    np.testing.assert_allclose(transition[-1, 9], states[PREFIX, 1], atol=1.e-10, rtol=0.)
    following, = trials[trials[:, 0] == PREFIX + 1]
    np.testing.assert_array_equal(following[[1, 3, 8]], [-2., 2., 1.])
    assert following[7] <= 4. * transition[-1, 7]
    elapsed = transition[-1, 11] - transition[0, 10]
    phase = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    traveled = 1000. * sum(phase[phase[:, 0] >= PREFIX, 8])
    print(f'{COLD_INITIAL}. Переход {PREFIX}→{PREFIX+1} {elapsed:.3f} с, '
          f'равновесий {len(states)}, максимум λ = {max(states[:, 1]):.9f}, '
          f'статус {strength[51]}.')
    print(f'Накопленное изменение поля после опоры {traveled:.6f} ‰.')
    print('Последнее использование бетона, хомутов и продольной арматуры',
          *(final[key] for key in ('concrete', 'hoop', 'longitudinal')))


def compare_exact_phases(group, state, reference, initial_width):
    """Ищет равновесие на нижних границах двух более широких окон в независимой модели."""
    history = reference[:PREFIX]
    WINDOW['take_fields'](group['ARC'], state, history)
    model, scale = STUDY['PROGRESS']['compression_model'](group, *state[:5], history)
    law = state[1]
    motion = law.coordinates(history[-1, 2:]) - law.coordinates(history[-2, 2:])
    incoming = np.linalg.solve(model.b.transform, motion)
    length = np.linalg.norm(incoming)
    normal = incoming / length
    rate = (history[-1, 1] - history[-2, 1]) / length
    norms = np.linalg.norm(model.mechanical_jacobian(np.zeros(model.size)), axis=0)
    load_scale = np.median(norms[:-1]) / norms[-1]
    plane = STUDY['plane_basis'](normal, load_scale)
    model.b.axis = normal
    model.phase_value = lambda x, _: float(normal @ x[:-1])
    for fraction in (.5, 1.):
        width = 1000. * initial_width * fraction / scale
        origin = np.r_[normal * width, 0.]
        guess = np.zeros(plane.shape[1])
        guess[-1] = rate * width / load_scale
        for weight in (8., 24., 72.):
            def residual(coordinates):
                actual = model.evaluate(origin + plane @ coordinates)[4]
                excess = np.sign(actual) * np.maximum(abs(actual) - .8, 0.)
                return np.r_[actual, weight * excess]

            def jacobian(coordinates):
                field = origin + plane @ coordinates
                active = abs(model.evaluate(field)[4]) > .8
                tangent = model.mechanical_jacobian(field) @ plane
                return np.vstack((tangent, (weight * active)[:, None] * tangent))

            solved = least_squares(residual, guess, jac=jacobian, x_scale='jac', max_nfev=100,
                                   xtol=1.e-10, gtol=1.e-9, ftol=1.e-10)
            guess = solved.x
            result = model.check(origin + plane @ guess, width, width, 0)
            print(f'Точная фаза {1000. * initial_width * fraction:.9f} ‰, '
                  f'вес {weight:g}, остаток {max(result["equilibrium"].values()):.9f} допуска, '
                  f'λ = {result["factor"]:.9f}, принято {result["accepted"]}.')


def main():
    """Сверяет локальные и холодный прогоны Excel с исходными проверками равновесия."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--exact-phases', action='store_true', help='Повторить поиск на двух точных фазах.')
    args = parser.parse_args()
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
        if args.exact_phases:
            exact_state = group['ARC']['original_history'](initial, ref, 48)
            compare_exact_phases(group, exact_state, reference, initial_width)
            return
        checked = []
        for label in (STOCK, CONTRACTION):
            state = group['ARC']['original_history'](initial, ref, 48)
            checked.append(verify_run(pilot, label, reference, packet, group, state))
        cold_state = group['ARC']['original_history'](initial, ref, 48)
        verify_cold_contraction(pilot, reference, group, cold_state, initial_width, last_norm)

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
