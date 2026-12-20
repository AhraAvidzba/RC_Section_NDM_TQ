"""ДЛЯ ТЕСТОВ. Сверяет сравнение двух направлений VBA на одной материальной истории."""

from pathlib import Path
from runpy import run_path
from struct import iter_unpack, unpack_from
from tempfile import TemporaryDirectory

import numpy as np
from scipy.optimize import least_squares


ROOT = Path(__file__).parent
PLAN = run_path(str(ROOT / 'ASDNativeEnd/Prepare-HollowYieldTurn.py'))
STUDY = PLAN['STUDY']
WINDOW = run_path(str(ROOT / 'Test-CoupledASDHollowWindow104Directions.py'))
NATIVE = 'HollowYieldTurnCurrentCoreDirections20261220'
NATIVE_FIT = 'HollowYieldTurnNativeFitVerified20261220'
COLD = 'HollowColdYieldEntranceCurrentCore20261220'
REFRESH = 'HollowColdYieldRefreshAtGrowth20261220'


def verify_turn(pilot, group, state, label, expected):
    """Повторяет построение направления и пересчитывает принятые штатным VBA поля."""
    area = pilot / label
    packet = area / 'docs/regression'
    case = area / 'Cases/full-34-1'
    stored = (packet / 'YieldTurnDirection.bin').read_bytes()
    history, expected_vector = PLAN['build_packet'](group, state)
    assert history == (packet / 'CondensedPrefix.bin').read_bytes()
    size, anchor_factor, rate = unpack_from('<i2d', stored)
    assert size == state[-2].shape[1] - 2
    expected_size, expected_factor, expected_rate = unpack_from('<i2d', expected_vector)
    assert size == expected_size and anchor_factor == expected_factor
    np.testing.assert_allclose(rate, expected_rate, atol=1.e-6, rtol=0.)
    motion = np.frombuffer(stored[20:], '<f8')
    np.testing.assert_allclose(motion, np.frombuffer(expected_vector[20:], '<f8'), atol=1.e-4, rtol=1.e-6)

    meta = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert meta['ProbeYieldTurn'] and meta['CoreWindowCorrection'] and meta['CurrentSolverSources']
    fitted = label == NATIVE_FIT
    assert meta.get('FitYieldDirection', False) == fitted
    rows = WINDOW['verify_probe'](pilot, label, state[-2], group['ARC'], state, sum(expected), (0, 6, 7))
    modes = (0., 6., 7.) if fitted else (0., 6.)
    np.testing.assert_array_equal(rows[:, 1], np.repeat(modes, 3))
    np.testing.assert_array_equal(rows[:, 5], expected)
    for mode in modes[1:]:
        np.testing.assert_array_equal(rows[:3, 2], rows[rows[:, 1] == mode, 2])
    direct = np.loadtxt(case / 'TestYieldTurnForecast.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(rows[:, 0], direct[:, 0])
    np.testing.assert_array_equal(direct[:6, 1], [0., 0., 0., 1., 1., 0.])
    if fitted:
        np.testing.assert_array_equal(direct[6:, 1], [1., 1., 0.])
        np.testing.assert_allclose(rows[6:8, 6], rows[3:5, 6], atol=2.e-5, rtol=0.)
    assert sum(direct[:3, 4]) >= 100. and sum(direct[3:6, 4]) < 10.
    assert np.all(direct[:, 3] >= direct[:, 2])
    predictions = list(iter_unpack('<id' + 'd' * (2 * size), (case / 'TestPhasePredictions.bin').read_bytes()))
    assert len(predictions) == len(rows)
    anchor = state[-2][-1, 2:]
    directions = {6: (motion, rate)}
    if fitted:
        directions[7] = verify_fit(case, state[1], anchor_factor, motion, rate)
    for row, (index, guess, *fields) in zip(rows, predictions):
        seed, phase = np.array(fields).reshape((2, size))
        assert index == row[0]
        np.testing.assert_allclose(guess, row[3], atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(phase @ (seed - anchor), row[2], atol=1.e-12, rtol=0.)
        if row[1] in directions:
            axis_motion, axis_rate = directions[row[1]]
            np.testing.assert_allclose(seed - anchor, 1000. * row[2] * axis_motion, atol=1.e-8, rtol=1.e-6)
            np.testing.assert_allclose(guess, anchor_factor + 1000. * row[2] * axis_rate, atol=1.e-9, rtol=0.)
    old_axis = np.array(predictions[0][2 + size:])
    cosine = float(1000. * (old_axis @ motion))
    assert .35 < cosine < .40
    for direction in modes:
        mask = rows[:, 1] == direction
        print(f'Направление {int(direction)}. Равновесий {sum(rows[mask, 5])}, '
              f'прямых проверок {sum(direct[mask, 1])}, время {sum(direct[mask, 3] - direct[mask, 2]):.3f} с.')
    return rows, direct


def verify_fit(case, law, anchor, independent, independent_rate):
    """Сверяет направленную QR-поправку в VBA с независимой осью в одной тензорной метрике."""
    ready, width, passes, reads, before, after, started, finished = np.loadtxt(
        case / 'TestYieldTurnNativeFit.csv', delimiter=',')
    assert ready == 1. and width > 0. and 0. < passes <= 8. and passes < reads
    assert after < 1.e-6 * before and finished >= started
    packet = (case / 'TestYieldTurnNativeMotion.bin').read_bytes()
    size, factor, rate = unpack_from('<i2d', packet)
    assert size == len(independent) and factor == anchor
    native = np.frombuffer(packet[20:], '<f8')
    first, second = law.coordinates(independent), law.coordinates(native)
    distance = law.norm(first - second)
    np.testing.assert_allclose([law.norm(first), law.norm(second)], [1., 1.], atol=1.e-8, rtol=0.)
    assert distance < .05
    np.testing.assert_allclose(rate, independent_rate, atol=.03, rtol=0.)
    print(f'VBA. QR-поправок {int(passes)}, чтений остатка {int(reads)}, время {finished - started:.3f} с, '
          f'различие единичных направлений {distance:.6f} ‰.')
    return native, rate


def verify_second_turn(group, state):
    """Сравнивает равные прогнозы на последней секущей и направленной касательной в поле 58."""
    _, law, _, _, _, history, _ = state
    model, scale = STUDY['PROGRESS']['compression_model'](group, *state[:-1])
    zero = np.zeros(model.size)
    defect = model.evaluate(zero)[4].copy()
    norms = np.linalg.norm(model.mechanical_jacobian(zero), axis=0)
    load_scale = np.median(norms[:-1]) / norms[-1]
    movement = law.coordinates(history[-1, 2:]) - law.coordinates(history[-2, 2:])
    incoming = np.linalg.solve(model.b.transform, movement)
    length = np.linalg.norm(incoming)
    normal = incoming / length
    seed = np.r_[normal, (history[-1, 1] - history[-2, 1]) / length]
    width = .016 / scale
    validation = []
    for portion in (None, .001, .005):
        trial = seed if portion is None else STUDY['solve_direction_qr'](
            model, normal, seed, load_scale, portion, defect)[0]
        norm = np.linalg.norm(trial[:-1])
        axis = trial[:-1] / norm
        model.b.axis = axis
        model.phase_value = lambda x, _: float(axis @ x[:-1])
        checked = model.check(trial * (width / norm), width, width, 0)
        validation.append((float(normal @ axis), checked))
    angle, control = validation[0]
    assert angle > .99999 and not control['accepted'] and control['equilibrium']['weak'] > 10.
    for cosine, checked in validation[1:]:
        assert .25 < cosine < .27 and checked['accepted']
    print('Поле 58. Остатки прогнозов на ширине 0,016 ‰', [entry[1]['equilibrium']['weak'] for entry in validation])


def verify_residual_excess(group, state):
    """Сравнивает две цели коррекции одной фазы около границы силового допуска."""
    _, law, _, _, _, history, _ = state
    model, scale = STUDY['PROGRESS']['compression_model'](group, *state[:-1])
    norms = np.linalg.norm(model.mechanical_jacobian(np.zeros(model.size)), axis=0)
    last = law.coordinates(history[-1, 2:]) - law.coordinates(history[-2, 2:])
    movement = np.linalg.solve(model.b.transform, last)
    length = np.linalg.norm(movement)
    normal = movement / length
    seed = np.r_[normal, (history[-1, 1] - history[-2, 1]) / length]
    width = .020 / scale
    origin = np.r_[normal * width, 0.]
    basis = STUDY['plane_basis'](normal, np.median(norms[:-1]) / norms[-1])
    start = np.linalg.pinv(basis) @ (width * seed - origin)
    model.b.axis = normal
    model.phase_value = lambda x, _: float(normal @ x[:-1])
    checked = []
    for penalty in (0., 8.):
        def field(y):
            return origin + basis @ y

        def residual(y):
            r = model.evaluate(field(y))[4]
            if not penalty:
                return r
            return np.r_[r, penalty * np.sign(r) * np.maximum(abs(r) - .8, 0.)]

        def jacobian(y):
            x = field(y)
            j = model.mechanical_jacobian(x) @ basis
            if not penalty:
                return j
            active = abs(model.evaluate(x)[4]) > .8
            return np.vstack((j, (penalty * active)[:, None] * j))

        solved = least_squares(residual, start, jac=jacobian, x_scale='jac', max_nfev=120,
                               xtol=1.e-10, gtol=1.e-9, ftol=1.e-10)
        checked.append(model.check(field(solved.x), width, width, 0))
    control, penalized = checked
    assert control['equilibrium']['weak'] > 1. and not control['accepted']
    assert penalized['accepted'] and max(penalized['equilibrium'].values()) < 1.
    print(f'Поле {len(history)}. Ширина 0,020 ‰, слабая невязка '
          f'{control["equilibrium"]["weak"]:.6f} → {penalized["equilibrium"]["weak"]:.6f}.')


def verify_cold_entrance(pilot, group, state):
    """Проверяет холодный переход и повторно принимает все решения на истории исходной модели."""
    area = pilot / COLD
    case = area / 'Cases/full-34-1'
    assert not list((area / 'docs/regression').glob('*.bin'))
    meta = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert meta['ColdYieldEntrance'] and meta['FitYieldDirection'] and meta['SearchSeconds'] == 240
    strength = meta['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut'
    assert all(value is None for value in [*strength[37:44], strength[50]])
    window = STUDY['HOLLOW']['WINDOW']
    states = window['read_field_trace'](case / 'TestAcceptedBranch.bin')
    prefix = state[-2]
    assert len(states) == 73
    np.testing.assert_array_equal(states[:len(prefix)], prefix)
    starts = np.loadtxt(case / 'TestColdWindowHandoff.csv', delimiter=',', ndmin=2)
    assert starts[0, 0] == len(prefix)
    records = np.loadtxt(case / 'TestColdYieldEntrance.csv', delimiter=',', ndmin=2)
    accepted, = records[records[:, 6] == 1.]
    assert accepted[0] == len(prefix) and 0. < accepted[2] < .5
    assert accepted[5] == 1. and accepted[3] > 0.
    np.testing.assert_allclose(accepted[7], states[len(prefix), 1], atol=1.e-10, rtol=0.)
    packet = (case / 'TestYieldTurnNativeMotion.bin').read_bytes()
    size, anchor, rate = unpack_from('<i2d', packet)
    direction = np.frombuffer(packet[20:], '<f8')
    assert size == len(direction) == prefix.shape[1] - 2
    assert anchor == prefix[-1, 1]
    np.testing.assert_allclose(states[len(prefix), 2:] - prefix[-1, 2:],
                               1000. * accepted[3] * direction, atol=1.e-8, rtol=1.e-6)
    np.testing.assert_allclose(accepted[7], anchor + 1000. * accepted[3] * rate, atol=1.e-10, rtol=0.)
    section, law, dense, offset, load_direction, _, _ = state
    uses = []
    for count, row in enumerate(states[len(prefix):], len(prefix) + 1):
        assert row[0] == 1.
        field = row[2:]
        checked = group['ARC']['CHECK']['verify_trial'](section, law, dense, field, offset + row[1] * load_direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        uses.append([checked[key] for key in ('concrete', 'hoop', 'longitudinal')])
        group['ARC']['CHECK']['take'](section, law, dense, field)
        if count == 58:
            verify_second_turn(group, (*state[:5], states[:count], state[-1]))
        if count in (68, 73):
            verify_residual_excess(group, (*state[:5], states[:count], state[-1]))
    assert len(uses) > 10
    assert np.min(states[len(prefix):, 1]) < anchor - 1.
    np.testing.assert_allclose([max(states[:, 1]), states[-1, 1]], [113.70066122538, 111.620500863901],
                               atol=1.e-10, rtol=0.)
    print(f'Холодный вход. Принято полей {len(states)}, первый поворот λ = {accepted[7]:.9f}, '
          f'максимум λ = {max(states[:, 1]):.9f}.')
    print('Последнее использование бетона, хомутов и продольной арматуры', *uses[-1])
    return meta, states, np.asarray(uses)


def verify_cold_refresh(pilot, group, state, control):
    """Сверяет первые общие шаги, второй поворот и последующее равновесие на той же нагрузке."""
    area = pilot / REFRESH
    case = area / 'Cases/full-34-1'
    assert not list((area / 'docs/regression').glob('*.bin'))
    meta = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert meta['ColdYieldEntrance'] and meta['RefreshColdYieldDirection']
    assert meta['TraceWindowTrials'] and meta['SearchSeconds'] == 240
    strength = meta['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut'
    assert all(value is None for value in [*strength[37:44], strength[50]])
    window = STUDY['HOLLOW']['WINDOW']
    states = window['read_field_trace'](case / 'TestAcceptedBranch.bin')
    np.testing.assert_array_equal(states[:58], control[:58])
    assert len(states) == 71
    assert max(states[:, 1]) > max(control[:, 1])
    law = state[1]
    size = states.shape[1] - 2
    records = np.loadtxt(case / 'TestColdYieldEntrance.csv', delimiter=',', ndmin=2)
    accepted = records[records[:, 6] == 1.]
    assert list(accepted[:2, 0]) == [48., 58.]
    assert len(accepted) >= 2 and np.all(accepted[:, 5] == 1.)
    motions = dict()
    for index, factor, cosine, rate, *motion in iter_unpack(
            '<i3d' + 'd' * size, (case / 'TestColdYieldMotions.bin').read_bytes()):
        assert index not in motions
        motions[index] = (factor, cosine, rate, np.asarray(motion))
    for attempt in accepted:
        index = int(attempt[0])
        factor, cosine, rate, motion = motions[index]
        assert 0. < cosine < .5
        prior = states[index - 1]
        np.testing.assert_allclose([prior[1], cosine], [factor, attempt[2]], atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(states[index, 1], factor + 1000. * attempt[3] * rate, atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(states[index, 2:] - prior[2:], 1000. * attempt[3] * motion, atol=1.e-8, rtol=1.e-6)
        if index != 48:
            last = law.coordinates(prior[2:]) - law.coordinates(states[index - 2, 2:])
            proposed = law.coordinates(motion)
            distance = law.norm(last)
            expected = (law.norm(last + proposed)**2 - distance**2 - law.norm(proposed)**2) / (2. * distance)
            np.testing.assert_allclose(cosine, expected, atol=1.e-8, rtol=0.)
    np.testing.assert_allclose(max(states[:, 1]), 115.524627188097, atol=1.e-10, rtol=0.)
    trials = np.loadtxt(case / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    window_rejected = trials[(trials[:, 0] == 70.) & (trials[:, 3] == 2.)]
    np.testing.assert_array_equal(window_rejected[:, [1, 6, 8]], [[0., 0., 0.], [1., 0., 0.], [2., 0., 0.], [3., 0., 0.]])
    window['take_fields'](group['ARC'], state, states)
    print(f'Повторный холодный поворот. Полей {len(states)}, максимум λ = {max(states[:, 1]):.9f}, '
          f'последнее λ = {states[-1, 1]:.9f}.')
    return meta, states


def main():
    """Проверяет эксперимент по заархивированным полям на исходной истории."""
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        group, initial, ref = STUDY['load_study'](root)
        state = group['ARC']['original_history'](initial, ref, 48)
        pilot = root / STUDY['HOLLOW']['BASE']['PILOT']
        verify_turn(pilot, group, state, NATIVE, [1., 1., 0., 1., 1., 1.])
        verify_turn(pilot, group, state, NATIVE_FIT, [1., 1., 0., 1., 1., 1., 1., 1., 0.])
        _, control, _ = verify_cold_entrance(pilot, group, group['ARC']['original_history'](initial, ref, 48))
        verify_cold_refresh(pilot, group, group['ARC']['original_history'](initial, ref, 48), control)


if __name__ == '__main__':
    main()
