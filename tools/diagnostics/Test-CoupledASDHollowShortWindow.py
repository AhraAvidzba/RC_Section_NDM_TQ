"""ДЛЯ ТЕСТОВ. Сверяет очередность попыток и принятую историю короткой фазовой пробы."""

from pathlib import Path
from runpy import run_path
from struct import unpack
from tempfile import TemporaryDirectory

import numpy as np


BASE = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowWindowGap.py')))
HOLLOW, PREPARE, NATIVE, GUIDE = (BASE[name] for name in ('HOLLOW', 'PREPARE', 'NATIVE', 'GUIDE'))
PROFILE = 'HollowReplayPhaseWindowTrialProfileVerified20261220'
REPLAY = 'HollowReplayPhasePreferShortWindow20261220'
COLD = 'HollowColdPhasePreferShortWindow20261220'
FORECAST = 'HollowReplayPhaseBestFixedForecast20261220'
RESUMED = 'HollowReplayPhasePreferShortWindow94Native20261220'
RESUMED_101 = 'HollowReplayPhasePreferShortWindow101Native20261220'
RESUMED_108 = 'HollowReplayPhasePreferShortWindow108Verified20261220'
RESUMED_129 = 'HollowReplayPhasePreferShortWindow129Native20261220'
SURVEY = 'HollowReplayPhaseSurveyWidths94Native20261220'
CHECKPOINT = run_path(str(Path(__file__).parent / 'ASDNativeEnd/Prepare-WindowCheckpoint.py'))


def verify_trials(case, states, prefer_short):
    """Сверяет сокращение наклона и время каждого вызова на той же принятой истории."""
    meta = GUIDE['read'](case / 'NativeRun.json')
    assert meta['TraceWindowTrials'] and meta.get('PreferShortWindowAfterContraction', False) == prefer_short
    phase = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    trials = np.loadtxt(case / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    prior, last = phase[np.isin(phase[:, 0], [48., 49.])]
    assert last[1] == 1. and last[12] == 1. and np.max(states[:50, 1]) == states[49, 1]
    ratio = (states[49, 1] - states[48, 1]) * prior[8] / ((states[48, 1] - states[47, 1]) * last[8])
    np.testing.assert_allclose(ratio, .175790219, atol=1.e-9, rtol=0.)
    step = trials[trials[:, 0] == 50.]
    if prefer_short:
        np.testing.assert_array_equal(step[:, [1, 3, 4, 8]], [[-1., 1., .000125, 1.]])
    else:
        np.testing.assert_array_equal(step[:, [1, 3, 4, 8]], [
            [0., 2., .00025, 0.], [0., 1., .00025, 0.],
            [1., 2., .000125, 0.], [1., 1., .000125, 1.],
        ])
    np.testing.assert_allclose(step[-1, 9], states[50, 1], atol=1.e-10, rtol=0.)
    duration = step[-1, 11] - step[0, 10]
    print(f'{case.parent.parent.name}. Поле 51 при λ = {states[50, 1]:.9f}, пробы заняли {duration:.3f} с.')
    return duration


def verify_forecast_control(pilot, prefix):
    """Проверяет различие начальной невязки и фактической стоимости поправки."""
    case = pilot / FORECAST / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['UseBestFixedStageForecast'] and passport['ReplayInitialWindow']
    states = HOLLOW['WINDOW']['read_field_trace'](case / 'TestAcceptedBranch.bin')
    assert states.tobytes() == prefix[:48].tobytes()
    stages = np.loadtxt(case / 'TestFixedPhaseStages.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(stages[1, [0, 3, 5]], [.3125, 64., 1.])
    assert 33. < stages[1, 8] < stages[1, 7] < stages[1, 6] < 47.
    strength = passport['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut'
    assert all(value is None for value in [*strength[37:44], strength[50]])


def verify_resumed_window(arc, state, pilot):
    """Воспроизводит новое равновесие после восстановления последнего холодного окна."""
    cold = pilot / COLD / 'Cases/full-34-1'
    resumed = pilot / RESUMED / 'Cases/full-34-1'
    passport = GUIDE['read'](resumed / 'NativeRun.json')
    assert passport['ReplayInitialWindow'] and passport['ResumeAcceptedWindow']
    window = HOLLOW['WINDOW']
    prefix = pilot / RESUMED / 'docs/regression'
    assert (prefix / 'CondensedPrefix.bin').read_bytes() == (cold / 'TestAcceptedBranch.bin').read_bytes()
    checkpoint = unpack('<2id3idi', (prefix / 'WindowCheckpoint.bin').read_bytes())
    phase = np.loadtxt(cold / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    cold_trials = np.loadtxt(cold / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    last_trial, = cold_trials[(cold_trials[:, 0] == 93.) & (cold_trials[:, 8] == 1.)]
    np.testing.assert_array_equal(checkpoint, [48, 46, 1.3 * phase[-1, 9], 1, 0,
                                               last_trial[6], last_trial[7], 0])
    states, rows, status = window['verify_vba_case'](arc, state, pilot, RESUMED, 94, 115)
    assert status == 'TimeOut' and len(states) == 101
    np.testing.assert_allclose([max(states[:, 1]), rows[-1, 6]], [145.134768851888, .815833519610466],
                               atol=1.e-10, rtol=0.)
    resumed_trials = np.loadtxt(resumed / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(resumed_trials[0, :10], cold_trials[-1, :10])
    first, = resumed_trials[(resumed_trials[:, 0] == 94.) & (resumed_trials[:, 8] == 1.)]
    np.testing.assert_array_equal(first[[1, 3, 4]], [2., 4., .0000625])
    print(f'Переход 94→95 после восстановления. {first[11] - resumed_trials[0, 10]:.3f} с.')


def verify_resumed_tail(arc, state, pilot, source, name, size, seconds, count, factor, use, expected='TimeOut'):
    """Сверяет преобразование записи VBA в новую контрольную историю и продолженные равновесия."""
    run = pilot / name
    packet = run / 'docs/regression'
    case = run / 'Cases/full-34-1'
    history, checkpoint = CHECKPOINT['prepare_checkpoint'](BASE['BASE']['ARCHIVE'], source)
    assert (packet / 'CondensedPrefix.bin').read_bytes() == history
    assert (packet / 'WindowCheckpoint.bin').read_bytes() == checkpoint
    states, rows, status = HOLLOW['WINDOW']['verify_vba_case'](
        arc, state, pilot, name, size, seconds, ending_material=('растяжения хомута', 'hoop'))
    assert status == expected and len(states) == count
    np.testing.assert_allclose([max(states[:, 1]), rows[-1, 6]], [factor, use], atol=1.e-10, rtol=0.)
    prior = np.loadtxt(pilot / source / 'Cases/full-34-1/TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    current = np.loadtxt(case / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    first = prior[prior[:, 0] == size][0]
    np.testing.assert_array_equal(current[0, :6], first[:6])
    np.testing.assert_allclose(current[0, 7], first[7], atol=1.e-7, rtol=0.)
    if expected == 'TimeOut':
        assert current[0, 6] == first[6]
    else:
        assert first[8] == 0. and current[0, 8] == 1.
        assert max(states[:, 1]) == states[-1, 1]
        stock = pilot / 'HollowColdCurrentWindowCoreIntegratedMaterial20261220' / 'Cases/full-34-1'
        reference = HOLLOW['WINDOW']['read_field_trace'](stock / 'TestAcceptedBranch.bin')
        np.testing.assert_array_equal(states[:48], reference[:48])
        assert states[48, 1] < reference[48, 1] and factor > max(reference[:, 1])
    if name == RESUMED_101:
        retry = current[current[:, 0] == 102.]
        np.testing.assert_array_equal(retry[:, [1, 3, 4, 8]], [
            [-1., 1., .000125, 0.], [0., 2., .00025, 0.], [0., 1., .00025, 0.], [1., 2., .000125, 1.],
        ])


def verify_width_survey(arc, state, pilot):
    """Проверяет на одинаковой истории выбор ширины по остатку короткой пробы."""
    relative_case = Path('Cases/full-34-1')
    case = pilot / SURVEY / relative_case
    meta = GUIDE['read'](case / 'NativeRun.json')
    assert meta['SurveyWindowWidths'] and meta['ResumeAcceptedWindow']
    states, _, status = HOLLOW['WINDOW']['verify_vba_case'](arc, state, pilot, SURVEY, 94, 115)
    control = pilot / RESUMED / relative_case
    control_states = HOLLOW['WINDOW']['read_field_trace'](control / 'TestAcceptedBranch.bin')
    assert status == 'TimeOut' and len(states) >= 99
    np.testing.assert_array_equal(states, control_states[:len(states)])
    trials = np.loadtxt(case / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(trials[:3, [0, 1, 3, 4, 8]], [
        [94., -4., 3., .00025, 0.], [94., -3., 3., .000125, 0.], [94., -2., 3., .0000625, 0.],
    ])
    assert 0. < trials[0, 12] < trials[1, 12] < trials[2, 12]
    np.testing.assert_array_equal(trials[3, [1, 3, 4, 8]], [-1., 4., .00025, 0.])
    accepted, = trials[(trials[:, 0] == 94.) & (trials[:, 8] == 1.)]
    assert accepted[4] == .0000625
    reference = np.loadtxt(control / 'TestNativeWindowTrials.csv', delimiter=',', ndmin=2)
    baseline, = reference[(reference[:, 0] == 94.) & (reference[:, 8] == 1.)]
    assert accepted[11] - trials[0, 10] > baseline[11] - reference[0, 10]


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], BASE['BASE']['ARCHIVE']):
            NATIVE['load_runs'](root, archive)
        ref = root / 'HollowReference'
        HOLLOW['BASE']['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        arc = PREPARE['load_group_code'](root / 'Checks')['ARC']
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / HOLLOW['BASE']['PILOT']
        control = HOLLOW['WINDOW']['read_field_trace'](
            pilot / BASE['COLD_GROWTH'] / 'Cases/full-34-1/TestAcceptedBranch.bin')
        measured = []
        for name, limit, replay in ((PROFILE, 105, True), (REPLAY, 105, True), (COLD, 240, False)):
            state = arc['original_history'](initial, ref, 48)
            fields = BASE['verify_limited_growth'](arc, state, pilot, name, 180.664366665029, limit, replay)
            common = min(len(fields), len(control))
            assert fields[:common].tobytes() == control[:common].tobytes()
            measured.append(verify_trials(pilot / name / 'Cases/full-34-1', fields, name != PROFILE))
        assert measured[0] > 30. and max(measured[1:]) < 3.
        verify_forecast_control(pilot, control)
        verify_resumed_window(arc, arc['original_history'](initial, ref, 48), pilot)
        verify_resumed_tail(arc, arc['original_history'](initial, ref, 48), pilot, RESUMED, RESUMED_101,
                            101, 115, 108, 145.654415517171, .874610598871717)
        verify_resumed_tail(arc, arc['original_history'](initial, ref, 48), pilot, RESUMED_101, RESUMED_108,
                            108, 180, 129, 147.963480072531, .931684445603681)
        verify_resumed_tail(arc, arc['original_history'](initial, ref, 48), pilot, RESUMED_108, RESUMED_129,
                            129, 240, 151, 151.948689174737, .990834218252875, expected='OK')
        verify_width_survey(arc, arc['original_history'](initial, ref, 48), pilot)


if __name__ == '__main__':
    main()
