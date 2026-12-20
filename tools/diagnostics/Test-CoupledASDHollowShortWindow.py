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


if __name__ == '__main__':
    main()
