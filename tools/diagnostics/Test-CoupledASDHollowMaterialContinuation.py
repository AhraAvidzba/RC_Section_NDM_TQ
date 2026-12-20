"""ДЛЯ ТЕСТОВ. Сравнивает принятые траектории с материальным прогнозом и штатным шагом."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


ROOT = Path(__file__).parent
COORDINATE = run_path(str(ROOT / 'Test-CoupledASDHollowMaterialCoordinate.py'))
STUDY, WINDOW, SOURCE, CHECKPOINT, PREFIX = (
    COORDINATE[key] for key in ('STUDY', 'WINDOW', 'SOURCE', 'CHECKPOINT', 'PREFIX'))
CONTROL = 'HollowWindowResume82Control20261220'
FORECAST = 'HollowWindowResume82MaterialForecast20261220'


def verify_run(pilot, label, prefix, packet, group, state, use_material_forecast):
    """Проверяет все принятые поля и длину последовательности на неизменном префиксе."""
    area = pilot / label
    case = area / 'Cases/full-34-1'
    passport = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['ResumeAcceptedWindow'] and passport['SearchSeconds'] == 120
    assert passport.get('ContinueWindowWithMaterialForecast', False) == use_material_forecast
    assert (area / 'docs/regression/CondensedPrefix.bin').read_bytes() == packet[0]
    assert (area / 'docs/regression/WindowCheckpoint.bin').read_bytes() == packet[1]
    states = WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin')
    np.testing.assert_array_equal(states[:PREFIX], prefix)
    arc = group['ARC']
    section, law, dense, offset, direction, _, _ = state
    WINDOW['take_fields'](arc, state, prefix)
    history_at_anchor = dense.state[2][:, :, :dense.nc].copy()
    WINDOW['take_fields'](arc, (*state[:5], prefix, state[-1]), states[:-1])
    last = arc['CHECK']['verify_trial'](section, law, dense, states[-1, 2:], offset + states[-1, 1] * direction)
    assert last['accepted'] and max(last['equilibrium'].values()) <= 1.
    _, trial = dense.kernel.SingleTest(section.b @ states[-1, 2:], dense.state)
    material_change = trial[2][:, :, :dense.nc] - history_at_anchor
    assert material_change.min() >= -1.e-14
    weights = np.asarray(section.points)[:dense.nc, 2]
    means = (material_change @ weights).mean(axis=-1) / sum(weights)
    coordinates = [law.coordinates(row[2:]) for row in states[PREFIX - 1:]]
    travel = sum(law.norm(next_field - field) for field, next_field in zip(coordinates, coordinates[1:]))
    phase = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    for row in phase:
        index = int(row[0])
        assert PREFIX <= index < len(states)
        np.testing.assert_allclose(row[5], states[index, 1], atol=1.e-10, rtol=0.)
        local = law.norm(coordinates[index - PREFIX + 1] - coordinates[index - PREFIX])
        np.testing.assert_allclose(1000. * row[8], local, atol=1.e-9, rtol=0.)
    strength = passport['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut'
    assert all(value is None for value in [*strength[37:44], strength[50]])
    print(f'{label}. Принято {len(states) - PREFIX} новых полей, изменение {travel:.6f} ‰, '
          f'максимум новых λ = {max(states[PREFIX:, 1]):.9f}, последнее λ = {states[-1, 1]:.9f}, {strength[51]}.')
    print('Последнее использование бетона, хомутов и продольной арматуры',
          *(last[key] for key in ('concrete', 'hoop', 'longitudinal')))
    print(f'Средние приращения истории бетона по растяжению и сжатию {1.e6 * means[0]:.6f} и {1.e6 * means[1]:.6f} мкм/м.')
    return case, states, phase


def verify_forecasts(case, states, phase):
    """Сверяет прогнозы, фактически принятые новым проходом, с обычными проверками окна."""
    rows = np.loadtxt(case / 'TestWindowMaterialContinuation.csv', delimiter=',', ndmin=2)
    advanced = rows[rows[:, 10] == 2.]
    assert len(advanced) == 4
    assert np.all(advanced[:, 4] == 1.) and np.all(advanced[:, 7] == 1.)
    for row in advanced:
        index = int(row[0])
        accepted, = phase[phase[:, 0] == index]
        np.testing.assert_allclose(row[11], accepted[5], atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(row[11], states[index, 1], atol=1.e-10, rtol=0.)
        assert row[6] >= .8 * row[1] and accepted[7] <= 1.
        assert row[1] - 1.e-12 <= accepted[9] <= 1.5 * row[1] + 1.e-12
    first, = advanced[advanced[:, 0] == PREFIX]
    assert first[8] <= 3.
    duration = first[13] - first[12]
    print(f'Материальных прогнозов {int(sum(rows[:, 7]))}, оконных решений с их поля {len(advanced)}, '
          f'первая последовательность поправок {duration:.3f} с.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    packet = CHECKPOINT['prepare_checkpoint'](CHECKPOINT['ARCHIVE'], SOURCE, PREFIX)
    with TemporaryDirectory() as working:
        root = Path(working)
        group, initial, ref = STUDY['load_study'](root)
        pilot = root / STUDY['HOLLOW']['BASE']['PILOT']
        prefix = WINDOW['read_field_trace'](pilot / SOURCE / 'Cases/full-34-1/TestAcceptedBranch.bin')[:PREFIX]
        for label in (CONTROL, FORECAST):
            state = group['ARC']['original_history'](initial, ref, 48)
            case, states, phase = verify_run(pilot, label, prefix, packet, group, state, label == FORECAST)
            if label == FORECAST:
                verify_forecasts(case, states, phase)


if __name__ == '__main__':
    main()
