"""ДЛЯ ТЕСТОВ. Сверяет выбор касательной ASD и прогноз на односторонней ветви материала."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


PHASE = run_path(str(Path(__file__).with_name('Test-CoupledASDProjectedPhase.py')))
GUIDE = PHASE['GUIDE']
SPECTRAL = 'PointedSpectralTrace20261219'
DIFFERENCE = 'PointedDifferenceTraceB20261219'


def derivative_errors(model, position, direction):
    """Сравнивает касательную с двумя раздельными направленными производными."""
    diff = 1.e-6
    base = model.evaluate(position)[4]
    tangent = model.mechanical_jacobian(position) @ direction
    forward = (model.evaluate(position + diff * direction)[4] - base) / diff
    backward = (base - model.evaluate(position - diff * direction)[4]) / diff
    scale = max(np.linalg.norm(forward), np.linalg.norm(backward), 1.e-12)
    return tuple(np.linalg.norm(v) / scale for v in (tangent-forward, tangent-backward, forward-backward))


def measure_direction(root, engine, case, states):
    """Проверяет касательную в принятом поле и на малом приращении по секущей."""
    api = engine['A']
    ref = root / GUIDE['REF']
    for anchor in (34, 36, 38, 39, 40, 41, 42, 44, 52):
        inputs = api['make'](case, ref, anchor)
        model = engine['T']['model'](inputs)
        last, prior = states[anchor-1], states[anchor-2]
        origin = model.coordinates(last[2:], last[1])
        direction = origin - model.coordinates(prior[2:], prior[1])
        direction /= np.linalg.norm(direction[:model.n])
        at_origin = derivative_errors(model, origin, direction)
        shifted = derivative_errors(model, origin + .001 * direction, direction)
        assert at_origin[2] > .3 and max(shifted) < 3.e-5
        print(f'Опора {anchor}, расхождение сторон {at_origin[2]:.4g}, '
              f'на приращении {shifted[2]:.4g}, погрешность аналитической {max(shifted[:2]):.4g}')


def verify_native(root, reference_states):
    """Сверяет нативные расчёты, действительные счётчики касательной и сохранённые результаты Excel."""
    audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
    ref = root / GUIDE['REF']
    for index, name in enumerate((SPECTRAL, DIFFERENCE)):
        case = root / name / 'Cases/peak-59-1'
        result, states, _ = GUIDE['verify'](case, root, audit, ref, 'PointedSection', 59, 'peak')
        trace = np.loadtxt(case / 'TestSpectralTangents.tsv', ndmin=2)
        assert trace.shape[1] == 12
        assert np.all(trace[:, 2] == (7, 0)[index])
        counters = trace[:, 3:].reshape(-1, 3, 3)
        assert np.all(np.diff(counters, axis=0) >= 0.)
        assert np.all(counters[:, :, 2] <= counters[:, :, 1])
        assert np.all(counters[:, :, 1] <= counters[:, :, 0])
        refined, requested, succeeds = counters[-1].sum(axis=0)
        if index == 0:
            assert succeeds == 166611 and requested == refined == 171231
            np.testing.assert_array_equal(states, reference_states[:len(states)])
        else:
            assert refined > 0 and not requested and not succeeds
        calls = np.loadtxt(case / 'TestGuidedHybrid.tsv', ndmin=2)
        print(f'{name}, {result["status"]}, состояний {len(states)}, λ={max(states[:, 1]):.8f}, '
              f'аналитические {succeeds:.0f}/{requested:.0f}, уточнённые {refined:.0f}, '
              f'{len(calls)} вызовов корректора за {calls[:, 10].sum():.3f} с')


def shifted_trace(root, engine, case):
    """Продолжает состояние 41 с касательной, снятой на малом положительном приращении."""
    api = engine['A']
    ref = root / GUIDE['REF']
    states = PHASE['SENSITIVITY']['DATA']['ORDER']['fields'](case)
    support, error = PHASE['uncertainty_at'](case, ref, engine, states, 38)
    peak = float(np.max(states[:41, 1]))
    assert peak - (support-error) <= .02 * peak
    threshold = .95 * (support-error)
    trace = np.loadtxt(root / PHASE['QUICK'] / 'TestFieldCorrection.tsv')
    inputs = api['make'](case, ref, 41)
    model = engine['T']['model'](inputs)
    width = 1000. * min(trace[(trace[:, 0] == 41) & (trace[:, 3] == 0), 2]) / model.b.last_length
    origin, secant, basis = PHASE['phase_coordinates'](model, inputs[-1])
    forecast = origin + width * secant
    shifted = origin + .001 * secant
    guess = PHASE['projected_seed'](model, forecast, basis, width, linearize_at=shifted)
    row, point = PHASE['correct'](model, api, forecast, basis, width, guess, 42)
    assert row['accepted'] and row['evaluations'] == 4
    check_tail(model, point, row, threshold)
    inputs = api['commit'](inputs, row)
    for _ in range(8):
        model = engine['T']['model'](inputs)
        origin, secant, basis = PHASE['phase_coordinates'](model, inputs[-1])
        row, point = PHASE['advance_phase'](model, api, origin, secant, basis, .65)
        assert row is not None
        check_tail(model, point, row, threshold)
        inputs = api['commit'](inputs, row)


def check_tail(model, point, row, threshold):
    """Печатает проверенную нагрузку и запас до подтверждения спада по тому же левому плечу."""
    uncertainty = float(np.sum(PHASE['SENSITIVITY']['sensitivity'](model, point)[4]))
    separation = threshold - row['factor'] - uncertainty
    assert row['accepted'] and separation < 0.
    print(f'λ={row["factor"]:.6f}, невязка {row["error"]:.5f}, '
          f'ошибка нагрузки {uncertainty:.5f}, запас спада {separation:.5f}')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = PHASE['SENSITIVITY']['load'](root)
        for label in ('GuidedContraction', 'PointedFullGuided', 'SpectralField'):
            GUIDE['BAND']['EVENT']['load_evidence'](root, f'CoupledStandard{label}20261219.zip')
        case = root / PHASE['FULL']
        states = PHASE['SENSITIVITY']['DATA']['ORDER']['fields'](case)
        verify_native(root, states)
        measure_direction(root, engine, case, states)
        shifted_trace(root, engine, case)


if __name__ == '__main__':
    main()
