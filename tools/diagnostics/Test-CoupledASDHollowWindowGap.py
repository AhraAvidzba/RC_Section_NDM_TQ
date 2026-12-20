"""ДЛЯ ТЕСТОВ. Сверяет два равновесия от общей истории и интервалы оконной фазы ASD."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


BASE = run_path(str(Path(__file__).with_name('Test-CoupledASDRecentWidthRegression.py')))
HOLLOW, PREPARE, NATIVE, GUIDE = (BASE[name] for name in ('HOLLOW', 'PREPARE', 'NATIVE', 'GUIDE'))
ALTERNATIVE = Path('tests/fixtures/CoupledStandardHollowWindow104Directions20261219.zip')
HOMOTOPY = Path('tests/fixtures/CoupledStandardHollowWindowDefect_20261219.zip')
STANDARD = 'HollowColdCurrentWindowCoreAdaptivePhaseWidthRepeat20261220'
COMPRESSION = 'HollowWindow155Native'
ADJACENT = 'HollowColdCurrentWindowAdjacentInitial20261220'
NARROW = 'HollowColdCurrentWindowNarrowGapProbe20261220'
EXACT = 'HollowColdCurrentWindowExactElimination20261220'
ORTHOGONAL = 'HollowReplayPhaseOrthogonalBox20261220'
BUDGET = 'HollowReplayPhaseEvaluationBudget20261220'
SHORT_STAGE = 'HollowReplayPhaseShortInitialStage20261220'
REPLAY_GROWTH = 'HollowReplayPhaseStageGrowth20261220'
COLD_GROWTH = 'HollowColdPhaseStageGrowth20261220'


def compare_entrances(group, state, pilot):
    """Вычисляет проекции и отклик материалов при одной принятой истории из 48 полей."""
    arc = group['ARC']
    section, law, dense, offset, direction, prefix, _ = state
    cases = [pilot / name / 'Cases/full-34-1' for name in (STANDARD, COMPRESSION)]
    passports = [GUIDE['read'](case / 'NativeRun.json') for case in cases]
    assert passports[0]['SourceSHA256'] == passports[1]['SourceSHA256']
    traces = [HOLLOW['WINDOW']['read_field_trace'](case / 'TestAcceptedBranch.bin') for case in cases]
    for fields in traces:
        assert fields[:48].tobytes() == prefix.tobytes()

    handoff = np.loadtxt(cases[0] / 'TestColdWindowHandoff.csv', delimiter=',', ndmin=2)
    initial, = handoff[handoff[:, 0] == 48.]
    width = 1000. * initial[5]
    span = passports[0]['PhaseSpan']
    coordinates = law.coordinates(prefix[-1, 2:])
    window = coordinates - law.coordinates(prefix[-16, 2:])
    window_length = law.norm(window)

    coarse, axis, rate, _ = arc['build'](section, law, dense, offset, direction, prefix, 'window')
    model = group['CurrentCompressionGroup'](coarse.b, dense, explicit_reactions=False)
    model.b.axis = axis
    zero = np.zeros(model.size)
    model.set_group(zero, np.r_[axis, rate], 6, 'current')
    point = int(model.indices[0])
    measures = [model.phase_value(zero, point)]
    increments, projections, uses = [], [], []
    for fields in traces:
        factor, field = fields[48, 1], fields[48, 2:]
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, offset + factor * direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        movement = law.coordinates(field) - coordinates
        length = law.norm(movement)
        projection = (law.norm(window + movement)**2 - window_length**2 - length**2) / (2. * window_length)
        assert projection >= .5 * length > 0.
        increments.append(movement)
        projections.append(projection)
        measures.append(model.phase_value(model.coordinates(field, factor), point))
        uses.append(checked['concrete'])

    window_projection, compression_projection = projections
    assert width <= window_projection <= span * width
    assert width * span / 2. < compression_projection < width
    assert width / span < compression_projection
    assert measures[1] < measures[0] < measures[2]
    np.testing.assert_allclose(projections, [.285759, .166236], atol=1.e-6, rtol=0.)
    np.testing.assert_allclose(uses, [.288753215719979, .3090698], atol=1.e-7, rtol=0.)
    separation = law.norm(increments[0] - increments[1])
    print(f'Общая опора λ = {prefix[-1, 1]:.9f}. Зазор {width * span / 2.:.6f}–{width:.6f} ‰.')
    print(f'Проекции {window_projection:.6f} и {compression_projection:.6f} ‰. Расстояние полей {separation:.6f} ‰.')
    print(f'Текущая мера сжатия группы {measures[0]:.6%} → {measures[1]:.6%} и {measures[2]:.6%}.')
    print(f'Максимумы двух историй λ = {max(traces[0][:, 1]):.9f} и {max(traces[1][:, 1]):.9f}.')
    return width, span


def verify_adjacent_trial(arc, state, pilot, name, width, span, *, fixed_phase_norm=None):
    """Подтверждает отказ соседнего окна и равновесия после возврата к обычному шагу."""
    narrow = fixed_phase_norm is not None
    case = pilot / name / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['SearchSeconds'] == 240
    assert passport['CoreWindowContinuation'] and passport['ColdWindowHandoff'] and passport['UseAdjacentInitialWindow']
    assert passport.get('NarrowAdjacentWindow', False) == narrow
    assert passport.get('ExactAdjacentPhase', False) == (name == EXACT)
    assert not (case / 'TestWindowPhase.csv').exists()
    assert not (pilot / name / 'docs/regression/CondensedPrefix.bin').exists()
    handoff, = np.loadtxt(case / 'TestColdWindowHandoff.csv', delimiter=',', ndmin=2)
    assert handoff[0] == 48.
    initial = .5 * (1. + .5 * span) * width if narrow else width / span
    np.testing.assert_allclose(1000. * handoff[5], initial, atol=1.e-12, rtol=0.)
    if narrow:
        rows = np.loadtxt(case / 'TestInitialWindowTrials.csv', delimiter=',', ndmin=2)
        assert rows.shape == (8, 9) and np.all(rows[:, 7] == 0.)
        np.testing.assert_array_equal(rows[:, 0], np.repeat(np.arange(4), 2))
        np.testing.assert_allclose(1000. * rows[:, 3], initial * 2.**-rows[:, 0], atol=1.e-12, rtol=0.)
        assert rows[0, 5] == 150.
        np.testing.assert_allclose(rows[0, 6], fixed_phase_norm, atol=1.e-7, rtol=0.)
    fields = HOLLOW['WINDOW']['read_field_trace'](case / 'TestAcceptedBranch.bin')
    section, law, dense, offset, direction, prefix, _ = state
    assert len(fields) == 52 and fields[:48].tobytes() == prefix.tobytes()
    np.testing.assert_allclose(fields[48:, 1], [112.771022918242, 111.690332673218, 111.626040438481, 111.270056626454],
                               atol=1.e-10, rtol=0.)
    for row in fields[48:]:
        field = row[2:]
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, row[0] * offset + row[1] * direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        arc['CHECK']['take'](section, law, dense, field)
    strength = passport['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut'
    assert all(value is None for value in [*strength[37:44], strength[50]])
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Оконная фаза после поля 48: принято 0, возвратов к обычному шагу 1.' in report
    print(f'{name}. TimeOut, равновесий {len(fields)}, достигнуто λ = {max(fields[:, 1]):.9f}.')
    return fields


def verify_independent_middle(group, state, width, span):
    """Ищет равновесие в середине зазора от секущего прогноза на общей истории."""
    source_name = 'Independent/WindowDefect/Probe-Defect.py'
    with ZipFile(HOMOTOPY) as archive:
        source = archive.read(source_name).decode('utf-8-sig')
    # Берём вспомогательные функции опубликованного опыта без запуска его серии.
    helper, _ = source.split('with TemporaryDirectory() as work:', 1)
    functions = {}
    exec(compile(helper, source_name, 'exec'), functions)
    section, law, dense, offset, direction, prefix, _ = state
    model, scale = functions['P']['compression_model'](group, section, law, dense, offset, direction, prefix)
    axis = model.b.axis.copy()
    model.indices = np.array([0])
    model.phase_value = lambda x, _: float(axis @ x[:-1])
    model.material_jacobian = lambda x, _: np.r_[axis, 0.]
    projected = functions['T']['ProjectedLoad'](model, 'minimax')
    target = .5 * (1. + .5 * span) * width
    initial_norm = max(abs(projected.projector @ projected.read(axis * (target / scale))))
    calls = {'residual': 0, 'jacobian': 0}

    def counted(operation, key):
        def measure(*args, **kwargs):
            calls[key] += 1
            return operation(*args, **kwargs)
        return measure

    projected.read = counted(projected.read, 'residual')
    model.mechanical_jacobian = counted(model.mechanical_jacobian, 'jacobian')
    result = functions['homotopy'](projected, axis, target / scale, .25, 30.)
    assert result['reached'] == 1. and result['accepted'] and max(result['equilibrium'].values()) <= 1.
    assert 118. < result['factor'] < 119.
    print(f'Независимая поправка при проекции {target:.6f} ‰. λ = {result["factor"]:.9f}.')
    print(f'Независимая начальная приведённая невязка {initial_norm:.6f}.')
    print('Стадии снятия невязки и число поправок',
          [(row['reached'], row['evals']) for row in result['trace']])
    print(f'Независимая поправка: {calls["residual"]} чтений невязки, {calls["jacobian"]} сборок касательной.')
    return initial_norm


def verify_replayed_stages(state, pilot, width, span, norm):
    """Сверяет опыт с разным числом вычислений на одной фазе и одном префиксе."""
    for name, limit, expected in (
            (ORTHOGONAL, 100, [[.25, 64, 64, 0], [.125, 64, 10, 1], [.3125, 62, 31, 1], [.59375, 30, 30, 0]]),
            (BUDGET, 115, [[.25, 128, 128, 0], [.125, 128, 10, 1], [.3125, 128, 31, 1],
                           [.59375, 128, 124, 1], [1., 11, 11, 0]]),
            (SHORT_STAGE, 115, [[.125, 128, 10, 1], [.3125, 128, 31, 1],
                                [.59375, 128, 124, 1], [1., 139, 139, 0]])):
        case = pilot / name / 'Cases/full-34-1'
        passport = GUIDE['read'](case / 'NativeRun.json')
        assert passport['ReadOnly'] and passport['SearchSeconds'] == limit
        assert passport['ReplayInitialWindow'] and passport['ExactAdjacentPhase'] and passport['OrthogonalPhaseTrust']
        assert passport.get('ExtendFixedPhaseBudget', False) == (name != ORTHOGONAL)
        assert passport.get('ShortFirstFixedPhaseStage', False) == (name == SHORT_STAGE)
        assert not (case / 'TestWindowPhase.csv').exists()
        fields = HOLLOW['WINDOW']['read_field_trace'](case / 'TestAcceptedBranch.bin')
        assert fields.tobytes() == state[-2].tobytes()
        trials = np.loadtxt(case / 'TestInitialWindowTrials.csv', delimiter=',', ndmin=2)
        target = .5 * (1. + .5 * span) * width
        np.testing.assert_allclose(1000. * trials[0, 3], target, atol=1.e-12, rtol=0.)
        np.testing.assert_allclose(trials[0, 6], norm, atol=1.e-7, rtol=0.)
        stages = np.loadtxt(case / 'TestFixedPhaseStages.csv', delimiter=',', ndmin=2)
        np.testing.assert_array_equal(stages[:len(expected), [0, 2, 3, 5]], expected)
        assert trials[0, 5] == (150. if name == ORTHOGONAL else 320.)
        strength = passport['Strength']
        assert strength[29] == 'OK' and strength[51] == 'TimeOut'
        assert all(value is None for value in [*strength[37:44], strength[50]])
        completed = stages[:len(expected)][stages[:len(expected), 5] == 1.]
        print(f'{name}. Снято {max(completed[:, 0]):.3%} вспомогательной невязки на первой ширине.')


def verify_limited_growth(arc, state, pilot, name, norm, limit, replay):
    """Воспроизводит исходное равновесие после снятия вспомогательной невязки."""
    case = pilot / name / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['SearchSeconds'] == limit
    assert passport['ExactAdjacentPhase'] and passport['OrthogonalPhaseTrust'] and passport['LimitFixedPhaseGrowth']
    assert passport['ReplayInitialWindow'] == replay
    stages = np.loadtxt(case / 'TestFixedPhaseStages.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(stages[:5, [0, 3, 5]],
                                  [[.125, 10, 1], [.3125, 31, 1], [.5, 11, 1], [.78125, 72, 1], [1., 112, 1]])
    trials = np.loadtxt(case / 'TestInitialWindowTrials.csv', delimiter=',', ndmin=2)
    assert trials[0, 7] == 1. and trials[0, 5] == 253.
    np.testing.assert_allclose(trials[0, 6], norm, atol=1.e-7, rtol=0.)
    rows = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    first = rows[0]
    assert first[0] == 48. and first[1] == 2. and first[7] <= 1.
    np.testing.assert_allclose(first[9], first[4], atol=1.e-13, rtol=0.)
    fields = HOLLOW['WINDOW']['read_field_trace'](case / 'TestAcceptedBranch.bin')
    section, law, dense, offset, direction, prefix, _ = state
    assert len(fields) > 48 and fields[:48].tobytes() == prefix.tobytes()
    np.testing.assert_allclose(fields[48, 1], 118.313381401767, atol=1.e-10, rtol=0.)
    anchor = law.coordinates(prefix[-1, 2:])
    movement = law.coordinates(fields[48, 2:]) - anchor
    axis = anchor - law.coordinates(prefix[-16, 2:])
    length, axis_length = law.norm(movement), law.norm(axis)
    projection = (law.norm(axis + movement)**2 - axis_length**2 - length**2) / (2. * axis_length)
    np.testing.assert_allclose([length / 1000., projection / 1000.], first[8:10], atol=1.e-12, rtol=0.)
    assert 0. < .5 * length <= projection and length <= 2000. * first[4]
    for row in fields[48:]:
        field = row[2:]
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, row[0] * offset + row[1] * direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        arc['CHECK']['take'](section, law, dense, field)
    strength = passport['Strength']
    assert strength[29] == 'OK'
    status = strength[51]
    if status == 'TimeOut':
        assert all(value is None for value in [*strength[37:44], strength[50]])
    else:
        assert status == 'OK' and .99 <= max(checked[key] for key in ('concrete', 'hoop', 'longitudinal')) <= 1.
        np.testing.assert_allclose(strength[37], max(fields[:, 1]), atol=1.e-10, rtol=0.)
    print(f'{name}. {status}, первый новый шаг λ = {fields[48, 1]:.9f}, подтверждено полей {len(fields)}.')
    return fields


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], BASE['ARCHIVE'], ALTERNATIVE):
            NATIVE['load_runs'](root, archive)
        ref = root / 'HollowReference'
        HOLLOW['BASE']['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / HOLLOW['BASE']['PILOT']
        arc = group['ARC']
        width, span = compare_entrances(group, arc['original_history'](initial, ref, 48), pilot)
        norm = verify_independent_middle(group, arc['original_history'](initial, ref, 48), width, span)
        adjacent = verify_adjacent_trial(arc, arc['original_history'](initial, ref, 48), pilot, ADJACENT, width, span)
        for name in (NARROW, EXACT):
            fields = verify_adjacent_trial(arc, arc['original_history'](initial, ref, 48), pilot, name, width, span,
                                           fixed_phase_norm=norm)
            assert fields.tobytes() == adjacent.tobytes()
        verify_replayed_stages(arc['original_history'](initial, ref, 48), pilot, width, span, norm)
        replayed = verify_limited_growth(arc, arc['original_history'](initial, ref, 48), pilot, REPLAY_GROWTH,
                                         norm, 115, True)
        cold = verify_limited_growth(arc, arc['original_history'](initial, ref, 48), pilot, COLD_GROWTH, norm, 240, False)
        common = min(len(replayed), len(cold))
        assert replayed[:common].tobytes() == cold[:common].tobytes()


if __name__ == '__main__':
    main()
