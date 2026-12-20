"""ДЛЯ ТЕСТОВ. Сверяет равновесия и предельные усилия при перестановке ширин ASD."""

import json
from pathlib import Path
import re
from runpy import run_path
from shutil import copyfile
from struct import unpack_from
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


HOLLOW = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowRecentWidth.py')))
PREPARE, NATIVE, GUIDE = (HOLLOW[key] for key in ('PREPARE', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardRecentWidthRegression20261220.zip')


def verify_history(arc, root, name, mask, geometry='Rectangle', operators=None, search_seconds=240, *, refined_drop=False):
    """Воспроизводит материал и равновесие каждого принятого поля на исходных операторах."""
    case = root / 'Runs' / name
    reference = root / 'Reference' / (str(mask) if search_seconds == 240 else f'{mask}-peak')
    sample = root / 'Replay' / name
    sample.mkdir(parents=True)
    copyfile(reference / 'InputToResults.json', sample / 'InputToResults.json')
    copyfile(case / 'TestAcceptedBranch.bin', sample / 'TestAcceptedBranch.bin')
    raw, section, law, dense, offset, direction, states = arc['PAIR']['VECTOR']['prepare'](
        sample, operators if operators is not None else reference)
    assert raw['geometryFixture'] == geometry and raw['mask'] == mask and raw['full'] == (search_seconds == 240)
    assert raw['integrationMode'] == 'User' and raw['actualForcePointCount'] == 100
    assert raw['compressionLimit'] == .0035 and raw['steelLimits'] == [.025] * 4
    has_design = np.any(np.all(states[:, :2] == 1., axis=1))
    assert has_design
    drop_field = case / 'TestRefinedDropField.bin'
    witness = None
    if drop_field.is_file():
        data = drop_field.read_bytes()
        index, support, reached, error, load, support_error = unpack_from('<2i4d', data)
        corrected = np.frombuffer(data, dtype='<f8', offset=40)
        witness = (index, support, reached, error, load, support_error)
        assert refined_drop and search_seconds == 120 and corrected.shape == states[0, 2:].shape
        assert 1 <= support < index <= len(states) and index >= 3 and load == states[support - 1, 1]
        assert 0. < reached < states[index - 2, 1] and error >= 0. and support_error >= 0.
        assert reached + error <= .95 * (load - support_error)
        previous, prior, original = [law.coordinates(row[2:]) for row in states[index-3:index]]
        incoming, movement = prior - previous, law.coordinates(corrected) - prior
        incoming_length, movement_length = law.norm(incoming), law.norm(movement)
        assert 0. < movement_length <= 2. * law.norm(original - prior) and incoming_length > 0.
        cosine = (law.norm(incoming + movement)**2 - incoming_length**2 - movement_length**2) / (
            2. * incoming_length * movement_length)
        assert cosine >= .5 - 1.e-10
    greatest_error = 0.
    for step, row in enumerate(states, 1):
        fraction, factor = row[:2]
        field = row[2:]
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, fraction * offset + factor * direction)
        assert checked['accepted'], (name, factor, checked)
        greatest_error = max(greatest_error, *checked['equilibrium'].values())
        if witness is not None and step == index:
            assert fraction == 1.
            check_drop = arc['CHECK']['verify_trial'](section, law, dense, corrected, offset + reached * direction)
            assert check_drop['accepted'], (name, reached, check_drop)
        arc['CHECK']['take'](section, law, dense, field)

    readback = GUIDE['read'](case / 'NativeRun.json')
    assert readback['ReadOnly'] and readback['CurrentSolverSources'] and readback['SearchSeconds'] == search_seconds
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'фактически силовых точек 100' in report
    strength = readback.get('Strength')
    maximum = float(max(states[:, 1]))
    reported_status = re.search(r'Итоговый статус: (OK|TimeOut|NumFail)\b', report)
    assert reported_status, name
    status = reported_status[1]
    if strength is None:
        assert readback['ExcelReadbackError'] in ('StrengthSummaryUnavailable', '0x80010100')
        assert 'Пакетный расчет завершен.' in report
        reported = re.search(r'максимум lambda ([\d.E+-]+), общий счётчик', report)
        assert reported
        np.testing.assert_allclose(float(reported[1]), maximum, atol=1.e-10, rtol=0.)
    else:
        assert strength[29] == 'OK' and strength[51] == status
    if status == 'OK':
        comment = report if strength is None else strength[1]
        if refined_drop:
            assert search_seconds == 120 and 'спадом lambda на 5%' in report
            measured = re.search(r'Уточнено правое плечо lambda ([\d.E+-]+) с погрешностью ([\d.E+-]+)\. '
                                 r'Нижняя опора (\d+) даёт границу ([\d.E+-]+)\.', report)
            assert measured
            right, radius, support_point, left = (float(value) for value in measured.groups())
            assert 0. < right + radius <= .95 * left <= .95 * maximum
            if witness is not None:
                np.testing.assert_allclose([right, radius, support_point, left],
                                           [reached, error, support, load - support_error], atol=1.e-10, rtol=0.)
        else:
            assert 'Пик ветви; предел деформации бетона при сжатии.' in comment
            assert .99 <= checked['concrete'] <= 1.
            assert checked['concrete'] >= max(checked['hoop'], checked['longitudinal'])
        if strength is not None:
            np.testing.assert_allclose(strength[37], maximum, atol=1.e-10, rtol=0.)
            loads = [force * maximum if mask & (1 << component) else force
                     for component, force in enumerate(raw['loadsAtPoint'])]
            np.testing.assert_allclose(strength[38:44], loads, atol=1.e-8, rtol=0.)
    elif strength is not None:
        assert status in ('TimeOut', 'NumFail')
        assert all(value is None for value in [*strength[37:44], strength[50]])
    print(f'{name}. {status}, полей {len(states)}, максимум λ = {maximum:.9f}, '
          f'наибольшее использование допуска равновесия {greatest_error:.6f}.', flush=True)
    return states, status, checked, law


def verify_geometry_controls(arc, root):
    """Сверяет опыт с порядком ширин на круге и клиновидном сечении со штатным порядком."""
    geometry_signature = run_path(str(Path(__file__).with_name('Test-CoupledRectangleSingles.py')))['test_geometry']
    for geometry, mask, count, peak, terminal, compression, fast_status, fast_count in (
            ('Circle', 49, 60, 178.18104866903462, 178.18104866903462, .993513021150911, 'OK', 60),
            ('PointedSection', 59, 71, 85.82485203972577, 83.0931929317257, .996551926808489, 'TimeOut', 43)):
        operators = root / f'Singles/{geometry}/full/Tplus'
        original_geometry = GUIDE['read'](root / f'Reference/{mask}/GeometryReadback.json')
        assert geometry_signature(original_geometry) == geometry_signature(GUIDE['read'](operators / 'GeometryReadback.json'))
        stock, status, checked, _ = verify_history(arc, root, geometry + 'Stock', mask, geometry, operators)
        assert status == 'OK' and len(stock) == count
        np.testing.assert_allclose([max(stock[:, 1]), stock[-1, 1], checked['concrete']],
                                   [peak, terminal, compression], atol=1.e-10, rtol=0.)
        trial, status, _, _ = verify_history(arc, root, geometry + 'Retained', mask, geometry, operators)
        assert status == 'OK'
        np.testing.assert_array_equal(stock, trial)
        fast, status, _, _ = verify_history(arc, root, geometry + 'FastStock', mask, geometry, operators, 120)
        assert status == fast_status and len(fast) == fast_count
        np.testing.assert_array_equal(fast, stock[:fast_count])

        case = root / 'Runs' / (geometry + 'Retained')
        assert not (case / 'TestColdWindowHandoff.csv').exists()
        assert not (case / 'TestStockSpeculativeDrop.tsv').exists()
        order = case / 'TestStockPhaseOrder.tsv'
        if geometry == 'Circle':
            assert not order.exists()
        else:
            row, = np.loadtxt(order, delimiter='\t', ndmin=2)
            assert row[0] == 39. and row[4] == 1.
            original = root / 'Runs/PointedSectionStock/TestFieldCorrection.tsv'
            stock_calls = np.loadtxt(original, delimiter='\t', ndmin=2)
            trial_calls = np.loadtxt(case / 'TestFieldCorrection.tsv', delimiter='\t', ndmin=2)
            stock_step = stock_calls[stock_calls[:, 0] == row[0], :7]
            trial_step = trial_calls[trial_calls[:, 0] == row[0], :7]
            assert len(stock_step) == 5 and len(trial_step) == 8
            np.testing.assert_array_equal(trial_step[:3], stock_step[1:4])
            np.testing.assert_array_equal(trial_step[3:], stock_step)
            calls = []
            for run in (original.parent, case):
                profile, = re.findall(r'^40\t.*matrix_calls=(\d+);.*residual_calls=(\d+);',
                                      (run / 'TestStockCounters.tsv').read_text(encoding='ascii'), re.MULTILINE)
                calls.append(np.array(profile, dtype=int))
            np.testing.assert_array_equal(calls[1] - calls[0], [39, 133])


def slope_ratios(law, states, index):
    """Вычисляет относительный прирост и относительный наклон по четырём принятым полям."""
    nodes = states[index - 4:index]
    fields = [law.coordinates(row[2:]) for row in nodes]
    distances = np.array([law.norm(second - first) for first, second in zip(fields, fields[1:])])
    increments = np.diff(nodes[:, 1])
    slopes = increments / distances
    return increments[-1] / min(increments[:2]), slopes[-1] / min(slopes[:2])


def verify_hollow_guard(arc, root):
    """Сверяет исходный пик и действие обеих проверок на полом прямоугольнике."""
    for archive in (PREPARE['EXPERIMENT'], HOLLOW['P']['ARCHIVE'], HOLLOW['ARCHIVE']):
        NATIVE['load_runs'](root, archive)
    reference = root / 'HollowReference'
    HOLLOW['BASE']['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', reference, (
        'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
    initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
    pilot = root / HOLLOW['BASE']['PILOT']
    window = HOLLOW['WINDOW']
    state = arc['original_history'](initial, reference, 48)
    label = 'HollowColdWidthMemoryVerifiedSlope20261220'
    fields, rows, status = window['verify_vba_case'](
        arc, state, pilot, label, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'TimeOut' and len(rows) == 30
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 6]],
                               [137.575861186031, .684566570711345], atol=1.e-10, rtol=0.)
    control = pilot / HOLLOW['MEMORY'] / 'Cases/full-34-1/TestAcceptedBranch.bin'
    comparison = window['read_field_trace'](control)
    np.testing.assert_array_equal(fields, comparison[:len(fields)])
    case = pilot / label / 'Cases/full-34-1'
    guarded = np.loadtxt(case / 'TestStockSpeculativeDrop.tsv', delimiter='\t', ndmin=2)
    np.testing.assert_allclose(guarded[0, :3], [43., 97.2975741122403, 96.702753551184],
                               atol=1.e-10, rtol=0.)
    rule = np.loadtxt(case / 'TestColdWindowSlope.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(rule[:, [0, 9]], [[48., 1.]])
    np.testing.assert_allclose(slope_ratios(state[1], fields, 48), rule[0, 7:9], atol=1.e-10, rtol=0.)
    print(f'Полый прямоугольник с обеими проверками. {status}, последнее использование '
          f'материала {rows[-1, 6]:.6%}.', flush=True)

    label = 'HollowColdRetainedDrop20261220'
    state = arc['original_history'](initial, reference, 48)
    resumed, rows, status = window['verify_vba_case'](
        arc, state, pilot, label, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'OK' and len(resumed) == 89
    np.testing.assert_array_equal(resumed, comparison)
    case = pilot / label / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['RetainVerifiedStockDrop']
    restored = np.loadtxt(case / 'TestStockRestoredDrop.tsv', delimiter='\t', ndmin=2)
    np.testing.assert_array_equal(restored[:, [0, 1, 3]], [[43., 2., -1.]])
    np.testing.assert_allclose(restored[0, 2], resumed[43, 1], atol=1.e-10, rtol=0.)
    np.testing.assert_allclose([max(resumed[:, 1]), resumed[-1, 1], rows[-1, 6]],
                               [137.575861186031, 129.991012536085, .993896601699657], atol=1.e-10, rtol=0.)
    print(f'Полый прямоугольник с повторной приёмкой. {status}, последнее использование '
          f'материала {rows[-1, 6]:.6%}.', flush=True)

    for variant, expected_status, count, matrices, residuals in (
            ('Retained', 'OK', 89, 292, 762),
            ('Ordered', 'TimeOut', 77, 372, 1088),
            ('ReturnEnabled', 'TimeOut', 85, 292, 762),
            ('ReturnRepeat', 'TimeOut', 85, 292, 762)):
        label = f'HollowColdCurrentWindow{variant}20261220'
        case = pilot / label / 'Cases/full-34-1'
        passport = GUIDE['read'](case / 'NativeRun.json')
        assert passport['CurrentSolverSources'] and passport['CurrentColdPhaseCore']
        assert passport['RetainVerifiedStockDrop'] == (variant != 'Ordered')
        if variant.startswith('Return'):
            assert passport['ReturnToStockOnWindowFailure'] and passport['RejectWindowCandidateAfter'] == -1
            assert not (case / 'TestWindowStockReturn.csv').exists()
        state = arc['original_history'](initial, reference, 48)
        fields, rows, status = window['verify_vba_case'](
            arc, state, pilot, label, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
        assert status == expected_status and len(fields) == count
        np.testing.assert_array_equal(fields, comparison[:count])
        HOLLOW['verify_stock_work'](case, matrices=matrices, residuals=residuals)
        handoff, = np.loadtxt(case / 'TestColdWindowHandoff.csv', delimiter=',', ndmin=2)
        assert handoff[0] == 48.
        np.testing.assert_allclose(handoff[1], fields[47, 1], atol=1.e-10, rtol=0.)
        rule, = np.loadtxt(case / 'TestColdWindowSlope.csv', delimiter=',', ndmin=2)
        assert rule[0] == 48. and rule[9] == 1.
        np.testing.assert_allclose(slope_ratios(state[1], fields, 48), rule[7:9], atol=1.e-10, rtol=0.)
        assert np.all(rule[7:9] <= .125)
        assert rows[0, 5] > fields[47, 1]
        if variant.startswith('Return'):
            baseline = pilot / 'HollowColdCurrentWindowRetained20261220' / 'Cases/full-34-1'
            trials = []
            details = []
            for sample in (baseline, case):
                phase_log = np.loadtxt(sample / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
                trials.append(np.delete(phase_log[phase_log[:, 0] < count], 11, axis=1))
                lines = (sample / 'TestWindowPhaseMethod.tsv').read_bytes().splitlines()
                details.append([line for line in lines if int(line.split(b'\t', 1)[0]) < count])
            np.testing.assert_array_equal(*trials)
            assert details[0] == details[1]

    for variant, accepted in (('Initial', 0), ('Partial', 1)):
        case = pilot / f'HollowColdCurrentWindowRollback{variant}20261220' / 'Cases/full-34-1'
        passport = GUIDE['read'](case / 'NativeRun.json')
        assert passport['ReadOnly'] and passport['CurrentColdPhaseCore'] and passport['ReturnToStockOnWindowFailure']
        assert passport['RejectWindowCandidateAfter'] == accepted
        fields = window['read_field_trace'](case / 'TestAcceptedBranch.bin')
        report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
        assert 'Итоговый статус: TimeOut' in report
        if 'Strength' in passport:
            strength = passport['Strength']
            assert strength[51] == 'TimeOut' and all(value is None for value in [*strength[37:44], strength[50]])
        prefix = 48 + accepted
        np.testing.assert_array_equal(fields[:prefix], comparison[:prefix])
        rejected = np.loadtxt(case / 'TestWindowRejectedCandidate.csv', delimiter=',', ndmin=2)[0]
        returned = np.loadtxt(case / 'TestWindowStockReturn.csv', delimiter=',', ndmin=2)[0]
        assert rejected[0] == prefix and returned[0] == 48. and returned[1] == prefix
        assert rejected[1] == returned[3] and rejected[6] <= returned[4]
        np.testing.assert_allclose([returned[2], rejected[2], rejected[3]],
                                   [fields[prefix-1, 1], fields[prefix-1, 1], comparison[prefix, 1]],
                                   atol=1.e-10, rtol=0.)
        assert 0. <= rejected[4] <= 1. and 0. <= rejected[5] <= 1.
        stock = np.loadtxt(case / 'TestFieldSteps.tsv', delimiter='\t', ndmin=2)
        next_step, = stock[stock[:, 0] == prefix]
        assert next_step[1] == prefix+1 and next_step[4] != 0. and next_step[5] >= returned[4]
        np.testing.assert_allclose(next_step[2:4], fields[prefix-1:prefix+1, 1], atol=1.e-10, rtol=0.)
        assert not np.array_equal(fields[prefix], comparison[prefix])
        state = arc['original_history'](initial, reference, 48)
        window['take_fields'](arc, state, fields)
        print(f'{variant}. Откат пробы от поля {prefix}, сохранена ревизия {int(returned[3])}, '
              f'штатный шаг принял λ = {next_step[3]:.9f}. Независимо проверено полей: {len(fields)}.', flush=True)
    verify_hollow_arc_order(arc, initial, reference, pilot, comparison)


def verify_hollow_arc_order(arc, initial, reference, pilot, comparison):
    """Сверяет выборочный порядок поправок и изменение ветви при ограничении прогноза."""
    window = HOLLOW['WINDOW']
    label = 'HollowColdCurrentWindowBoundedSeed20261220'
    case = pilot / label / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['CurrentColdPhaseCore'] and passport['ReturnToStockOnWindowFailure']
    assert passport['BoundDefectExtrapolation']
    state = arc['original_history'](initial, reference, 48)
    fields, rows, status = window['verify_vba_case'](
        arc, state, pilot, label, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'TimeOut' and len(fields) == 94
    np.testing.assert_array_equal(fields[:48], comparison[:48])
    np.testing.assert_allclose([fields[48, 1], max(fields[:, 1]), rows[-1, 6]],
                               [119.720895486404, 135.022759478788, .734008894450149], atol=1.e-10, rtol=0.)
    extrapolations = np.loadtxt(case / 'TestDefectExtrapolation.csv', delimiter=',', ndmin=2)
    reached, target, previous_norm, original_norm, upper, predicted = extrapolations.T
    assert len(extrapolations) == 23 and np.all(target > reached)
    assert np.all(predicted >= upper - 1.e-10) and np.count_nonzero(predicted > upper + 1.e-10) == 22
    np.testing.assert_allclose(upper, previous_norm + (target - reached) * original_norm, atol=1.e-10, rtol=0.)

    for variant, core_projection, core_window in (
            ('AdaptiveOrder', False, False), ('CoreProjection', True, False),
            ('CoreGeometryVerified', True, True), ('CoreBasis', True, True),
            ('CoreCorrector', True, True), ('NativeEntry', True, True),
            ('CoreContinuation', True, True)):
        state = arc['original_history'](initial, reference, 48)
        verify_adaptive_window(arc, state, pilot, comparison, variant, core_projection, core_window)

    verify_hollow_stock_start(arc, initial, reference, pilot)
    verify_hollow_normalized_start(arc, initial, reference, pilot, comparison)
    verify_hollow_angle_start(arc, initial, reference, pilot, comparison, 'CoreAngleStart', 'TimeOut', 88)
    verify_hollow_angle_start(arc, initial, reference, pilot, comparison, 'CoreAngleCache', 'OK', 89)
    verify_hollow_angle_start(arc, initial, reference, pilot, comparison, 'CoreAngleOutput', 'OK', 89)
    verify_hollow_angle_start(arc, initial, reference, pilot, comparison, 'CoreResultantGate', 'TimeOut', 87)
    verify_hollow_angle_start(arc, initial, reference, pilot, comparison, 'CoreNativeWidth', 'OK', 89)
    verify_hollow_angle_start(arc, initial, reference, pilot, comparison, 'CoreIntegratedMaterial', 'OK', 89)
    verify_hollow_angle_start(arc, initial, reference, pilot, comparison, 'CoreAdaptivePhaseWidth', 'OK', 89)
    verify_hollow_angle_start(arc, initial, reference, pilot, comparison, 'CoreAdaptivePhaseWidthRepeat', 'OK', 89)
    original = pilot / 'HollowColdCurrentWindowRetained20261220' / 'Cases/full-34-1/TestWindowPhaseMethod.tsv'
    trace = original.read_text(encoding='cp1251')
    assert re.findall(r'^(?:49|65)\t[^\r\n]*?геометрией дуги; проб (\d+);', trace, re.MULTILINE) == ['178', '180']


def verify_adaptive_window(arc, state, pilot, comparison, variant, core_projection, core_window):
    """Пересчитывает одинаковую ветвь после переноса частей корректора в ядро."""
    label = f'HollowColdCurrentWindow{variant}20261220'
    case = pilot / label / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['CurrentColdPhaseCore'] and passport['ReturnToStockOnWindowFailure']
    assert passport['AdaptiveArcOrder'] and not passport['InterleaveArc']
    assert (passport.get('LoadMinimaxProjectionCheck') == 'OK') == core_projection
    assert passport.get('CorePhaseWindow', False) == core_window
    native_continuation = variant == 'CoreContinuation'
    assert passport.get('CoreWindowContinuation', False) == native_continuation
    if variant in ('CoreBasis', 'CoreCorrector', 'NativeEntry', 'CoreContinuation'):
        assert passport['WindowMinimaxBasisCheck'] == 'OK'
    if variant in ('CoreCorrector', 'NativeEntry', 'CoreContinuation'):
        assert passport['CoreWindowCorrection']
    if variant == 'NativeEntry':
        assert passport['NativeWindowEntry'] and 'Strength' in passport
    if native_continuation:
        assert passport['NativeWindowEntry'] and not passport['KeepStockPostTargetOrder']
        handoff = np.loadtxt(case / 'TestColdWindowHandoff.csv', delimiter=',', ndmin=2)
        assert handoff.shape == (1, 7) and handoff[0, 0] == 48.
        np.testing.assert_allclose(handoff[0, 1:5], [comparison[47, 1], *np.diff(comparison[44:48, 1])[::-1]],
                                   atol=1.e-10, rtol=0.)
    if variant == 'CoreBasis':
        basis = np.loadtxt(case / 'TestArcBasisReuse.csv', delimiter=',', ndmin=2)
        assert len(basis) == 485 and np.sum(basis[:, 2]) == 107 and np.sum(basis[:, 3]) == 473
    fields, _, status = HOLLOW['WINDOW']['verify_vba_case'](
        arc, state, pilot, label, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'OK'
    np.testing.assert_array_equal(fields, comparison)
    decisions = np.loadtxt(case / 'TestAdaptiveArcOrder.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(decisions[:, [0, 1, 4, 6, 7]], [
        [49., 0., 13., 1., 1.], [51., 0., 13., 0., 0.],
        [65., 0., 13., 0., 1.], [67., 0., 13., 0., 0.],
    ])
    computed_order = (decisions[:, 6] == 1.) | (decisions[:, 5] > 4.*decisions[:, 3])
    np.testing.assert_array_equal(computed_order, decisions[:, 7] == 1.)
    phases = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    for decision in decisions:
        probes = phases[(phases[:, 0] == decision[0]) & (phases[:, 2] == decision[1])]
        expected = 1. if decision[7] else 4.
        expected_probes = [[expected, 1.]] if native_continuation else [[3., 0.], [expected, 1.]]
        np.testing.assert_array_equal(probes[:, [1, 3]], expected_probes)


def verify_hollow_stock_start(arc, initial, reference, pilot):
    """Восстанавливает все опубликованные равновесия контрольного запуска со штатным стартом."""
    case = pilot / 'HollowColdCurrentWindowCoreStockDirect20261220' / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['SearchSeconds'] == 240
    assert passport['CoreWindowContinuation'] and passport['KeepStockPostTargetOrder']
    assert not passport['PreferRecentStockWidth'] and not passport['ReuseStockResidual']
    assert not (case / 'TestColdWindowHandoff.csv').exists()
    strength = passport['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut' and strength[37] is None
    report_bytes = (case / 'RC_Section_NDM_execution_report.txt').read_bytes()
    report = report_bytes.decode('utf-16' if report_bytes.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig')
    assert 'Первая попытка: NumFail' in report and 'Достигнуто λ = 97.297574.' in report
    assert 'максимум lambda 31.7473891971932' in report

    raw, section, law, dense, offset, direction, _ = arc['PAIR']['VECTOR']['prepare'](initial, reference)
    assert raw['mask'] == 34 and raw['geometryFixture'] == 'HollowRectangle'
    states = HOLLOW['WINDOW']['read_field_trace'](case / 'TestAcceptedBranch.bin')
    assert len(states) == 43
    np.testing.assert_allclose([max(states[:, 1]), states[-1, 1]], [97.2975741122403] * 2, atol=1.e-10, rtol=0.)
    for row in states:
        fraction, factor = row[:2]
        field = row[2:]
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, fraction * offset + factor * direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        arc['CHECK']['take'](section, law, dense, field)
    print(f'Штатный начальный шаг. TimeOut, проверено {len(states)} полей, максимум λ = {max(states[:, 1]):.9f}.')


def verify_hollow_normalized_start(arc, initial, reference, pilot, comparison):
    """Проверяет изолированное воздействие начального шага на выбор ветви полого сечения."""
    label = 'HollowColdCurrentWindowCoreNormalizedOnly20261220'
    case = pilot / label / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['NormalizeCorePostTargetStart'] and passport['CoreWindowContinuation']
    assert not passport['PreferRecentStockWidth'] and not passport['ReuseStockResidual']
    state = arc['original_history'](initial, reference, 48)
    fields, rows, status = HOLLOW['WINDOW']['verify_vba_case'](
        arc, state, pilot, label, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'TimeOut' and len(fields) == 80
    np.testing.assert_array_equal(fields[:68], comparison[:68])
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 6]], [137.575861186031, .743288647034766],
                               atol=1.e-10, rtol=0.)
    section, _, _, offset, direction, _, _ = state
    incoming, outgoing = (offset + direction) / section.scale, direction / section.scale
    cosine = incoming @ outgoing / (np.linalg.norm(incoming) * np.linalg.norm(outgoing))
    np.testing.assert_allclose(cosine, .159968454, atol=1.e-9, rtol=0.)


def verify_hollow_angle_start(arc, initial, reference, pilot, comparison, variant, expected_status, count):
    """Подтверждает направление, принятое поле и достигнутый статус при автоматическом выборе стартового шага."""
    label = f'HollowColdCurrentWindow{variant}20261220'
    case = pilot / label / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    adaptive_width = variant in ('CoreAdaptivePhaseWidth', 'CoreAdaptivePhaseWidthRepeat')
    assert passport['KeepStockPostTargetOrder'] and not passport['NormalizeCorePostTargetStart']
    assert not passport['ReuseStockResidual']
    assert passport['PreferRecentStockWidth'] == (variant == 'CoreNativeWidth')
    raw_report = (case / 'RC_Section_NDM_execution_report.txt').read_bytes()
    report = raw_report.decode('utf-16' if raw_report.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig')
    start = re.search(r'Косинус поворота нагрузки при lambda = 1: ([\d.E+-]+)\. '
                      r'Нормированный начальный силовой интервал: ([\d.E+-]+)\.', report)
    assert start is not None
    state = arc['original_history'](initial, reference, 48)
    section, _, _, offset, direction, _, _ = state
    incoming, outgoing = (offset + direction) / section.scale, direction / section.scale
    cosine = incoming @ outgoing / (np.linalg.norm(incoming) * np.linalg.norm(outgoing))
    np.testing.assert_allclose([float(start[1]), float(start[2])], [cosine, .1], atol=1.e-12, rtol=0.)
    fields, rows, status = HOLLOW['WINDOW']['verify_vba_case'](
        arc, state, pilot, label, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == expected_status and len(fields) == count
    assert fields[11, 1] == 1. and fields[12, 1] == 1.025
    np.testing.assert_array_equal(fields, comparison[:len(fields)])
    if variant == 'CoreAngleStart':
        np.testing.assert_allclose(rows[-1, 6], .965646516304314, atol=1.e-10, rtol=0.)
    if variant == 'CoreAngleCache':
        assert 'Время истекло при подготовке полей подтверждённой точки.' in report
        np.testing.assert_allclose(rows[-1, 6], .993896601699657, atol=1.e-10, rtol=0.)
    if variant in ('CoreAngleOutput', 'CoreIntegratedMaterial') or adaptive_width:
        assert 'Точных восстановлений материального префикса: 1/1' in report
        assert 'Время истекло при подготовке полей подтверждённой точки.' not in report
        assert passport['CapacityFieldElements'] == passport['StrengthFieldElements']
        assert len(set(passport['CapacityFieldElements'])) == len(passport['CapacityFieldElements']) == 244
        duration = re.search(r'Расчётное время связанного сочетания: ([\d.]+) с из 240', report)
        assert duration is not None and float(duration[1]) < 240.
    if variant == 'CoreIntegratedMaterial' or adaptive_width:
        assert passport['MaterialOrderReferenceRevision'] is None and not passport['RequireMeasuredMaterialStepScale']
        assert 'Отклонено по шести усилиям без повторной сборки 149.' in report
        np.testing.assert_allclose(rows[-1, 6], .993896601699657, atol=1.e-10, rtol=0.)
    if adaptive_width:
        assert passport['CoreWindowContinuation'] and passport['WidthOrderReferenceRevision'] is None
        assert not passport['RetainVerifiedStockDrop']
        diagnostic = pilot / 'HollowColdCurrentWindowCoreIntegratedWidth20261220' / 'Cases/full-34-1'
        expected = HOLLOW['WINDOW']['read_field_trace'](diagnostic / 'TestAcceptedBranch.bin')
        assert fields.tobytes() == expected.tobytes()
        integrated = pilot / 'HollowColdCurrentWindowCoreIntegratedMaterial20261220' / 'Cases/full-34-1'
        old = GUIDE['read'](integrated / 'NativeRun.json')
        assert passport['SourceSHA256'] == old['SourceSHA256']
        np.testing.assert_array_equal(passport['Strength'][37:44], old['Strength'][37:44])
    if variant == 'CoreResultantGate':
        assert 'Отклонено по шести усилиям без повторной сборки 146.' in report
        assert not passport['CapacityFieldElements'] and len(passport['StrengthFieldElements']) == 244
        np.testing.assert_allclose(rows[-1, 6], .936739736625966, atol=1.e-10, rtol=0.)
    if variant == 'CoreNativeWidth':
        assert passport['RecentWidthRejectionLookback'] == 2 and passport['RetainVerifiedStockDrop']
        assert fields.tobytes() == comparison.tobytes()
        assert 'Отклонено по шести усилиям без повторной сборки 149.' in report
        assert passport['CapacityFieldElements'] == passport['StrengthFieldElements']
        assert len(set(passport['CapacityFieldElements'])) == len(passport['CapacityFieldElements']) == 244
        measures = np.loadtxt(case / 'TestStockPhaseOrder.tsv', ndmin=2)
        np.testing.assert_array_equal(measures[:, 0], [42., 43., 45., 46., 47.])
        retained = np.loadtxt(case / 'TestStockRestoredDrop.tsv', ndmin=2)
        np.testing.assert_array_equal(retained[:, [0, -2]], [[43., -1.]])
        duration = re.search(r'Расчётное время связанного сочетания: ([\d.]+) с из 240', report)
        assert duration is not None and float(duration[1]) < 230.


def verify_rectangle_angle_control(arc, root):
    """Сверяет нисходящую ветвь сплошного сечения и восстановление прежнего предела вторым стартом."""
    name = 'CoreAngleControlRectangle44_20261220'
    states, status, _, _ = verify_history(arc, root, name, 44)
    assert status == 'NumFail' and len(states) == 55 and states[-1, 1] == 0.
    np.testing.assert_allclose(max(states[:, 1]), 20.7926330117233, atol=1.e-10, rtol=0.)
    before = GUIDE['read'](root / 'Runs/MixedStock/NativeRun.json')
    current = GUIDE['read'](root / 'Runs' / name / 'NativeRun.json')
    assert current['SourceSHA256'] == before['SourceSHA256'] and not current['NormalizeCorePostTargetStart']
    retry = 'CoreAngleFallbackRectangle44_20261220'
    fields, status, material, _ = verify_history(arc, root, retry, 44)
    case = root / 'Runs' / retry
    reread = GUIDE['read'](case / 'NativeRun.json')
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert reread['SourceSHA256'] == before['SourceSHA256']
    assert status == 'OK' and len(fields) == 59
    np.testing.assert_array_equal(fields, HOLLOW['WINDOW']['read_field_trace'](root / 'Runs/MixedStock/TestAcceptedBranch.bin'))
    np.testing.assert_allclose(material['concrete'], .995000843956165, atol=1.e-10, rtol=0.)
    assert 'Первая попытка: Достигнуто λ = 0 при постоянной нагрузке' in report
    assert 'Повтор ASD по исходной пропорциональной истории до единицы, далее силовое продолжение' in report

    reordered = 'CoreNativeWidthRectangle44_20261220'
    fields, status, material, _ = verify_history(arc, root, reordered, 44)
    case = root / 'Runs' / reordered
    reread = GUIDE['read'](case / 'NativeRun.json')
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert reread['SourceSHA256'] == before['SourceSHA256']
    assert reread['PreferRecentStockWidth'] and reread['RetainVerifiedStockDrop']
    assert status == 'OK' and len(fields) == 70
    np.testing.assert_allclose([max(fields[:, 1]), material['concrete']],
                               [25.06902350270528, .9949996969831776], atol=1.e-10, rtol=0.)
    assert reread['CapacityFieldElements'] == reread['StrengthFieldElements']
    assert reread['CapacityFieldElements'] == [f'C{i}' for i in range(1, 101)] + [f'R{i}' for i in range(1, 5)]
    fallback = np.loadtxt(case / 'TestStockPhaseFallback.tsv', ndmin=2)
    np.testing.assert_array_equal(fallback[:, 0], [67.])
    assert 'Нормированный начальный силовой интервал' in report
    assert 'Первая попытка:' not in report
    duration = re.search(r'Расчётное время связанного сочетания: ([\d.]+) с из 240', report)
    assert duration and float(duration[1]) < 100.


def verify_current_geometry_control(arc, root, name, geometry, mask, baseline, count, turn_cosine):
    """Сверяет исходящую ветвь на непрямоугольном сечении и опубликованные поля предела."""
    operators = root / 'Singles' / geometry / 'full/Tplus'
    states, status, _, _ = verify_history(arc, root, name, mask, geometry, operators=operators)
    assert status == 'OK'
    expected = HOLLOW['WINDOW']['read_field_trace'](root / 'Runs' / baseline / 'TestAcceptedBranch.bin')
    assert states.shape == expected.shape and states.tobytes() == expected.tobytes()
    case = root / 'Runs' / name
    native = GUIDE['read'](case / 'NativeRun.json')
    assert native['KeepStockPostTargetOrder'] and not native['NormalizeCorePostTargetStart']
    assert native['CapacityFieldElements'] == native['StrengthFieldElements']
    assert len(set(native['CapacityFieldElements'])) == len(native['CapacityFieldElements']) == count
    report_bytes = (case / 'RC_Section_NDM_execution_report.txt').read_bytes()
    report = report_bytes.decode('utf-16' if report_bytes.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig')
    cosine = re.search(r'Косинус поворота нагрузки при lambda = 1: ([\d.E+-]+)\.', report)
    assert cosine and float(cosine[1]) > np.sqrt(.5)
    np.testing.assert_allclose(float(cosine[1]), turn_cosine, atol=1.e-9, rtol=0.)
    assert 'Нормированный начальный силовой интервал' not in report


def verify_pointed_fast_reserve(arc, root):
    """Сверяет опыт повторного использования линеаризации с холодным контрольным поиском."""
    operators = root / 'Singles/PointedSection/full/Tplus'
    complete = HOLLOW['WINDOW']['read_field_trace'](root / 'Runs/PointedSectionStock/TestAcceptedBranch.bin')
    for mode, count in (('Control', 47), ('Reuse', 47), ('Profile', 48)):
        name = f'CorePointed59Peak{mode}20261220'
        states, status, _, _ = verify_history(arc, root, name, 59, 'PointedSection', operators, 120)
        assert status == 'TimeOut' and len(states) == count
        assert states.tobytes() == complete[:len(states)].tobytes()
        case = root / 'Runs' / name
        native = GUIDE['read'](case / 'NativeRun.json')
        assert native['SourceSHA256'] == GUIDE['read'](root / 'Runs/PointedSectionFastStock/NativeRun.json')['SourceSHA256']
        assert native['KeepStockPostTargetOrder'] and native['CoreWindowContinuation']
        assert not native['CapacityFieldElements'] and len(set(native['StrengthFieldElements'])) == 326
        if mode == 'Reuse':
            assert native['ReserveLinearization'] == 'Reuse'
            calls = np.loadtxt(case / 'TestReserveLinearization.tsv', ndmin=2)
            np.testing.assert_array_equal(calls[:, :6], [[60, 75, 10, 2, 4, 0]])
        else:
            assert not (case / 'TestReserveLinearization.tsv').exists()
        if mode == 'Profile':
            steps = np.loadtxt(case / 'TestFieldSteps.tsv', ndmin=2)
            interval = steps[(steps[:, 0] >= 39.) & (steps[:, 1] <= 43.)]
            np.testing.assert_array_equal(interval[:, 1], [40., 41., 42., 43.])
            np.testing.assert_array_equal(interval[:, 4], [-1.] * 4)
            counters = (case / 'TestStockCounters.tsv').read_text(encoding='ascii')
            first, last = re.findall(r'^(?:39|43)\t.*matrix_calls=(\d+);.*residual_calls=(\d+);',
                                     counters, re.MULTILINE)
            np.testing.assert_array_equal(np.array(last, dtype=int) - np.array(first, dtype=int), [412, 1414])
            assert states[-1, 1] < .95 * max(states[:, 1])
            report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
            assert re.search(r'Неопределённости равновесий [\d.]+ и 51\.525184', report)


def verify_pointed_closer_material(arc, root):
    """Проверяет равновесия и отсутствие дорогой широкой пробы в том же физическом переходе."""
    name = 'CorePointed59PeakCloserMaterial20261220'
    operators = root / 'Singles/PointedSection/full/Tplus'
    states, status, _, _ = verify_history(arc, root, name, 59, 'PointedSection', operators, 120)
    assert status == 'TimeOut' and len(states) == 51
    case = root / 'Runs' / name
    profile = root / 'Runs/CorePointed59PeakProfile20261220'
    native = GUIDE['read'](case / 'NativeRun.json')
    assert native['PreferCloserMaterialOnContraction']
    assert native['SourceSHA256'] == GUIDE['read'](profile / 'NativeRun.json')['SourceSHA256']
    complete = HOLLOW['WINDOW']['read_field_trace'](root / 'Runs/PointedSectionStock/TestAcceptedBranch.bin')
    assert states.tobytes() == complete[:len(states)].tobytes()
    stock, closer = [np.loadtxt(run / 'TestFieldCorrection.tsv', ndmin=2) for run in (profile, case)]
    stock, closer = [rows[rows[:, 0] == 40.] for rows in (stock, closer)]
    assert len(stock) == 7 and len(closer) == 6 and stock[5, 6] == 0.
    np.testing.assert_array_equal(stock[[0, 1, 2, 3, 4, 6], :7], closer[:, :7])
    for run, counts in ((profile, [159, 526]), (case, [89, 321])):
        counters = (run / 'TestStockCounters.tsv').read_text(encoding='ascii')
        first, last = re.findall(r'^(?:40|41)\t.*matrix_calls=(\d+);.*residual_calls=(\d+);', counters, re.MULTILINE)
        np.testing.assert_array_equal(np.array(last, dtype=int) - np.array(first, dtype=int), counts)


def verify_pointed_early_material(arc, root):
    """Сверяет продвижение без двух широких проб после замедления на растущей ветви."""
    name = 'CorePointed59PeakEarlyMaterial20261220'
    operators = root / 'Singles/PointedSection/full/Tplus'
    states, status, _, _ = verify_history(arc, root, name, 59, 'PointedSection', operators, 120)
    assert status == 'TimeOut' and len(states) == 52
    case = root / 'Runs' / name
    profile = root / 'Runs/CorePointed59PeakProfile20261220'
    native = GUIDE['read'](case / 'NativeRun.json')
    assert native['PreferCloserMaterialOnContraction'] and native['AdvanceNearbyMaterialOnSlowdown']
    assert native['SourceSHA256'] == GUIDE['read'](profile / 'NativeRun.json')['SourceSHA256']
    complete = HOLLOW['WINDOW']['read_field_trace'](root / 'Runs/PointedSectionStock/TestAcceptedBranch.bin')
    assert states.tobytes() == complete[:len(states)].tobytes()
    stock, early = [np.loadtxt(run / 'TestFieldCorrection.tsv', ndmin=2) for run in (profile, case)]
    for index, count in ((39, 5), (40, 7)):
        longer, shorter = [rows[rows[:, 0] == index] for rows in (stock, early)]
        assert len(longer) == count and len(shorter) == 3
        assert np.all(longer[2:-1, 6] == 0.)
        np.testing.assert_array_equal(longer[[0, 1, -1], :7], shorter[:, :7])


def verify_pointed_turn_material(arc, root):
    """Проверяет завершение в срок, неизменную ветвь и уточнённое правое равновесие."""
    name = 'CorePointed59PeakTurnMaterial20261220'
    operators = root / 'Singles/PointedSection/full/Tplus'
    states, status, _, _ = verify_history(arc, root, name, 59, 'PointedSection', operators, 120, refined_drop=True)
    case = root / 'Runs' / name
    native = GUIDE['read'](case / 'NativeRun.json')
    assert status == 'OK' and len(states) == 52
    assert native['AdvanceNearbyMaterialAtFirstDecline'] and native['CaptureRefinedDropField']
    assert native['CapacityFieldElements'] == native['StrengthFieldElements']
    assert len(set(native['CapacityFieldElements'])) == len(native['CapacityFieldElements']) == 326
    full = root / 'Runs/CoreAngleControlPointed59Native_20261220'
    complete = HOLLOW['WINDOW']['read_field_trace'](full / 'TestAcceptedBranch.bin')
    assert states.tobytes() == complete[:len(states)].tobytes()
    np.testing.assert_array_equal(native['Strength'][37:44], GUIDE['read'](full / 'NativeRun.json')['Strength'][37:44])
    with ZipFile('tests/fixtures/CoupledStandardSlidingContraction20261219.zip') as archive:
        prior = archive.read('PointedSlidingCold20261219/Cases/peak-59-1/TestCondensedAutoDrop.bin')
    current = (case / 'TestRefinedDropField.bin').read_bytes()
    assert current[8:24] == prior[8:24] and current[40:] == prior[24:]
    for label, expected in (('Profile', [439, 1460]), ('TurnMaterial', [290, 931])):
        profile = root / 'Runs' / f'CorePointed59Peak{label}20261220' / 'TestStockCounters.tsv'
        first, last = re.findall(r'^(?:39|44)\t.*matrix_calls=(\d+);.*residual_calls=(\d+);',
                                 profile.read_text(encoding='ascii'), re.MULTILINE)
        np.testing.assert_array_equal(np.array(last, dtype=int) - np.array(first, dtype=int), expected)
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    duration = re.search(r'Расчётное время связанного сочетания: ([\d.]+) с из 120', report)
    assert duration and 0. < float(duration[1]) < 120.

    full_name = 'CorePointed59FullTurnMaterial20261220'
    full_fields, status, material, _ = verify_history(arc, root, full_name, 59, 'PointedSection', operators)
    assert status == 'OK' and full_fields.tobytes() == complete.tobytes()
    np.testing.assert_allclose(material['concrete'], .996551926808489, atol=1.e-10, rtol=0.)
    full_readback = GUIDE['read'](root / 'Runs' / full_name / 'NativeRun.json')
    assert full_readback['AdvanceNearbyMaterialAtFirstDecline']
    assert full_readback['CapacityFieldElements'] == native['CapacityFieldElements']
    np.testing.assert_array_equal(full_readback['Strength'][37:44], native['Strength'][37:44])

    measured_name = 'CorePointed59PeakMeasuredMaterial20261220'
    measured_fields, status, _, _ = verify_history(arc, root, measured_name, 59, 'PointedSection', operators, 120,
                                                   refined_drop=True)
    measured_case = root / 'Runs' / measured_name
    measured = GUIDE['read'](measured_case / 'NativeRun.json')
    assert status == 'OK' and measured_fields.tobytes() == states.tobytes()
    assert measured['RequireMeasuredMaterialStepScale']
    assert measured['CapacityFieldElements'] == native['CapacityFieldElements']
    np.testing.assert_array_equal(measured['Strength'][37:44], native['Strength'][37:44])
    assert (measured_case / 'TestRefinedDropField.bin').read_bytes() == current


def verify_circle_turn_material(arc, root):
    """Сверяет появление и устранение двух лишних проб на круглом сечении."""
    name = 'CoreCircle49PeakTurnMaterial20261220'
    operators = root / 'Singles/Circle/full/Tplus'
    states, status, _, _ = verify_history(arc, root, name, 49, 'Circle', operators, 120)
    assert status == 'OK' and len(states) == 60
    case = root / 'Runs' / name
    profile = root / 'Runs/CircleFastStock'
    assert states.tobytes() == HOLLOW['WINDOW']['read_field_trace'](profile / 'TestAcceptedBranch.bin').tobytes()
    native = GUIDE['read'](case / 'NativeRun.json')
    assert native['SourceSHA256'] == GUIDE['read'](profile / 'NativeRun.json')['SourceSHA256']
    assert native['AdvanceNearbyMaterialAtFirstDecline']
    assert native['CapacityFieldElements'] == native['StrengthFieldElements']
    assert len(set(native['CapacityFieldElements'])) == len(native['CapacityFieldElements']) == 466
    stock, early = [np.loadtxt(run / 'TestFieldCorrection.tsv', ndmin=2) for run in (profile, case)]
    stock, early = [rows[rows[:, 0] == 42.] for rows in (stock, early)]
    assert len(stock) == 5 and len(early) == 7
    assert np.all(early[2:4, 6] == 0.) and np.all(early[2:4, 12] > 0.)
    np.testing.assert_array_equal(stock[:, :7], early[[0, 1, 4, 5, 6], :7])

    measured_name = 'CoreCircle49PeakMeasuredMaterialAfterDisk20261220'
    measured_fields, status, _, _ = verify_history(arc, root, measured_name, 49, 'Circle', operators, 120)
    measured_case = root / 'Runs' / measured_name
    measured = GUIDE['read'](measured_case / 'NativeRun.json')
    assert status == 'OK' and measured_fields.tobytes() == states.tobytes()
    assert measured['RequireMeasuredMaterialStepScale']
    assert measured['CapacityFieldElements'] == native['CapacityFieldElements']
    np.testing.assert_array_equal(measured['Strength'][37:44], native['Strength'][37:44])
    measured_probes = np.loadtxt(measured_case / 'TestFieldCorrection.tsv', ndmin=2)
    np.testing.assert_array_equal(measured_probes[measured_probes[:, 0] == 42., :7], stock[:, :7])


def verify_integrated_material_order(arc, root):
    """Сверяет рабочее продолжение со стендовой проверкой того же правила."""
    cases = (
        ('PointedSection', 59, 'CorePointed59PeakIntegratedMaterial20261220',
         'CorePointed59PeakMeasuredMaterial20261220', 120, True, 326),
        ('PointedSection', 59, 'CorePointed59FullIntegratedMaterial20261220',
         'CorePointed59FullTurnMaterial20261220', 240, False, 326),
        ('Circle', 49, 'CoreCircle49PeakIntegratedMaterial20261220',
         'CoreCircle49PeakMeasuredMaterialAfterDisk20261220', 120, False, 466),
    )
    for geometry, mask, name, reference, budget, refined_drop, element_count in cases:
        operators = root / 'Singles' / geometry / 'full/Tplus'
        states, status, _, _ = verify_history(arc, root, name, mask, geometry, operators, budget,
                                              refined_drop=refined_drop)
        case, previous = (root / 'Runs' / label for label in (name, reference))
        native, diagnostic = (GUIDE['read'](run / 'NativeRun.json') for run in (case, previous))
        assert status == 'OK' and native['CoreWindowContinuation'] and native['MaterialOrderReferenceRevision'] is None
        assert not any(native[flag] for flag in ('PreferCloserMaterialOnContraction', 'AdvanceNearbyMaterialOnSlowdown',
                                                 'AdvanceNearbyMaterialAtFirstDecline', 'RequireMeasuredMaterialStepScale'))
        assert native['SourceSHA256'] == diagnostic['SourceSHA256']
        expected = HOLLOW['WINDOW']['read_field_trace'](previous / 'TestAcceptedBranch.bin')
        assert states.tobytes() == expected.tobytes()
        assert native['CapacityFieldElements'] == diagnostic['CapacityFieldElements'] == native['StrengthFieldElements']
        assert len(set(native['CapacityFieldElements'])) == len(native['CapacityFieldElements']) == element_count
        np.testing.assert_array_equal(native['Strength'][37:44], diagnostic['Strength'][37:44])
        probes = [np.loadtxt(run / 'TestFieldCorrection.tsv', ndmin=2)[:, :7] for run in (case, previous)]
        np.testing.assert_array_equal(*probes)
        if refined_drop:
            witness = 'TestRefinedDropField.bin'
            assert (case / witness).read_bytes() == (previous / witness).read_bytes()
        report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
        duration = re.search(rf'Расчётное время связанного сочетания: ([\d.]+) с из {budget}', report)
        assert duration and 0. < float(duration[1]) < budget


def verify_adaptive_phase_controls(arc, root):
    """Проверяет, что приоритет фазовой ширины сохраняет эталонные истории и вывод предела."""
    for geometry, suffix, mask, refined_drop, element_count in (
            ('PointedSection', 'Pointed59', 59, True, 326), ('Circle', 'Circle49', 49, False, 466)):
        name = f'Core{suffix}PeakAdaptivePhaseWidth20261220'
        previous = root / 'Runs' / f'Core{suffix}PeakIntegratedMaterial20261220'
        case = root / 'Runs' / name
        operators = root / 'Singles' / geometry / 'full/Tplus'
        states, status, _, _ = verify_history(arc, root, name, mask, geometry, operators, 120,
                                              refined_drop=refined_drop)
        assert status == 'OK'
        expected = HOLLOW['WINDOW']['read_field_trace'](previous / 'TestAcceptedBranch.bin')
        assert states.tobytes() == expected.tobytes()
        passport, old = (GUIDE['read'](run / 'NativeRun.json') for run in (case, previous))
        assert passport['CoreWindowContinuation'] and passport['WidthOrderReferenceRevision'] is None
        assert not passport['PreferRecentStockWidth'] and not passport['RetainVerifiedStockDrop']
        assert passport['SourceSHA256'] == old['SourceSHA256']
        assert passport['CapacityFieldElements'] == old['CapacityFieldElements'] == passport['StrengthFieldElements']
        assert len(set(passport['CapacityFieldElements'])) == element_count
        np.testing.assert_array_equal(passport['Strength'][37:44], old['Strength'][37:44])
        if refined_drop:
            witness = 'TestRefinedDropField.bin'
            assert (case / witness).read_bytes() == (previous / witness).read_bytes()
            probes = [np.loadtxt(run / 'TestFieldCorrection.tsv', ndmin=2) for run in (case, previous)]
            np.testing.assert_array_equal(*(probe[probe[:, 0] == 39., :7] for probe in probes))


def verify_annulus_controls(root):
    """Сверяет предельные усилия кольца с контрольной книгой и поля обоих режимов между собой."""
    full_trace = None
    with ZipFile('tests/fixtures/CircleOpening20261219.zip') as archive:
        for variant, mode, budget in (('Full', 'full', 240), ('Fast', 'peak', 120)):
            reference = json.loads(archive.read(f'AnnulusAll6Verified/{mode}-63-1/InputToResults.json'))
            assert reference['geometryFixture'] == 'Annulus' and reference['mask'] == 63
            case = root / 'Runs' / f'CoreAnnulus63{variant}_20261220'
            passport = GUIDE['read'](case / 'NativeRun.json')
            strength = passport['Strength']
            assert passport['ReadOnly'] and passport['SearchSeconds'] == budget
            assert strength[29] == strength[51] == 'OK'
            np.testing.assert_array_equal(strength[37:44], reference['strength'][2][37:44])
            assert passport['CapacityFieldElements'] == passport['StrengthFieldElements']
            assert passport['CapacityFieldElements'] == [f'C{i}' for i in range(1, 405)] + [f'R{i}' for i in range(1, 17)]
            report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
            assert 'Пик ветви; предел деформации бетона при сжатии.' in report and 'фактически силовых точек 100' in report
            duration = re.search(r'Расчётное время связанного сочетания: ([\d.]+) с из (\d+)', report)
            assert duration and 0. < float(duration[1]) < int(duration[2]) == budget
            fields = HOLLOW['WINDOW']['read_field_trace'](case / 'TestAcceptedBranch.bin')
            assert len(fields) == 42 and max(fields[:, 1]) == strength[37]
            if full_trace is None:
                full_trace = fields.tobytes()
            else:
                assert fields.tobytes() == full_trace
    print('Кольцо. Оба режима дали прежний предел по сжатию и совпадающие 42 поля.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, ARCHIVE)
        arc = PREPARE['load_group_code'](root / 'Checks')['ARC']
        axial, status, terminal, _ = verify_history(arc, root, 'Axial', 1)
        assert status == 'OK' and len(axial) == 37
        np.testing.assert_allclose([max(axial[:, 1]), terminal['concrete']],
                                   [42.71211846735569, .995001298572274], atol=1.e-10, rtol=0.)
        assert not (root / 'Runs/Axial/TestStockPhaseOrder.tsv').exists()

        rejected, status, _, _ = verify_history(arc, root, 'MixedReordered', 44)
        assert status == 'NumFail' and len(rejected) == 55 and rejected[-1, 1] == 0.
        proof = GUIDE['read'](root / 'Runs/MixedReordered/NativeRun.json')
        assert 'Достигнуто λ = 0 при постоянной нагрузке' in proof['Strength'][1]
        np.testing.assert_allclose(max(rejected[:, 1]), 20.7904503469085, atol=1.e-10, rtol=0.)

        stock, status, terminal, stock_law = verify_history(arc, root, 'MixedStock', 44)
        assert status == 'OK' and len(stock) == 59
        np.testing.assert_allclose([max(stock[:, 1]), terminal['concrete']],
                                   [25.0593242701273, .995000843956165], atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(slope_ratios(stock_law, stock, 53),
                                   [.10380229543119576, .7970413658810063], atol=1.e-10, rtol=0.)
        window, status, _, _ = verify_history(arc, root, 'MixedWindow', 44)
        assert status == 'TimeOut' and len(window) == 90
        np.testing.assert_array_equal(window[:53], stock[:53])
        guarded, status, _, guard_law = verify_history(arc, root, 'MixedGuarded', 44)
        assert status == 'TimeOut' and len(guarded) == 82
        np.testing.assert_array_equal(guarded[:44], stock[:44])
        np.testing.assert_array_equal(rejected[:43], stock[:43])
        np.testing.assert_allclose([rejected[43, 1], stock[43, 1]],
                                   [20.624687752123, 22.4767097967021], atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(slope_ratios(guard_law, guarded, 50),
                                   [.09886014533343394, .19674425450850663], atol=1.e-10, rtol=0.)

        slope_only, status, _, slope_law = verify_history(arc, root, 'MixedSlopeOnly', 44)
        assert status == 'TimeOut' and len(slope_only) == 60
        raw_ratio, slope = slope_ratios(slope_law, slope_only, 45)
        np.testing.assert_allclose([raw_ratio, slope], [.424615110614885, .114068122065779],
                                   atol=1.e-10, rtol=0.)
        assert slope <= .125 < raw_ratio

        confirmed, status, terminal, confirmed_law = verify_history(arc, root, 'MixedVerifiedSlope', 44)
        assert status == 'OK' and len(confirmed) == 90
        np.testing.assert_allclose([max(confirmed[:, 1]), terminal['concrete']],
                                   [25.0471999805017, .990325306673147], atol=1.e-10, rtol=0.)
        rule = np.loadtxt(root / 'Runs/MixedVerifiedSlope/TestColdWindowSlope.csv', delimiter=',', ndmin=2)
        np.testing.assert_array_equal(rule[:, [0, 9]], [[50., 0.], [77., 1.]])
        for event in rule:
            np.testing.assert_allclose(slope_ratios(confirmed_law, confirmed, int(event[0])), event[7:9],
                                       atol=1.e-10, rtol=0.)
        np.testing.assert_array_equal(confirmed[:50], guarded[:50])

        retained, status, _, _ = verify_history(arc, root, 'MixedRetained', 44)
        assert status == 'OK'
        np.testing.assert_array_equal(retained, confirmed)
        case = root / 'Runs/MixedRetained'
        assert GUIDE['read'](case / 'NativeRun.json')['RetainVerifiedStockDrop']
        wide = np.loadtxt(case / 'TestFieldCorrection.tsv', delimiter='\t', ndmin=2)
        chosen = wide[(wide[:, 0] == 43.) & (wide[:, 2] > .00028)]
        assert len(chosen) == 1 and chosen[0, 6] == -1.
        restored = case / 'TestStockRestoredDrop.tsv'
        if restored.exists():
            assert 43. not in np.loadtxt(restored, delimiter='\t', ndmin=2)[:, 0]
        verify_hollow_guard(arc, root)
        verify_geometry_controls(arc, root)
        verify_rectangle_angle_control(arc, root)
        verify_current_geometry_control(arc, root, 'CoreAngleControlCircle49_20261220', 'Circle', 49,
                                        'CircleStock', 466, .982252079745948)
        verify_current_geometry_control(arc, root, 'CoreAngleControlPointed59Native_20261220', 'PointedSection', 59,
                                        'PointedSectionStock', 326, .999181473134496)
        verify_pointed_fast_reserve(arc, root)
        verify_pointed_closer_material(arc, root)
        verify_pointed_early_material(arc, root)
        verify_pointed_turn_material(arc, root)
        verify_circle_turn_material(arc, root)
        verify_integrated_material_order(arc, root)
        verify_adaptive_phase_controls(arc, root)
        verify_annulus_controls(root)


if __name__ == '__main__':
    main()
