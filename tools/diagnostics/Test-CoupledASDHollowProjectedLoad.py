"""ДЛЯ ТЕСТОВ. Воспроизводит материальное окончание полого Mx+Qy и измеряет неопределённость λ."""

from pathlib import Path
import re
from runpy import run_path
from struct import iter_unpack, unpack_from
from tempfile import TemporaryDirectory

import numpy as np
from scipy.linalg import null_space


PROBE = run_path(str(Path(__file__).with_name('ASDNativeEnd') / 'Probe-HollowProjectedLoad.py'))
P, BASE, PREPARE, NATIVE, GUIDE = (PROBE[name] for name in ('PROGRESS', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowProjectedLoad20261219.zip')


def verify_start(root, group, state):
    """Сверяет две промежуточные фазы и проверяет точное исключение одного столбца нагрузки."""
    section, law, dense, offset, direction, prefix, _ = state
    data = root / 'Independent/Projected'
    model, scale = P['compression_model'](group, section, law, dense, offset, direction, prefix)
    roughly = GUIDE['read'](data / 'ProjectedLoad.json')
    revised = GUIDE['read'](data / 'ProjectedRefine.json')
    assert len(roughly) == 8 and all(not row['accepted'] for row in roughly)
    window = {row['fraction']: row['width'] for row in roughly}
    for row in revised:
        P['verify_group'](model, scale, row, window[row['fraction']], row['target'])
    quarter, half = revised
    np.testing.assert_allclose([quarter['factor'], half['factor']], [118.664088824, 119.526292432], atol=1.e-8)
    start = next(row for row in roughly if row['fraction'] == .5 and row['method'] == 'minimax')
    true = PROBE['ProjectedLoad'](model, 'minimax')
    spatial = model.coordinates(np.array(start['field']), start['factor'])[:-1]
    restored = true.restore_load(spatial)
    assert len(true.active) == 6
    np.testing.assert_allclose(np.max(abs(true.projector @ true.read(spatial))),
                               np.max(abs(model.evaluate(restored)[4])), atol=1.e-8, rtol=0.)
    pilot = root / BASE['PILOT']
    P['verify_native'](pilot / 'HollowHalfProjectedNative', prefix, [0, 7, 10], 0., False, half)
    case = pilot / 'HollowHalfDirectProjectionRetry/Cases/full-34-1'
    ratios = P['verify_native'](case.parent.parent, prefix, [0, 10], .5, False)
    np.testing.assert_allclose(ratios, [5.1904], atol=.005, rtol=0.)
    assert GUIDE['read'](case / 'NativeRun.json')['ProjectedLoad']
    log = (case / 'TestHollowCompressionMethod.tsv').read_text(encoding='cp1251')
    assert 'исключена линейная нагрузка; механических строк 71' in log
    return half


def verify_half_chain(group, state, first, records):
    """Повторяет отдельное растущее продолжение с принятой половинной точки."""
    section, law, dense, offset, direction, prefix, _ = state
    arc = group['ARC']
    field = np.array(first['field'])
    arc['CHECK']['take'](section, law, dense, field)
    prefix = np.vstack((prefix, np.r_[1., first['factor'], field]))
    count = 0
    for row in records:
        if not row['accepted']:
            continue
        coarse, axis, rate, scale = arc['build'](section, law, dense, offset, direction, prefix, row['variant'])
        model = group['CurrentCompressionGroup'](coarse.b, dense, explicit_reactions=False)
        model.b.axis = axis
        model.set_group(np.zeros(model.size), np.r_[axis, rate], 6, 'current')
        np.testing.assert_array_equal(model.indices + 1, row['points'])
        np.testing.assert_allclose(model.weights, row['weights'], atol=1.e-12, rtol=0.)
        field = P['verify_group'](model, scale['scale'], row, row['width'], row['target'])
        assert row['factor'] > prefix[-1, 1]
        arc['CHECK']['take'](section, law, dense, field)
        prefix = np.vstack((prefix, np.r_[1., row['factor'], field]))
        count += 1
    assert count == 4
    np.testing.assert_allclose(prefix[-1, 1], 126.81151709992923, atol=1.e-8, rtol=0.)


def replay_terminal_history(root, group, state):
    """Повторяет исходную историю, разворот и конечные шаги на одной материальной ветви."""
    section, law, dense, offset, direction, states, _ = state
    arc = group['ARC']
    normalized = root / 'Hollow34StepEconomy20261219/Normalized'
    resumes = [GUIDE['read'](normalized / name) for name in (
        'EarlierCurrentCompressionContinuation.json', 'ExtendedCurrentCompressionContinuation.json',
        'MinimaxCurrentCompressionContinuation.json')]
    states, _, extended = arc['append_history'](section, law, dense, offset, direction, states, 48, resumes)
    assert extended == 7
    independent = root / 'Independent'
    higher = next(row for row in GUIDE['read'](independent / 'GroupAfter135.json') if row['accepted'])
    model, scale = P['compression_model'](group, section, law, dense, offset, direction, states)
    field = P['verify_group'](model, scale, higher, higher['requested'], higher['target'])
    arc['CHECK']['take'](section, law, dense, field)
    states = np.vstack((states, np.r_[1., higher['factor'], field]))
    data = independent / 'Projected'
    previous = [*GUIDE['read'](independent / 'RefineLinearAfter139.json'),
                *GUIDE['read'](independent / 'LinearAfter140.json')]
    advanced = [*GUIDE['read'](data / 'ProjectedFiniteAfter141.json'),
                *GUIDE['read'](data / 'ProjectedFiniteFollow.json')]
    for row in previous:
        if row['accepted']:
            states = P['verify_linear'](arc, section, law, dense, offset, direction, states, row)
    assert len(states) == 63
    accepted = [row for row in advanced if row['accepted']]
    assert len(accepted) == 41
    for row in accepted[:-1]:
        record = dict(row, method=row['variant'], distance=row['length'])
        states = P['verify_linear'](arc, section, law, dense, offset, direction, states, record)
    assert len(states) == 103
    return states, accepted[-1]


def terminal_bound(model, source, factor, field, point, prior, physical):
    """Считает локальную оценку изменения λ по материальной строке и силовому остатку."""
    coordinates = model.coordinates(field, factor)
    layer = model.dense.kernel.E*model.dense.limit/model.b.tol
    gauge = null_space(model.b.reactions[:physical].T)
    control = model.material_jacobian(coordinates, point) * layer
    matrix = np.vstack((gauge.T@model.mechanical_jacobian(coordinates)[:physical], control))
    dual = np.linalg.solve(matrix.T, np.r_[np.zeros(model.n), 1.])
    weights = gauge @ dual[:-1]
    weak = model.evaluate(coordinates)[4][:physical]
    residual = float(abs(weights) @ np.maximum(abs(weak), .0001/model.b.tol))
    use = model.phase_value(coordinates, point)
    terminal_slope = max(abs(factor-source)/(use-prior), abs(dual[-1])*layer)
    remainder = float((1.-use)*terminal_slope)
    return residual, remainder, use


def verify_terminal(root, group, state, states, last):
    section, law, dense, offset, direction, _, _ = state
    data = root / 'Independent/Projected'
    context = GUIDE['read'](data / 'ProjectedTerminalContext.json')
    linear, chosen, also = GUIDE['read'](data / 'ProjectedTerminal.json')
    arc = group['ARC']
    model, axis, _, scale = arc['build'](section, law, dense, offset, direction, states, context['method'])
    model.b.axis = axis
    point = context['point']
    assert point == 456 and len(states) == context['prefixCount'] == 103
    initial = model.phase_value(np.zeros(model.size), point)
    np.testing.assert_allclose(initial, context['prior'], atol=1.e-10, rtol=0.)
    field = np.array(last['field'])
    P['verify_mechanics'](arc['CHECK']['verify_trial'](section, law, dense, field, offset+last['factor']*direction), linear)
    width = context['width']/scale['scale']
    field = np.array(chosen['field'])
    checked = model.check(model.coordinates(field, chosen['factor']), width, .99999, point)
    P['verify_mechanics'](checked, chosen)
    residual, remainder, use = terminal_bound(model, states[-1, 1], chosen['factor'], field, point, initial,
                                               section.physical)
    np.testing.assert_allclose([residual, remainder, use],
                               [chosen['certificate'][key] for key in ('residualBound', 'remainder', 'concrete')],
                               atol=1.e-8, rtol=0.)
    assert .99998 < use <= 1. and (residual+remainder)/chosen['factor'] < .0005
    assert chosen['factor'] > max(states[:, 1]) and chosen['factor'] == also['factor']
    np.testing.assert_allclose(chosen['factor'], 147.14265352830697, atol=1.e-9, rtol=0.)
    prefix = (data / 'CondensedPrefix.bin').read_bytes()
    assert unpack_from('<ii', prefix) == (len(states), len(field))
    np.testing.assert_array_equal(np.frombuffer(prefix[8:], '<f8').reshape(states.shape), states)
    packet = (data / 'MaterialEndWitness.bin').read_bytes()
    assert unpack_from('<iii', packet) == (0, 2, len(field))
    first, second = iter_unpack('<'+'d'*(len(field)+1), packet[12:])
    np.testing.assert_array_equal(first, [chosen['factor'], *field])
    np.testing.assert_array_equal(second, [linear['factor'], *linear['field']])
    print(f'Независимый предел по сжатию λ = {chosen["factor"]:.9f}, '
          f'использование {use:.6%}, неопределённость {(residual+remainder)/chosen["factor"]:.6%}.')
    return chosen


def verify_vba_terminal(root, state, states, chosen):
    """Сверяет предельную деформацию, полную запись Excel и шесть возвращённых усилий."""
    data = root / 'Independent/Projected'
    pilot = root / BASE['PILOT'] / 'HollowProjectedTerminalNative'
    case = pilot / 'Cases/full-34-1'
    for name in ('CondensedPrefix.bin', 'MaterialEndWitness.bin'):
        assert (pilot / 'docs/regression' / name).read_bytes() == (data / name).read_bytes()
    run = GUIDE['read'](case / 'NativeRun.json')
    assert run['ReadOnly'] and run['TerminalWitness']
    strength = run['Strength']
    assert strength[29] == strength[51] == 'OK'
    factor = chosen['factor']
    np.testing.assert_allclose(strength[37], factor, atol=1.e-10, rtol=0.)
    np.testing.assert_allclose(strength[50], factor, atol=1.e-10, rtol=0.)
    raw_report = (case / 'RC_Section_NDM_execution_report.txt').read_bytes()
    report = raw_report.decode('utf-16' if raw_report.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig')
    load_line = next(line for line in report.splitlines() if '; N=' in line and '; Qy=' in line)
    original = np.array([float(re.search(rf'; {name}=([-+\d.,]+)', load_line)[1].replace(',', '.'))
                         for name in ('N', 'Mx', 'My', 'T', 'Qx', 'Qy')])
    expected = original.copy()
    expected[[1, 5]] *= factor
    np.testing.assert_allclose(strength[38:44], expected, atol=1.e-8, rtol=0.)
    _, _, _, offset, direction, _, _ = state
    unit = np.array([1000., 1.e6, 1.e6, 1.e6, 1000., 1000.])
    center = (offset+direction)/unit
    dx, dy = (center[[2, 1]]-original[[2, 1]])/original[0]
    translated = expected.copy()
    translated[1:4] += [dy*expected[0], dx*expected[0], dx*expected[5]-dy*expected[4]]
    np.testing.assert_allclose((offset+factor*direction)/unit, translated, atol=1.e-8, rtol=0.)
    result = np.loadtxt(case / 'TestMaterialWitness.csv', delimiter=',', dtype=str, ndmin=2)
    assert result.shape == (1, 15)
    assert result[0, :4].tolist() == ['1', '103', '1', '"OK"']
    value, weak, use = map(float, result[0, 4:7])
    numerical, remaining, distance, advance = map(float, result[0, 10:14])
    np.testing.assert_allclose([value, use], [factor, chosen['concrete']], atol=1.e-10, rtol=0.)
    assert 0. < weak < 1. and 0. < remaining < numerical
    assert advance >= .5 * distance > 0. and (numerical+remaining)/factor < .0005
    assert result[0, 9] == '2'
    raw = (case / 'TestAcceptedBranch.bin').read_bytes()
    assert unpack_from('<ii', raw) == (104, len(chosen['field']))
    branch = np.frombuffer(raw[8:], '<f8').reshape((104, states.shape[1]))
    np.testing.assert_array_equal(branch[:-1], states)
    np.testing.assert_array_equal(branch[-1], [1., factor, *chosen['field']])
    assert 'предел деформации бетона при сжатии' in report and 'фактически силовых точек 100' in report
    print(f'Excel подтвердил готовое поле. Предел по сжатию λ = {value:.9f}, '
          f'неопределённость {(numerical+remaining)/value:.6%}.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREPARE['EXPERIMENT'])
        NATIVE['load_runs'](root, P['ARCHIVE'])
        NATIVE['load_runs'](root, ARCHIVE)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        case = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        start = group['ARC']['original_history'](case, ref, 48)
        half = verify_start(root, group, start)
        data = root / 'Independent/Projected'
        verify_half_chain(group, start, half, GUIDE['read'](data / 'ProjectedHalfContinue.json'))
        history = group['ARC']['original_history'](case, ref, 48)
        states, last = replay_terminal_history(root, group, history)
        chosen = verify_terminal(root, group, history, states, last)
        verify_vba_terminal(root, history, states, chosen)


if __name__ == '__main__':
    main()
