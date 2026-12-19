"""ДЛЯ ТЕСТОВ. Сверяет направления шага и материальную ветвь от собственного поля VBA."""

from pathlib import Path
import re
from runpy import run_path
from struct import iter_unpack
from tempfile import TemporaryDirectory

import numpy as np


WINDOW = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowWindowPhase.py')))
PRIOR, P, BASE, PREPARE, NATIVE, GUIDE = (WINDOW[name] for name in ('PRIOR', 'P', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowWindow104Directions20261219.zip')


def verify_probe(pilot, label, prefix, arc, state, expected, directions=(2,)):
    """Проверяет неизменность истории и уравнения сохранённых проб."""
    area = pilot / label
    case = area / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['ProbeDirections'] and passport['ReadOnly']
    span = passport.get('PhaseSpan', 1.)
    supplied = WINDOW['read_field_trace'](area / 'docs/regression/CondensedPrefix.bin')
    np.testing.assert_array_equal(supplied, prefix)
    np.testing.assert_array_equal(WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin'), prefix)
    rows = np.loadtxt(case / 'TestPhaseDirections.csv', delimiter=',', ndmin=2)
    assert rows.shape[1] == 12 and np.all(np.diff(rows[:, 11]) >= 0.)
    accepted = rows[rows[:, 5] == 1.]
    assert len(accepted) == expected
    path = case / 'TestPhaseDirections.bin'
    if not expected:
        assert not path.exists()
        return rows
    section, law, dense, offset, direction, _, _ = state
    size = prefix.shape[1]-2
    anchor = prefix[-1, 2:]
    fields = list(iter_unpack('<id'+'d'*(2*size), path.read_bytes()))
    assert len(fields) == len(accepted)
    for row, raw in zip(accepted, fields):
        index, factor, *values = raw
        field, phase = np.array(values).reshape(2, size)
        assert index == row[0] and row[1] in directions
        np.testing.assert_allclose(factor, row[6], atol=1.e-10, rtol=0.)
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, offset+factor*direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        np.testing.assert_allclose(max(checked[key] for key in ('concrete', 'hoop', 'longitudinal')),
                                   row[7], atol=1.e-8, rtol=0.)
        length = law.norm(law.coordinates(field)-law.coordinates(anchor))
        advance = phase @ (field-anchor)
        np.testing.assert_allclose([length, 1000.*advance], 1000.*row[9:11], atol=1.e-8, rtol=0.)
        if span > 1.:
            assert row[2]-1.e-12 <= advance <= span*row[2]+1.e-12
            assert advance+1.e-12 >= .5*length/1000.
        else:
            assert advance >= .5 * max(length/1000., row[2]) and length <= 2000.*row[2]
    return rows


def verify_independent(group, state, prefix, data):
    """Воспроизводит выбор касательной, все принятые поля и конечную оценку λ."""
    section, law, dense, offset, direction, _, _ = state
    arc = group['ARC']
    alternatives = GUIDE['read'](data / 'Window104Directions.json')
    assert len(alternatives) == 9
    for row in alternatives:
        if not row['accepted']:
            continue
        model, axis, _, scale = arc['build'](section, law, dense, offset, direction, prefix, row['variant'])
        field = np.array(row['field'])
        coordinates = model.coordinates(field, row['factor'])[:-1]
        np.testing.assert_allclose(row['axis'], axis, atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(axis @ coordinates * scale['scale'], row['width'], atol=1.e-8, rtol=0.)
        assert np.linalg.norm(coordinates)*scale['scale'] <= 2.001*row['width']
        P['verify_mechanics'](arc['CHECK']['verify_trial'](section, law, dense, field, offset+row['factor']*direction), row)
    selected = next(row for row in alternatives if row['variant'] == 'tangent' and row['width'] == .25)
    assert selected['factor'] > prefix[-1, 1] and selected['concrete'] > .519
    continuation = [row for row in GUIDE['read'](data / 'Window104Follow.json') if row['accepted']]
    assert len(continuation) == 34
    for row in [selected, *continuation[:-1]]:
        prefix = P['verify_linear'](arc, section, law, dense, offset, direction, prefix,
                                    dict(row, method=row['variant'], distance=row['length']))
    assert len(prefix) == 138
    values = GUIDE['read'](data / 'Window104Terminal.json')
    context = GUIDE['read'](data / 'Window104TerminalContext.json')
    linear, chosen, alternative = values
    model, axis, _, scale = arc['build'](section, law, dense, offset, direction, prefix, context['method'])
    model.b.axis = axis
    point = context['point']
    before = model.phase_value(np.zeros(model.size), point)
    for row in (linear, chosen, alternative):
        assert row['accepted']
        field = np.array(row['field'])
        P['verify_mechanics'](arc['CHECK']['verify_trial'](section, law, dense, field, offset+row['factor']*direction), row)
        balance, remainder, use = PRIOR['terminal_bound'](model, prefix[-1, 1], row['factor'], field, point, before,
                                                            section.physical)
        np.testing.assert_allclose([balance, remainder, use],
                                   [row['certificate'][key] for key in ('residualBound', 'remainder', 'concrete')],
                                   atol=1.e-8, rtol=0.)
        assert .99 <= use <= 1. and (balance+remainder)/row['factor'] <= .02
        if row['label'] != 'linear_phase':
            checked = model.check(model.coordinates(field, row['factor']), context['width']/scale['scale'], .99999, point)
            P['verify_mechanics'](checked, row)
    np.testing.assert_allclose(chosen['factor'], 147.58984596774042, atol=1.e-8, rtol=0.)
    print(f'Независимый предел от собственной истории VBA. λ = {chosen["factor"]:.9f}, '
          f'сжатие {chosen["concrete"]:.6%}, неопределённость {chosen["certificate"]["relative"]:.6%}.')


def verify_recovered(arc, state, pilot, prefix):
    """Повторяет журнал прогона, у которого после расчёта потерялась связь с Excel."""
    area = pilot / 'HollowWindowTangent104Follow'
    case = area / 'Cases/full-34-1'
    note = GUIDE['read'](case / 'RecoveredRun.json')
    assert note['SolverReport'] == 'TimeOut' and note['ExcelReadback'] == '0x80010100'
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Лимит 240 с: предел деформаций не достигнут. Достигнуто λ = 149.654237.' in report
    fields = WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields[:104], prefix)
    np.testing.assert_array_equal(WINDOW['read_field_trace'](area / 'docs/regression/CondensedPrefix.bin'), prefix)
    assert len(fields) == 155
    rows = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    accepted = rows[rows[:, 3] == 1.]
    assert len(accepted) == 51 and np.all(accepted[:, 11] < note['SearchSeconds'])
    np.testing.assert_array_equal(accepted[:, 12], np.repeat([2., 0.], [15, 36]))
    np.testing.assert_allclose(fields[104:, 1], accepted[:, 5], atol=1.e-10, rtol=0.)
    section, law, dense, offset, direction, _, _ = state
    WINDOW['take_fields'](arc, state, prefix)
    for row, field in zip(accepted, fields[104:, 2:]):
        index, _, _, _, width, factor, use, _, moved, forward, _, _, kind = row
        index = int(index)
        anchor = law.coordinates(fields[index-1, 2:])
        trial = law.coordinates(field)
        distance = law.norm(trial-anchor)
        np.testing.assert_allclose(distance, 1000.*moved, atol=1.e-8, rtol=0.)
        assert 0. < moved <= 2.*width and forward >= .5*max(width, moved)
        if kind == 0.:
            older = law.coordinates(fields[index-16, 2:])
            span = law.norm(anchor-older)
            advance = (law.norm(trial-older)**2-span**2-distance**2)/(2.*span)
            np.testing.assert_allclose(advance, 1000.*forward, atol=1.e-8, rtol=0.)
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, offset+factor*direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        np.testing.assert_allclose(max(checked[k] for k in ('concrete', 'hoop', 'longitudinal')), use, atol=1.e-8, rtol=0.)
        arc['CHECK']['take'](section, law, dense, field)
    return fields


def verify_native_ending(arc, state, fields, accepted):
    """Независимо считает неопределённость предельной точки, найденной после возобновления."""
    section, law, dense, offset, direction, _, _ = state
    WINDOW['take_fields'](arc, state, fields[:-1])
    model, _, _, _ = arc['build'](section, law, dense, offset, direction, fields[:-1], 'window')
    _, factor, *field = fields[-1]
    coords = model.coordinates(np.array(field), factor)
    point = int(np.argmax(model.evaluate(coords)[-1]))
    prior = model.phase_value(np.zeros(model.size), point)
    bound, remainder, use = PRIOR['terminal_bound'](model, fields[-2, 1], factor, np.array(field),
                                                    point, prior, section.physical)
    np.testing.assert_allclose(use, accepted[-1, 6], atol=1.e-8, rtol=0.)
    np.testing.assert_allclose(factor, 150.21458199373065, atol=1.e-7, rtol=0.)
    assert .99 <= use <= 1. and (bound+remainder)/factor < .02
    print(f'Самостоятельное материальное окончание VBA. λ = {factor:.9f}, '
          f'сжатие {use:.6%}, независимая оценка {(bound+remainder)/factor:.6%}.')


def verify_arc_effect(arc, state, pilot, recovered):
    """Локализует первое расхождение прогона с дополнительными касательными."""
    without, rows, status = WINDOW['verify_vba_case'](
        arc, state, pilot, 'HollowWindowTangent104NoCuts', 104, 240)
    assert status == 'TimeOut' and len(rows) == 20
    np.testing.assert_array_equal(without[:110], recovered[:110])
    assert not np.array_equal(without[110], recovered[110])
    np.testing.assert_allclose([without[110, 1], recovered[110, 1]],
                               [139.556917066728, 139.598493145804], atol=1.e-9, rtol=0.)
    case = pilot / 'HollowWindowTangent104Follow/Cases/full-34-1'
    lines = (case / 'TestWindowPhaseMethod.tsv').read_text(encoding='cp1251').splitlines()
    uses = [line for line in lines if re.search(r'касательных [1-9]\d*', line)]
    assert len(uses) == 1 and uses[0].startswith('110\t0\t') and 'касательных 24' in uses[0]


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], P['ARCHIVE'], WINDOW['ARCHIVE'], ARCHIVE):
            NATIVE['load_runs'](root, archive)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        arc = group['ARC']
        case = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        prefix = WINDOW['read_field_trace'](pilot / 'HollowWindowPhaseEarlierPreferred/Cases/full-34-1/TestAcceptedBranch.bin')
        assert len(prefix) == 104
        state = arc['original_history'](case, ref, 48)
        WINDOW['take_fields'](arc, state, prefix)
        coarse = verify_probe(pilot, 'HollowWindowDirections104Native', prefix, arc, state, 0)
        refined = verify_probe(pilot, 'HollowWindowTangent104Cuts', prefix, arc, state, 2)
        control = verify_probe(pilot, 'HollowWindowTangent104Control', prefix, arc, state, 2)
        assert len(coarse) == 9 and len(refined) == len(control) == 3
        np.testing.assert_array_equal(refined[:, :-1], control[:, :-1])
        verify_independent(group, state, prefix, root / 'Independent/Window104')
        recovered = verify_recovered(arc, arc['original_history'](case, ref, 48), pilot, prefix)
        fields, accepted, status = WINDOW['verify_vba_case'](
            arc, arc['original_history'](case, ref, 48), pilot, 'HollowWindow155Native', 155, 240)
        np.testing.assert_array_equal(fields[:155], recovered)
        assert len(fields) == 158 and status == 'OK'
        verify_native_ending(arc, arc['original_history'](case, ref, 48), fields, accepted)
        verify_arc_effect(arc, arc['original_history'](case, ref, 48), pilot, recovered)


if __name__ == '__main__':
    main()
