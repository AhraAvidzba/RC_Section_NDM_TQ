"""ДЛЯ ТЕСТОВ. Сверяет равновесия от штатного прогноза при постепенном снятии его невязки."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TEST = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowCold48Directions.py')))
WINDOW, PROGRESS, BASE, PREPARE, NATIVE, GUIDE = (TEST[value] for value in (
    'WINDOW', 'PROGRESS', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE'))
PROOF = Path('tests/fixtures/CoupledStandardHollowWindowDefect_20261219.zip')


def verify_independent(group, state, records):
    """Воспроизводит исходные силовые уравнения на конечных полях независимой поправки."""
    section, law, dense, offset, direction, prefix, _ = state
    model, scale = PROGRESS['compression_model'](group, section, law, dense, offset, direction, prefix)
    phase = model.b.axis.copy()
    model.indices = np.array([0])
    model.phase_value = lambda x, index: float(phase @ x[:-1])
    model.material_jacobian = lambda x, index: np.r_[phase, 0.]
    accepted = [trial for trial in records if trial['accepted']]
    assert len(accepted) == 3
    np.testing.assert_array_equal([(r['target'], r['initialRate']) for r in accepted], [(1., .5), (2., .125), (2., .25)])
    for row in accepted:
        assert row['reached'] == 1.
        field = model.coordinates(np.array(row['field']), row['factor'])
        width = row['width']/scale
        checked = model.check(field, width, width, 0)
        PROGRESS['verify_mechanics'](checked, row)
    print('Независимая поправка от оконного прогноза. λ =', ', '.join(f'{r["factor"]:.9f}' for r in accepted))


def verify_cold_trigger(pilot, label, state):
    """Восстанавливает измерения, по которым проба автоматически выбрала фазу и ширину."""
    area = pilot / label
    case = area / 'Cases/full-34-1'
    assert not list((area / 'docs/regression').glob('*.bin'))
    code = (area / 'Sources/CCoupledFieldContinuation.txt').read_text(encoding='utf-8-sig')
    assert 'TestLoadCondensedPrefix' not in code
    points = np.loadtxt(case / 'TestColdWindowHandoff.csv', delimiter=',', ndmin=2)
    assert points.shape == (1, 7)
    index, factor, latest, before, earlier, width, _ = points[0]
    prefix = state[-2]
    assert int(index) == len(prefix) and width > 0.
    np.testing.assert_allclose(np.r_[prefix[-1, 1], np.diff(prefix[-4:, 1])[::-1]], points[0, 1:5],
                               atol=1.e-11, rtol=0.)
    assert 0. <= latest <= .125*min(before, earlier)
    law = state[1]
    coords = [law.coordinates(field) for field in prefix[-17:, 2:]]
    median = np.median([law.norm(second-first) for first, second in zip(coords, coords[1:])])/1000.
    np.testing.assert_allclose(width, min(.00025, median), atol=1.e-13, rtol=0.)
    print(f'Холодное переключение. Поле {int(index)}, λ = {factor:.9f}, ширина {1000.*width:.7f} ‰.')


def verify_cold_result(pilot, state):
    """Проверяет холодный исход по фактическому журналу и сохранённым полям после ошибки чтения Excel."""
    label = 'HollowCold48WindowDefectAutoVerified'
    verify_cold_trigger(pilot, label, state)
    case = pilot / label / 'Cases/full-34-1'
    assert not (case / 'NativeRun.json').exists()
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Статус несущей способности: NumFail' in report and 'Пакетный расчет завершен.' in report
    rows = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    assert len(rows) == 8 and np.all(rows[:, 3] == 0.) and np.all(rows[:, 0] == 48.)
    np.testing.assert_array_equal(WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin'), state[-2])


def verify_width_controls(pilot, state, arc, successful_row):
    """Сопоставляет удачную ширину с соседними пробами на неизменной предыстории."""
    prefix = state[-2]
    case = pilot / 'HollowCold48WindowLastLengthProbe/Cases/full-34-1'
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Статус несущей способности: NumFail' in report and 'Пакетный расчет завершен.' in report
    rows = np.loadtxt(case / 'TestPhaseDirections.csv', delimiter=',', ndmin=2)
    assert len(rows) == 1 and rows[0, 5] == 0.
    np.testing.assert_array_equal(WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin'), prefix)
    assert successful_row[9] > 2.*rows[0, 2] and successful_row[9] <= 2.*successful_row[2]
    wider = TEST['TEST']['verify_probe'](pilot, 'HollowCold48WindowWiderProbe', prefix, arc, state, 0, (0,))
    np.testing.assert_allclose(wider[:, 2]*1000., [.248479717085262, .282286474782670], atol=1.e-12, rtol=0.)
    assert wider.shape[0] == 2


def verify_smaller_defect_increment(pilot, state, arc):
    """Сверяет найденное равновесие при той же фазе и меньшем первом шаге по невязке."""
    label = 'HollowCold48WindowQuarterDefectProbe'
    case = pilot / label / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['DefectFraction'] == .25
    rows = TEST['TEST']['verify_probe'](pilot, label, state[-2], arc, state, 1, (0,))
    assert len(rows) == 1
    np.testing.assert_allclose(rows[0, 6:8], [120.108557243639, .310927905761759], atol=1.e-10, rtol=0.)
    method = (case / 'TestPhaseDirectionsMethod.tsv').read_text(encoding='cp1251')
    assert 'снятая доля исходной невязки 1; стадий 3' in method
    label = 'HollowCold48WindowQuarterHistoryWidths'
    passport = GUIDE['read'](pilot / label / 'Cases/full-34-1/NativeRun.json')
    assert passport['DefectFraction'] == .25
    natural = TEST['TEST']['verify_probe'](pilot, label, state[-2], arc, state, 0, (0,))
    np.testing.assert_allclose(natural[:, 2]*1000., [.19113824391173956, .21714344214051545], atol=1.e-12, rtol=0.)


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], PROGRESS['ARCHIVE'], PROOF):
            NATIVE['load_runs'](root, archive)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        arc = group['ARC']
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        state = arc['original_history'](initial, ref, 48)
        prefix = state[-2]
        label = 'HollowCold48WindowDefectProbe'
        case = pilot / label / 'Cases/full-34-1'
        passport = GUIDE['read'](case / 'NativeRun.json')
        assert passport['DefectFraction'] == .5 and passport['PhaseCalls'] == 180
        assert not (pilot / label / 'docs/regression/WindowSeedWitnesses.bin').exists()
        rows = TEST['TEST']['verify_probe'](pilot, label, prefix, arc, state, 1, (0,))
        np.testing.assert_array_equal(rows[:, 5], [1., 0.])
        np.testing.assert_allclose(rows[0, 6], 119.883585523163, atol=1.e-10, rtol=0.)
        method = (case / 'TestPhaseDirectionsMethod.tsv').read_text(encoding='cp1251')
        assert 'снятая доля исходной невязки 1; стадий 2' in method
        initial_fields = TEST['read_probes'](case, prefix.shape[1]-2, 'TestPhasePredictions.bin')
        for row in rows:
            guess, tensors = initial_fields[int(row[0])]
            field, phase = tensors
            measured = state[1].norm(state[1].coordinates(field)-state[1].coordinates(prefix[-1, 2:]))/1000.
            np.testing.assert_allclose((measured, phase @ (field-prefix[-1, 2:])), row[2], atol=1.e-12, rtol=0.)
            np.testing.assert_allclose(guess, row[3], atol=1.e-10, rtol=0.)
        accepted = TEST['read_probes'](case, prefix.shape[1]-2)[1][1][0]
        warm, confirmed, status = WINDOW['verify_vba_case'](
            arc, arc['original_history'](initial, ref, 48), pilot, 'HollowCold48WindowDefectFollow', 48, 240)
        np.testing.assert_array_equal(accepted, warm[48, 2:])
        assert len(warm) == 49 and status == 'NumFail' and confirmed[0, 6] > .30
        turned, steps, status = WINDOW['verify_vba_case'](
            arc, arc['original_history'](initial, ref, 48), pilot, 'HollowCold48WindowDefectTurnVerified', 48, 240)
        assert len(turned) == 85 and status == 'TimeOut'
        np.testing.assert_array_equal(warm, turned[:49])
        np.testing.assert_array_equal(steps[:, 12], np.r_[0., np.ones(36)])
        np.testing.assert_allclose([max(turned[:, 1]), steps[-1, 6]], [136.565494195209, .424544102868885],
                                   atol=1.e-10, rtol=0.)
        assert steps[0, 10] == 0. and steps[0, 9] / steps[0, 8] < np.sqrt(.5)
        verify_independent(group, arc['original_history'](initial, ref, 48),
                           GUIDE['read'](root / 'Independent/WindowDefect/WindowDefect.json'))
        verify_cold_result(pilot, arc['original_history'](initial, ref, 48))
        verify_width_controls(pilot, arc['original_history'](initial, ref, 48), arc, rows[0])
        verify_smaller_defect_increment(pilot, arc['original_history'](initial, ref, 48), arc)


if __name__ == '__main__':
    main()
