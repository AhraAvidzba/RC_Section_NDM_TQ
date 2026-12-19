"""ДЛЯ ТЕСТОВ. Сверяет очередность штатных ширин, равновесия и холодный предел."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


STOCK = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowStockProfile.py')))
P, BASE, PREPARE, NATIVE, GUIDE, WINDOW = (STOCK[key] for key in ('P', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE', 'WINDOW'))
ECONOMY = STOCK['ECONOMY']
WARM = Path('tests/fixtures/CoupledStandardHollowCorrectionEconomy20261220.zip')
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowRecentWidth20261220.zip')
ALWAYS = 'HollowColdRecentStockWidth20261220'
AFTER_REJECTION = 'HollowColdWidthAfterRejection20261220'
AFTER_PEAK = 'HollowColdWidthAndPostPeakGrowth20261220'
MEMORY = 'HollowColdWidthMemory20261220'
MEMORY_REPEAT = 'HollowColdWidthMemoryRepeat20261220'


def verify_stock_work(case, matrices=279, residuals=726):
    """Сверяет накопленную стоимость в числе обращений к сборке к полю 48."""
    last = (case / 'TestStockCounters.tsv').read_text(encoding='ascii').splitlines()[-1]
    index, text = last.split('\tTEST_PROFILE: ', maxsplit=1)
    counters = dict(pair.split('=') for pair in text.split('; '))
    assert index == '48'
    assert int(counters['matrix_calls']) == matrices and int(counters['residual_calls']) == residuals


def verify_scheduled_widths(case):
    """Сверяет выбор первого деления с предыдущей принятой шириной и фактическими пробами."""
    plan = np.loadtxt(case / 'TestStockPhaseOrder.tsv', delimiter='\t', ndmin=2)
    calls = np.loadtxt(case / 'TestFieldCorrection.tsv', delimiter='\t', ndmin=2)
    assert np.all(np.diff(plan[:, 0]) > 0) and np.all(np.diff(plan[:, 5]) > 0)
    base, previous, limit, cuts = plan[:, 1:5].T
    expected = base / 2.**cuts
    np.testing.assert_allclose(limit, np.sqrt(2.) * previous, atol=1.e-14, rtol=0.)
    assert np.all(expected <= limit + 1.e-14) and np.all(2. * expected > limit)
    for event, width in zip(plan, expected):
        trial = calls[(calls[:, 0] == event[0]) & (calls[:, 7] >= event[5])]
        if len(trial):
            np.testing.assert_allclose(trial[0, 2], width, atol=1.e-14, rtol=0.)
    return plan, calls


def verify_unconditional(pilot, arc, initial, ref, baseline):
    """Пересчитывает принятые состояния опыта с постоянно повторяемой начальной шириной."""
    case = pilot / ALWAYS / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['SearchSeconds'] == 240
    assert passport['PreferRecentStockWidth'] and not passport.get('RecentWidthRequiresRejection', False)
    assert passport['Strength'][51] == 'TimeOut'
    assert all(value is None for value in [*passport['Strength'][37:44], passport['Strength'][50]])
    assert not (case / 'TestColdWindowHandoff.csv').exists()
    fields = WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields[:14], baseline[:14])
    assert len(fields) == 599
    np.testing.assert_allclose(np.diff(fields[13:590, 1]), .0375, atol=1.e-9, rtol=0.)
    np.testing.assert_allclose(max(fields[:, 1]), 23.1927851046573, atol=1.e-10, rtol=0.)
    _, section, law, dense, offset, direction, _ = arc['PAIR']['VECTOR']['prepare'](initial, ref)
    for row in fields:
        fraction, factor, *coordinates = row
        field = np.array(coordinates)
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, fraction * offset + factor * direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        arc['CHECK']['take'](section, law, dense, field)
    verify_scheduled_widths(case)
    print(f'Постоянный приоритет: {len(fields)} полей, максимум λ = {max(fields[:, 1]):.9f}.', flush=True)


def verify_after_rejection(pilot, arc, state, baseline):
    """Проверяет выбранные деления после отказа и продолжение принятой контрольной ветви."""
    case = pilot / AFTER_REJECTION / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['PreferRecentStockWidth'] and passport['RecentWidthRequiresRejection']
    fields, rows, status = WINDOW['verify_vba_case'](
        arc, state, pilot, AFTER_REJECTION, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'TimeOut' and len(rows) == 37
    np.testing.assert_array_equal(fields[:len(baseline)], baseline[:len(fields)])
    plan, calls = verify_scheduled_widths(case)
    np.testing.assert_array_equal(plan[:, [0, 4]], [[42., 1.], [43., 2.], [45., 1.], [46., 2.]])
    assert all(np.any((calls[:, 0] == index - 1.) & (calls[:, 6] == 0.)) for index in plan[:, 0])
    steps = np.loadtxt(case / 'TestFieldSteps.tsv', delimiter='\t', ndmin=2)
    np.testing.assert_allclose(steps[:, 3], fields[steps[:, 1].astype(int) - 1, 1], atol=1.e-10, rtol=0.)
    assert not (case / 'TestStockPhaseFallback.tsv').exists()
    verify_stock_work(case)
    print(f'Приоритет после отказа: {status}, до поля 48 {steps[-1, 6]:.3f} с, '
          f'последнее использование предела {rows[-1, 6]:.6%}.', flush=True)
    return fields


def verify_after_peak(pilot, arc, state, baseline):
    """Подтверждает неизменную ветвь до пика и отклик материалов при совместном применении."""
    case = pilot / AFTER_PEAK / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['RecentWidthRequiresRejection'] and passport['DefectGrowthAfterPeakOnly']
    fields, rows, status = WINDOW['verify_vba_case'](
        arc, state, pilot, AFTER_PEAK, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'TimeOut' and len(rows) == 38
    np.testing.assert_array_equal(fields[:len(baseline)], baseline)
    resumed = pilot / 'HollowTailDefectGrowth20261220' / 'Cases/full-34-1/TestAcceptedBranch.bin'
    np.testing.assert_array_equal(fields, WINDOW['read_field_trace'](resumed)[:len(fields)])
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 5], rows[-1, 6]],
                               [137.575861186031, 131.549968448976, .90361603775598], atol=1.e-10, rtol=0.)
    verify_stock_work(case)
    stages = np.loadtxt(case / 'TestDefectStages.csv', delimiter=',', ndmin=2)
    tail = stages[np.isclose(stages[:, 2], 41.7771207575932, atol=1.e-10, rtol=0.)]
    np.testing.assert_array_equal(tail[1:, 1], [.25, .5, .875, 1.])
    assert rows[-1, 0] == 85. and tail[-1, 7] == 1.
    print(f'Обе поправки: {status}, последнее использование предела {rows[-1, 6]:.6%}.', flush=True)
    return fields


def verify_memory(pilot, arc, state, baseline, label):
    """Проверяет дополнительный выбор ширины и равновесия непрерывного холодного поиска."""
    case = pilot / label / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['RecentWidthRejectionLookback'] == 2 and passport['DefectGrowthAfterPeakOnly']
    fields, rows, status = WINDOW['verify_vba_case'](
        arc, state, pilot, label, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'OK' and len(rows) == 41
    np.testing.assert_array_equal(fields[:len(baseline)], baseline[:len(fields)])
    resumed = pilot / 'HollowTailDefectGrowth20261220' / 'Cases/full-34-1/TestAcceptedBranch.bin'
    np.testing.assert_array_equal(fields, WINDOW['read_field_trace'](resumed))
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 5], rows[-1, 6]],
                               [137.575861186031, 129.991012536085, .993896601699657], atol=1.e-10, rtol=0.)
    verify_stock_work(case, matrices=265, residuals=660)
    plan, _ = verify_scheduled_widths(case)
    np.testing.assert_array_equal(plan[:, [0, 4]], [[42., 1.], [43., 2.], [45., 1.], [46., 2.], [47., 1.]])
    assert not (case / 'TestStockPhaseFallback.tsv').exists()
    print(f'Память на два шага: {status}, максимум λ = {max(fields[:, 1]):.9f}, '
          f'последнее использование предела {rows[-1, 6]:.6%}.', flush=True)
    return fields


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], P['ARCHIVE'], ECONOMY['SECANT']['ARCHIVE'],
                        ECONOMY['ARCHIVE'], STOCK['ARCHIVE'], WARM, ARCHIVE):
            NATIVE['load_runs'](root, archive)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        arc = PREPARE['load_group_code'](root / 'Checks')['ARC']
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        case = pilot / STOCK['CACHE'] / 'Cases/full-34-1'
        baseline = WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin')
        guarded = verify_after_rejection(pilot, arc, arc['original_history'](initial, ref, 48), baseline)
        combined = verify_after_peak(pilot, arc, arc['original_history'](initial, ref, 48), guarded)
        first = verify_memory(pilot, arc, arc['original_history'](initial, ref, 48), combined, MEMORY)
        verify_memory(pilot, arc, arc['original_history'](initial, ref, 48), first, MEMORY_REPEAT)
        verify_unconditional(pilot, arc, initial, ref, baseline)


if __name__ == '__main__':
    main()
