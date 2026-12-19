"""ДЛЯ ТЕСТОВ. Сверяет повторы касательной и рост шага вспомогательных уравнений ASD."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


STOCK = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowStockProfile.py')))
P, BASE, PREPARE, NATIVE, GUIDE, WINDOW = (STOCK[key] for key in ('P', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE', 'WINDOW'))
ECONOMY = STOCK['ECONOMY']
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowCorrectionEconomy20261220.zip')
PROFILE = 'HollowColdTangentReuseProfile20261220'
TAIL = 'HollowTailDefectGrowth20261220'
COLD = 'HollowColdDefectGrowth20261220'
BOUND = 'HollowDefectBoundFrom65_20261220'
HOOP = ('растяжения хомута', 'hoop')


def verify_tangent_reuse(pilot, arc, state):
    """Сверяет обычный конец префикса и точные совпадения читающих сборок."""
    fields, _, status = WINDOW['verify_vba_case'](arc, state, pilot, PROFILE, 48, 120, cold=True)
    assert status == 'TimeOut'
    reference = pilot / STOCK['PROFILE'] / 'Cases/full-34-1/TestAcceptedBranch.bin'
    np.testing.assert_array_equal(fields, WINDOW['read_field_trace'](reference))
    case = pilot / PROFILE / 'Cases/full-34-1'
    STOCK['verify_profile'](case, fields)
    rows = np.loadtxt(case / 'TestTangentReuse.tsv', delimiter='\t', ndmin=2)
    assert np.all(np.diff(rows, axis=0) >= 0.)
    np.testing.assert_array_equal(rows[-1, :7], [48., 359., 49., 1., 0., 0., 0.])
    assert 0. < rows[-1, 7] and 0. <= rows[-1, 8]
    print(f'{int(rows[-1, 2])} штатных повторов и один дополнительный, занявший {rows[-1, 7]:.3f} с.')


def verify_tail(pilot, arc, state):
    """Воспроизводит конечное равновесие и сравнивает особо дорогую фазовую поправку."""
    fields, rows, status = WINDOW['verify_vba_case'](arc, state, pilot, TAIL, 81, 60, ending_material=HOOP)
    reference_case = pilot / ECONOMY['GROWTH_TAIL'] / 'Cases/full-34-1'
    reference = WINDOW['read_field_trace'](reference_case / 'TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields[:85], reference[:85])
    assert status == 'OK' and len(rows) == 8
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 5], rows[-1, 6]],
                               [137.575861186031, 129.991012536085, .993896601699657], atol=1.e-10, rtol=0.)
    reference_rows = np.loadtxt(reference_case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    original_time = reference_rows[4, 11] - reference_rows[3, 11]
    new_time = rows[4, 11] - rows[3, 11]
    assert rows[-1, 11] < reference_rows[-1, 11] and new_time < original_time
    for folder, expected_stages in ((reference_case, [.25, .625, .4375, .71875, 1.]),
                                    (pilot / TAIL / 'Cases/full-34-1', [.25, .5, .875, 1.])):
        stages = np.loadtxt(folder / 'TestDefectStages.csv', delimiter=',', ndmin=2)
        sequence = stages[np.isclose(stages[:, 2], 41.7771207575932, atol=1.e-10, rtol=0.)]
        np.testing.assert_array_equal(sequence[1:, 1], expected_stages)
        assert sequence[1, 6] == 14. and sequence[-1, 7] == 1.
    print(f'Поправка после поля 85: {original_time:.3f} → {new_time:.3f} с. '
          f'Материальное окончание: {rows[-1, 11]:.3f} с.')


def verify_cold(pilot, arc, state):
    """Проверяет все равновесия холодного опыта с тем же критерием остановки."""
    fields, rows, status = WINDOW['verify_vba_case'](arc, state, pilot, COLD, 48, 240, cold=True, ending_material=HOOP)
    reference = pilot / STOCK['CACHE'] / 'Cases/full-34-1/TestAcceptedBranch.bin'
    control = WINDOW['read_field_trace'](reference)
    assert status == 'TimeOut' and len(rows) == 28
    np.testing.assert_array_equal(fields[:48], control[:48])
    assert not np.array_equal(fields[48], control[48])
    np.testing.assert_allclose([fields[48, 1], max(fields[:, 1]), rows[-1, 6]],
                               [119.989879733744, 136.814571509139, .598656883319006], atol=1.e-10, rtol=0.)
    print(f'Холодный опыт: {status}, максимум {max(fields[:, 1]):.9f}, использование материала {rows[-1, 6]:.6%}.')
    return fields


def verify_bound(pilot, arc, state, cold_fields):
    """Проверяет границу невязки прежнего прогноза при увеличении снятой доли."""
    fields, rows, status = WINDOW['verify_vba_case'](arc, state, pilot, BOUND, 65, 55, ending_material=HOOP)
    np.testing.assert_array_equal(fields[:65], cold_fields[:65])
    assert status == 'TimeOut' and len(rows) == 4
    case = pilot / BOUND / 'Cases/full-34-1'
    rejected = np.loadtxt(case / 'TestDefectExtrapolation.csv', delimiter=',', ndmin=2)
    reached, target, previous_norm, original_norm, upper, predicted = rejected.T
    assert np.all(target > reached) and np.all(predicted > upper)
    np.testing.assert_allclose(upper, previous_norm + (target - reached) * original_norm, atol=1.e-10, rtol=0.)
    stages = np.loadtxt(case / 'TestDefectStages.csv', delimiter=',', ndmin=2)
    assert len(rejected) == 5
    for boundary in rejected[:-1]:
        consumed = stages[(stages[:, 0] > 0) & (stages[:, 1] == boundary[1]) &
                          np.isclose(stages[:, 2], boundary[3], rtol=0., atol=1.e-10)]
        assert len(consumed) == 1 and consumed[0, 3] <= boundary[4] + 1.e-10
    # Последнее отклонение записано до истечения срока внутри начальной сборки стадии.
    assert not np.any((stages[:, 0] > 0) & (stages[:, 1] == rejected[-1, 1]) &
                      np.isclose(stages[:, 2], rejected[-1, 3], rtol=0., atol=1.e-10))
    first = stages[2]
    np.testing.assert_allclose([predicted[0], upper[0], first[3]],
                               [122.438564327293, 35.8128354078072, 35.7775589969024], atol=1.e-10, rtol=0.)
    assert first[6] == 7. and first[7] == 1.
    print(f'Отклонено экстраполяций: {len(rejected)}. Невязка на первой стадии: {predicted[0]:.3f} → {first[3]:.3f}.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], P['ARCHIVE'], ECONOMY['SECANT']['ARCHIVE'],
                        ECONOMY['ARCHIVE'], STOCK['ARCHIVE'], ARCHIVE):
            NATIVE['load_runs'](root, archive)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        arc = PREPARE['load_group_code'](root / 'Checks')['ARC']
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        verify_tangent_reuse(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_tail(pilot, arc, arc['original_history'](initial, ref, 48))
        cold_fields = verify_cold(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_bound(pilot, arc, arc['original_history'](initial, ref, 48), cold_fields)


if __name__ == '__main__':
    main()
