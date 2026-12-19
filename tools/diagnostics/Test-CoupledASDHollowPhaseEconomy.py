"""ДЛЯ ТЕСТОВ. Сверяет фазовые переключения, итоговые поля и повторы базиса."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


SECANT = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowArcSecant.py')))
P, BASE, PREPARE, NATIVE, GUIDE, WINDOW = (SECANT[key] for key in ('P', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE', 'WINDOW'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowPhaseEconomy20261220.zip')
EARLY = 'HollowEarlyArcSecantFrom43'
COST = 'HollowColdCostWindowHandoff20261220'
GUIDED = 'HollowColdGuidedBeforeArc20261220'
REUSE = 'HollowArcCachedBasisFrom76'
WIDER = 'HollowArcCachedWiderFrom76'
CACHED_COLD = 'HollowColdCachedArcBasis20261220'
GROWTH_COLD = 'HollowColdPostPeakArcGrowth20261220'
GROWTH_TAIL = 'HollowArcGrowthTailFrom81'


def verify_early(pilot, arc, state):
    """Проверяет ширину от первых 43 полей и равновесие продолжения той же истории."""
    fields, rows, status = WINDOW['verify_vba_case'](arc, state, pilot, EARLY, 43, 180)
    law = state[1]
    coordinates = [law.coordinates(field) for field in fields[26:43, 2:]]
    width = np.median([law.norm(second - first) for first, second in zip(coordinates, coordinates[1:])])
    assert len(rows) == 18 and status == 'TimeOut'
    np.testing.assert_allclose([rows[0, 4] * 1000., rows[0, 5], max(fields[:, 1])],
                               [width, 102.703649216707, 133.564104388013], atol=1.e-10, rtol=0.)


def verify_cost(pilot, arc, state):
    """Сверяет порог стоимости и возврат к штатной ветви на отклонённой фазовой пробе."""
    fields, rows, status = WINDOW['verify_vba_case'](arc, state, pilot, COST, 48, 240, cold=True)
    case = pilot / COST / 'Cases/full-34-1'
    event = np.loadtxt(case / 'TestCostWindowHandoff.csv', delimiter=',', ndmin=2)
    steps = np.loadtxt(case / 'TestAdvanceTime.csv', delimiter=',', ndmin=2)
    rejected = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)[:2]
    assert event.shape == (1, 5) and status == 'TimeOut' and len(rows) == 35
    index, factor, typical, recent, when = event[0]
    assert index == 43 and recent >= 3. * typical > 0.
    before = steps[steps[:, 0] < index]
    costs = np.diff(np.r_[before[-10:, 3], when])
    np.testing.assert_allclose([typical, recent], [np.median(costs[:8]), min(costs[8:])], atol=.05, rtol=0.)
    resumed, = steps[steps[:, 0] == index]
    np.testing.assert_allclose(resumed[1], factor, atol=1.e-10, rtol=0.)
    assert resumed[3] >= rejected[-1, 11] > when
    np.testing.assert_array_equal(rejected[:, [0, 1, 3]], [[43., 2., 0.], [43., 1., 0.]])
    assert rows[0, 0] == 48. and rows[0, 5] > factor
    reference = WINDOW['read_field_trace'](pilot / SECANT['DIRECT'] / 'Cases/full-34-1/TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields, reference[:len(fields)])


def verify_guided(pilot, arc, state):
    """Проверяет равновесия при приоритете обычной поправки и ограниченном резерве."""
    fields, rows, status = WINDOW['verify_vba_case'](arc, state, pilot, GUIDED, 48, 240, cold=True)
    assert status == 'TimeOut' and len(rows) == 35 and np.count_nonzero(rows[:, 1] == 1.) == 33
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 6]], [137.19402187209, .454112262520985],
                               atol=1.e-10, rtol=0.)


def verify_reuse(pilot, arc, state):
    """Подтверждает механические поля и число сертифицированных повторов линейного решения."""
    fields, rows, status = WINDOW['verify_vba_case'](
        arc, state, pilot, REUSE, 76, 150, ending_material=('растяжения хомута', 'hoop'))
    original = WINDOW['read_field_trace'](pilot / SECANT['COLD'] / 'Cases/full-34-1/TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields[:76], original)
    assert status == 'OK' and len(rows) == 35
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 5], rows[-1, 6]],
                               [137.318332921856, 129.67635625638, .996660391444255], atol=1.e-10, rtol=0.)
    calls = np.loadtxt(pilot / REUSE / 'Cases/full-34-1/TestArcBasisReuse.csv', delimiter=',', ndmin=2)
    reused = calls[calls[:, 2] == 1.]
    assert len(calls) == 190 and len(reused) == 68 and np.all(reused[:, 0] > 0.)
    np.testing.assert_array_equal(reused[:, [1, 3]], np.tile([0., 1.], (68, 1)))


def verify_wider(pilot, arc, state):
    """Сверяет изменение ширины шагов и то же определяющее ограничение хомута."""
    fields, rows, status = WINDOW['verify_vba_case'](
        arc, state, pilot, WIDER, 76, 150, ending_material=('растяжения хомута', 'hoop'))
    original = WINDOW['read_field_trace'](pilot / SECANT['COLD'] / 'Cases/full-34-1/TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields[:76], original)
    assert status == 'OK' and len(rows) == 19 and max(rows[:, 4]) == .0005
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 5], rows[-1, 6]],
                               [137.318332921856, 129.838826916025, .997771400285674], atol=1.e-10, rtol=0.)


def verify_cached_cold(pilot, arc, state):
    """Подтверждает установленную нагрузку холодного расчёта до истечения времени."""
    fields, rows, status = WINDOW['verify_vba_case'](arc, state, pilot, CACHED_COLD, 48, 240, cold=True)
    assert status == 'TimeOut' and len(rows) == 40
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 6]], [137.575861186031, .6757576911266],
                               atol=1.e-10, rtol=0.)


def verify_growth_cold(pilot, arc, state):
    """Сверяет условия укрупнения, равновесия и причину остановки холодного расчёта."""
    fields, rows, status = WINDOW['verify_vba_case'](
        arc, state, pilot, GROWTH_COLD, 48, 240, cold=True, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'TimeOut' and len(rows) == 33 and max(rows[:, 4]) <= .0005 + 1.e-12
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 6]], [137.575861186031, .761029507089005],
                               atol=1.e-10, rtol=0.)
    wide = rows[rows[:, 4] > .00025 + 1.e-12]
    assert len(wide) == 13
    first_wide = int(wide[0, 0])
    control = WINDOW['read_field_trace'](pilot / CACHED_COLD / 'Cases/full-34-1/TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields[:first_wide], control[:first_wide])
    for row in wide:
        index = int(row[0])
        peak = max(fields[:index, 1])
        # Источник контрольной книги задаёт относительный допуск пика 2 %.
        assert peak - max(fields[index-2:index, 1]) >= .02 * peak - 1.e-10
    print(f'{GROWTH_COLD}. {len(wide)} принятых укрупнённых шагов, '
          f'последнее использование предела {rows[-1, 6]:.6%}, статус {status}.')


def verify_growth_tail(pilot, arc, state):
    """Проверяет материальное окончание при продолжении холодной истории."""
    fields, rows, status = WINDOW['verify_vba_case'](
        arc, state, pilot, GROWTH_TAIL, 81, 60, ending_material=('растяжения хомута', 'hoop'))
    initial = WINDOW['read_field_trace'](pilot / GROWTH_COLD / 'Cases/full-34-1/TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields[:81], initial)
    assert status == 'OK' and len(rows) == 8
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 5], rows[-1, 6]],
                               [137.575861186031, 129.658832915857, .994968212362731], atol=1.e-10, rtol=0.)


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], P['ARCHIVE'], SECANT['ARCHIVE'], ARCHIVE):
            NATIVE['load_runs'](root, archive)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        arc = PREPARE['load_group_code'](root / 'Checks')['ARC']
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        verify_early(pilot, arc, arc['original_history'](initial, ref, 43))
        verify_cost(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_guided(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_reuse(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_wider(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_cached_cold(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_growth_cold(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_growth_tail(pilot, arc, arc['original_history'](initial, ref, 48))


if __name__ == '__main__':
    main()
