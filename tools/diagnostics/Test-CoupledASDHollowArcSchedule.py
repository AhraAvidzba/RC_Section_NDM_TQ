"""ДЛЯ ТЕСТОВ. Сверяет порядок поправок, перенос прогноза и нижнюю опору пика ASD."""

from pathlib import Path
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory

import numpy as np


ECONOMY = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowPhaseEconomy.py')))
P, BASE, PREPARE, NATIVE, GUIDE, WINDOW = (ECONOMY[key] for key in ('P', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE', 'WINDOW'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowArcSchedule20261220.zip')
INTERLEAVED = 'HollowColdInterleavedArc20261220'
COMPARED = 'HollowArcPeakPhasesFrom81'
SUPPORTED = 'HollowArcPeakSupportFieldFrom81'
RETAINED = 'HollowColdRetainedArcSeed20261220'


def verify_interleaving(pilot, arc, state):
    """Проверяет все принятые поля и очерёдность проб одного размера шага."""
    fields, rows, status = WINDOW['verify_vba_case'](arc, state, pilot, INTERLEAVED, 48, 240, cold=True)
    assert status == 'TimeOut' and len(rows) == 25
    np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 6]], [138.139961289979, .418527919176491],
                               atol=1.e-10, rtol=0.)
    case = pilot / INTERLEAVED / 'Cases/full-34-1'
    raw = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    for field, cut in set(map(tuple, raw[:, [0, 2]])):
        probes = raw[(raw[:, 0] == field) & (raw[:, 2] == cut)]
        np.testing.assert_array_equal(probes[:, 1], [3., 1., 4.][:len(probes)])
    control = WINDOW['read_field_trace'](pilot / ECONOMY['GROWTH_COLD'] / 'Cases/full-34-1/TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields[:51], control[:51])


def verify_retained_seed(pilot, arc, state):
    """Проверяет численный отказ при переносе существенно улучшенного, но не принятого прогноза."""
    fields, rows, status = WINDOW['verify_vba_case'](arc, state, pilot, RETAINED, 48, 240, cold=True)
    assert status == 'NumFail' and len(rows) == 0
    case = pilot / RETAINED / 'Cases/full-34-1'
    guesses = np.loadtxt(case / 'TestArcSeeds.csv', delimiter=',', ndmin=2)
    assert len(guesses) == 4 and np.all(guesses[:, 1] <= .5 * guesses[:, 0])
    np.testing.assert_allclose(guesses[0], [185.607101901659, 9.99862072161369], atol=1.e-10, rtol=0.)
    np.testing.assert_array_equal(fields, state[-2])


def verify_peak_phase(pilot, arc, state, label, check_support=False):
    """Воспроизводит материальное окончание и обе оценки чувствительности того же пикового поля."""
    fields, rows, status = WINDOW['verify_vba_case'](
        arc, state, pilot, label, 81, 60, ending_material=('растяжения хомута', 'hoop'))
    assert status == 'OK' and len(rows) == 8
    original = WINDOW['read_field_trace'](pilot / ECONOMY['GROWTH_TAIL'] / 'Cases/full-34-1/TestAcceptedBranch.bin')
    np.testing.assert_array_equal(fields, original)
    case = pilot / label / 'Cases/full-34-1'
    ordinal, factor, previous, incoming, selected, verified = np.loadtxt(case / 'TestPeakPhases.csv', delimiter=',')
    assert int(ordinal) == 1 + np.argmax(fields[:, 1]) and verified == 1.
    np.testing.assert_allclose([factor, previous, incoming, selected],
                               [137.575861186031, 6.72530123711735, 4.66199575533437, 4.66199575533437],
                               atol=1.e-10, rtol=0.)
    if check_support:
        return fields
    print(f'{label}. Неопределённость предыдущей фазы {previous / factor:.6%}, входящей {incoming / factor:.6%}.')


def verify_support_field(pilot, arc, state, fields):
    """Читает записанную нижнюю опору и пересчитывает её с принятым префиксом до пика."""
    case = pilot / SUPPORTED / 'Cases/full-34-1'
    log_index, error, lower = np.loadtxt(case / 'TestPeakSupport.csv', delimiter=',')
    raw = (case / 'TestPeakSupportField.bin').read_bytes()
    index, factor, degree = unpack_from('<idi', raw)
    field = np.frombuffer(raw, '<f8', offset=16)
    assert len(field) == degree == fields.shape[1] - 2
    assert index == log_index == 1 + np.argmax(fields[:, 1]) and factor == fields[index - 1, 1]
    np.testing.assert_allclose([error, lower], [2.48919890653478, factor - error], atol=1.e-10, rtol=0.)
    assert (factor - lower) / factor <= .02
    WINDOW['take_fields'](arc, state, fields[:index - 1])
    section, law, dense, offset, direction, _, _ = state
    checked = arc['CHECK']['verify_trial'](section, law, dense, field, offset + factor * direction)
    assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
    origin = law.coordinates(fields[index - 1, 2:])
    prior = law.coordinates(fields[index - 2, 2:])
    older = law.coordinates(fields[index - 3, 2:])
    move = law.coordinates(field) - origin
    phase = prior - older
    phase_error = (law.norm(phase + move)**2 - law.norm(phase)**2 - law.norm(move)**2) / (2. * law.norm(phase))
    assert 0. < law.norm(move) <= .15 * law.norm(origin - prior) + 1.e-10
    assert abs(phase_error) <= 1.e-8
    print(f'{SUPPORTED}. Подтверждена геометрия и равновесие опоры, нижняя граница λ = {lower:.9f}.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], P['ARCHIVE'], ECONOMY['SECANT']['ARCHIVE'], ECONOMY['ARCHIVE'], ARCHIVE):
            NATIVE['load_runs'](root, archive)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        arc = PREPARE['load_group_code'](root / 'Checks')['ARC']
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        verify_interleaving(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_retained_seed(pilot, arc, arc['original_history'](initial, ref, 48))
        verify_peak_phase(pilot, arc, arc['original_history'](initial, ref, 48), COMPARED)
        fields = verify_peak_phase(pilot, arc, arc['original_history'](initial, ref, 48), SUPPORTED, check_support=True)
        verify_support_field(pilot, arc, arc['original_history'](initial, ref, 48), fields)


if __name__ == '__main__':
    main()
