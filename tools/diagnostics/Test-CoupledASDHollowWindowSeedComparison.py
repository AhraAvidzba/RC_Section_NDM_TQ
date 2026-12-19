"""ДЛЯ ТЕСТОВ. Сверяет прогнозы и равновесия локальной оконной поправки ASD."""

from pathlib import Path
import re
from runpy import run_path
from struct import iter_unpack, unpack_from
from tempfile import TemporaryDirectory

import numpy as np


TEST = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowCold48Directions.py')))
WINDOW, PROGRESS, BASE, PREPARE, NATIVE, GUIDE = (TEST[value] for value in (
    'WINDOW', 'PROGRESS', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE'))
PROOF = Path('tests/fixtures/CoupledStandardHollowWindowSeedComparison_20261219.zip')


def read_norms(folder):
    """Связывает первую и последнюю оценки одной поправки с её номером."""
    text = (folder / 'TestWindowSeedMethod.tsv').read_text(encoding='cp1251')
    pattern = r'(?m)^(\d+)\t[^\r\n]*норма начальная ([.\dE+-]+); лучшая ([.\dE+-]+)'
    return {int(i): (float(first), float(last)) for i, first, last in re.findall(pattern, text)}


def verify_run(pilot, label, arc, state, protected):
    """Повторяет каждую проверку материала и всех усилий без принятия проб."""
    section, law, dense, offset, direction, prefix, _ = state
    case = pilot / label / 'Cases/full-34-1'
    source = pilot / label / 'docs/regression'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['ProbeSeeds'] and passport['SearchSeconds'] == 240
    assert passport.get('ProtectMaterialFaces', False) == protected and passport['PhaseCalls'] == 160
    np.testing.assert_array_equal(WINDOW['read_field_trace'](source / 'CondensedPrefix.bin'), prefix)
    np.testing.assert_array_equal(WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin'), prefix)
    assert passport['Strength'][29] == 'OK'
    assert all(value is None for value in [*passport['Strength'][37:44], passport['Strength'][50]])
    counts = np.loadtxt(case / 'TestWindowSeedComparison.csv', delimiter=',', ndmin=2)
    assert counts.shape[1] == 12 and len(counts) <= 14 and np.all(np.diff(counts[:, -1]) >= 0.)
    np.testing.assert_array_equal(counts[:, 0], np.arange(1, len(counts)+1))
    measures = read_norms(case)
    for first, last in measures.values():
        assert 0. <= last <= first + 1.e-10
    size = prefix.shape[1]-2
    anchor = prefix[-1, 2:]
    package = (source / 'WindowSeedWitnesses.bin').read_bytes()
    assert unpack_from('<ii', package) == (2, size)
    witnesses = np.frombuffer(package[8:], '<f8').reshape((2, size+1))
    forecasts = TEST['read_probes'](case, size, 'TestPhasePredictions.bin')
    accepted = {i: (factor, np.array(field)) for i, factor, *field in iter_unpack(
        '<id'+'d'*size, (case / 'TestWindowSeedFields.bin').read_bytes())}
    assert set(accepted) == set(counts[counts[:, 5] == 1., 0].astype(int))
    assert len(forecasts) in (len(counts), len(counts)+1)
    for row in counts:
        index, witness, share, width, guess, ready, factor, use, error, length, advance, _ = row
        index = int(index)
        expected, tensors = forecasts[index]
        seed, phase = tensors
        np.testing.assert_allclose(guess, expected, atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(phase @ (seed-anchor), width, atol=1.e-12, rtol=0.)
        control = witnesses[int(witness)-1]
        if share < 0.:
            assert ready == 1. and factor == guess
            np.testing.assert_array_equal(np.r_[expected, seed], control)
        elif share == 1.:
            np.testing.assert_array_equal(np.r_[expected, seed], control)
        if not ready:
            continue
        exact_factor, field = accepted[index]
        np.testing.assert_allclose(exact_factor, factor, atol=1.e-10, rtol=0.)
        confirmed = arc['CHECK']['verify_trial'](section, law, dense, field, offset+factor*direction)
        assert confirmed['accepted'] and max(confirmed['equilibrium'].values()) <= 1.
        np.testing.assert_allclose(max(confirmed[key] for key in ('concrete', 'hoop', 'longitudinal')),
                                   use, atol=1.e-8, rtol=0.)
        length_check = law.norm(law.coordinates(field)-law.coordinates(anchor))/1000.
        forward = phase @ (field-anchor)
        np.testing.assert_allclose([length_check, forward], [length, advance], atol=1.e-12, rtol=0.)
        assert .5*max(length, width) <= advance and length <= 2.*width and error <= 1.
    return counts, measures, forecasts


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
        arc = PREPARE['load_group_code'](root / 'Checks')['ARC']
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        control, base_norm, initial_fields = verify_run(pilot, 'HollowCold48WindowSeedComparison', arc,
                                                       arc['original_history'](initial, ref, 48), False)
        guarded, guarded_norm, guarded_seeds = verify_run(pilot, 'HollowCold48WindowSeedMaterial', arc,
                                                        arc['original_history'](initial, ref, 48), True)
        np.testing.assert_array_equal(control[:len(guarded), :5], guarded[:, :5])
        for index in guarded_seeds:
            np.testing.assert_array_equal(initial_fields[index][1], guarded_seeds[index][1])
        assert len(control) == 14
        np.testing.assert_array_equal(control[:, 5], [1, 0, 0, 1, 1, 0, 1, 1, 0, 0, 0, 0, 0, 1])
        assert base_norm[2][1] > 2. and base_norm[6][1] > 1.
        assert len(guarded) == 12 and guarded[-1, -1] == 240.
        np.testing.assert_array_equal(guarded[:, 5], [1, 0, 0, 1, 1, 1, 1, 1, 0, 0, 1, 0])
        assert 1. < guarded_norm[2][1] < base_norm[2][1]
        print(f'Контроль. {len(control)} проб, собственных поправок до равновесия {np.sum(control[:, 5])-2:.0f}.')
        print(f'Материальные грани. {len(guarded)} проб, подтверждённые номера {guarded[guarded[:, 5] == 1., 0].astype(int).tolist()}.')
        for index in (2, 6, 9):
            if index in guarded_norm:
                print(f'Проба {index}. Остаток {base_norm[index][1]:.6f} и {guarded_norm[index][1]:.6f} допуска.')


if __name__ == '__main__':
    main()
