"""ДЛЯ ТЕСТОВ. Сверяет профиль штатных шагов и опыт повторного использования невязки."""

import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


ECONOMY = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowPhaseEconomy.py')))
P, BASE, PREPARE, NATIVE, GUIDE, WINDOW = (ECONOMY[key] for key in ('P', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE', 'WINDOW'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowStockProfile20261220.zip')
PROFILE = 'HollowColdStockProfile20261220'
CACHE = 'HollowColdStockResidualCache20261220'


def verify_profile(case, fields):
    """Привязывает времена обычных и направляемых поправок к принятым физическим шагам."""
    steps = np.loadtxt(case / 'TestFieldSteps.tsv', delimiter='\t', ndmin=2)
    calls = np.loadtxt(case / 'TestFieldCorrection.tsv', delimiter='\t', ndmin=2)
    np.testing.assert_array_equal(steps[:, 0] + 1., steps[:, 1])
    assert steps[-1, 1] == 48. and np.all(steps[:, 4] == -1.)
    np.testing.assert_allclose(steps[:, 3], fields[steps[:, 1].astype(int) - 1, 1], atol=1.e-10, rtol=0.)
    assert np.all(calls[:, 9:13] >= 0.) and np.all(calls[:, 7] <= calls[:, 8])
    for step in steps:
        rows = calls[calls[:, 0] == step[0]]
        assert np.all(rows[:, 7] >= step[5]) and np.all(rows[:, 8] <= step[6])
    expensive = steps[steps[:, 0] >= 42.]
    corrections = calls[calls[:, 0] >= 42.]
    assert len(expensive) == 6 and len(corrections) == 23
    rejected = corrections[corrections[:, 6] == 0.]
    assert len(rejected) == 17 and np.all(corrections[:, 11:13] == 0.)
    elapsed = np.sum(expensive[:, 6] - expensive[:, 5])
    rejected_time = np.sum(rejected[:, 8] - rejected[:, 7])
    ordinary, guided = np.sum(corrections[:, 9:11], axis=0)
    assert rejected_time <= elapsed and ordinary + guided <= elapsed
    handoff = np.loadtxt(case / 'TestColdWindowHandoff.csv', delimiter=',')
    assert handoff[0] == 48. and handoff[-1] >= steps[-1, 6]
    np.testing.assert_allclose(handoff[1], fields[47, 1], atol=1.e-10, rtol=0.)
    print(f'{case.parents[1].name}. Переход на {handoff[-1]:.3f} с. '
          f'Шесть шагов: {elapsed:.3f} с, отклонённые коррекции: {rejected_time:.3f} с, '
          f'обычные: {ordinary:.3f} с, направляемые: {guided:.3f} с.')
    return calls


def verify_cache(case):
    """Читает счётчики сборки и проверяет частоту точных повторов невязки до смены фазы."""
    counters = {}
    for line in (case / 'TestStockCounters.tsv').read_text(encoding='ascii').splitlines():
        index, text = line.split('\tTEST_PROFILE: ', maxsplit=1)
        counters[int(index)] = dict((key, float(value)) for key, value in
                                    (pair.split('=') for pair in text.split('; ')))
    last = counters[48]
    assert last['matrix_calls'] == 372. and last['residual_calls'] == 1088.
    assert last['matrix_s'] > last['residual_s'] > 0.
    hits = np.loadtxt(case / 'TestForceResidual.tsv', delimiter='\t', ndmin=2)
    assert np.all(np.diff(hits[:, 4:8], axis=0) >= 0.)
    phase_start = np.flatnonzero(np.isclose(hits[:, 1], 113.673807933337, rtol=0., atol=1.e-10))
    assert len(phase_start) and phase_start[0] > 0
    reads, reused, from_tangent, checked, lookup = hits[phase_start[0] - 1, 4:]
    assert reads > reused >= from_tangent > 0. and checked == 0. and lookup >= 0.
    print(f'К переходу: сборка матрицы {last["matrix_s"]:.3f} с, сборка невязки {last["residual_s"]:.3f} с. '
          f'Невязка использована повторно в {int(reused)} из {int(reads)} отслеживаемых обращений.')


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
        compared = {}
        for label, budget in ((PROFILE, 125), (CACHE, 240)):
            case = pilot / label / 'Cases/full-34-1'
            passport = json.loads((case / 'NativeRun.json').read_text(encoding='utf-8-sig'))
            assert passport['ProfileStockField'] and passport.get('ReuseStockResidual', False) == (label == CACHE)
            fields, rows, status = WINDOW['verify_vba_case'](
                arc, arc['original_history'](initial, ref, 48), pilot, label, 48, budget, cold=True)
            assert status == 'TimeOut'
            compared[label] = fields, verify_profile(case, fields)
            if label == CACHE:
                assert len(rows) == 36
                np.testing.assert_allclose([max(fields[:, 1]), rows[-1, 6]],
                                           [137.575861186031, .840151101808997], atol=1.e-10, rtol=0.)
        baseline_fields, baseline_calls = compared[PROFILE]
        cached_fields, cached_calls = compared[CACHE]
        np.testing.assert_array_equal(cached_fields[:len(baseline_fields)], baseline_fields)
        np.testing.assert_array_equal(cached_calls[:, :7], baseline_calls[:, :7])
        control = pilot / ECONOMY['GROWTH_COLD'] / 'Cases/full-34-1/TestAcceptedBranch.bin'
        reference = WINDOW['read_field_trace'](control)
        assert len(cached_fields) == len(reference) + 3
        np.testing.assert_array_equal(cached_fields[:len(reference)], reference)
        verify_cache(pilot / CACHE / 'Cases/full-34-1')


if __name__ == '__main__':
    main()
