"""ДЛЯ ТЕСТОВ. Сверяет холодный поворот кругового расчёта и короткие равновесия."""

import csv
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


BRANCH = run_path(str(Path(__file__).with_name('Test-CoupledASDCircleBranchChoice.py')))
GUIDE, NATIVE = BRANCH['GUIDE'], BRANCH['NATIVE']
ARCHIVE = Path('tests/fixtures/CoupledStandardCircleColdTurn20261219.zip')
PROBES = ('Circle49LocalTurnCold20261219', 'Circle49LocalTurnMetricCold20261219',
          'Circle49LocalTurnRectangularCold20261219')
PREFIX = 42
HANDOFF = 'Circle49CompressionHandoffCold20261219'
WITNESS = 'Circle49CompressionHandoffPeakWitness20261219'


def verify_excel_controls(root, baseline):
    """Проверяет восстановление штатной ветви после отклонения локальных проб."""
    for folder in PROBES:
        cases = root / folder / 'Cases'
        outcomes = GUIDE['read'](cases / 'Latest.json')
        assert {row['mode'] for row in outcomes} == {'full', 'peak'}
        for outcome in outcomes:
            mode = outcome['mode']
            case = cases / f'{mode}-49-1'
            raw = GUIDE['read'](case / 'InputToResults.json')
            proof = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
            assert proof['Compiled'] and not proof['ProductionChanged']
            assert raw['source'].lower() == proof['WorkbookSHA256'].lower()
            assert raw['mask'] == 49 and raw['geometryFixture'] == 'Circle' and raw['full'] == (mode == 'full')
            assert raw['actualForcePointCount'] == 100 and raw['compressionLimit'] == .0035
            states = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
            np.testing.assert_array_equal(states, baseline[:len(states)])
            with (case / 'TestLocalPhaseAtTurn.csv').open(encoding='ascii', newline='') as stream:
                attempts = np.asarray(list(csv.reader(stream)), dtype=np.float64)
            assert attempts.shape == (3, 11) and np.all(attempts[:, 0] == PREFIX)
            assert np.all(attempts[:, 5] == 0) and np.all(np.diff(attempts[:, 10]) > 0)
            np.testing.assert_allclose(attempts[:, 1:3], np.tile(baseline[PREFIX-1:PREFIX+1, 1], (3, 1)),
                                       atol=1.e-11, rtol=0.)
            if folder == PROBES[0]:
                assert np.all(attempts[:, 6] == attempts[0, 6])
            else:
                np.testing.assert_allclose(attempts[:, 6] / attempts[0, 6], [1., .5, .25],
                                           atol=1.e-12, rtol=0.)
            if mode == 'full':
                assert len(states) == len(baseline) and states[-1, 1] == 0.
                assert outcome['status'] == 'NumFail' and not outcome['confirmed']
                assert raw['strength'][2][37:44] == [None] * 7
            else:
                assert len(states) == 44 and outcome['status'] == 'OK' and outcome['confirmed']
                assert outcome['factor'] == max(baseline[:, 1])
        print(f'{folder}. Полный и быстрый режимы восстановили исходные поля.')


def verify_subdivision(root, engine, reference):
    """Воспроизводит найденные короткие шаги по той же исходной материальной истории."""
    case = root / BRANCH['ORIGIN']
    raw, *inputs = engine['A']['PAIR']['load_states'](case, reference, PREFIX)
    assert raw['mask'] == 49 and raw['full'] and raw['geometryFixture'] == 'Circle'
    initial = float(inputs[-1][-1, 1])
    recorded = GUIDE['read'](root / 'Independent/CircleLocalTurnPhaseMinimax20261219.json')
    assert recorded['stop'] == 'steps' and len(recorded['runs']) == 25
    for trials in recorded['runs']:
        retained = trials[-1]
        assert retained['accepted'] and not any(row['accepted'] for row in trials[:-1])
        model = engine['T']['model'](inputs)
        BRANCH['verify_independent_state'](engine['A'], model, retained)
        inputs = engine['A']['commit'](inputs, retained)
    accepted = [trial[-1] for trial in recorded['runs']]
    assert np.all(np.diff([initial, *[row['factor'] for row in accepted]]) < 0.)
    assert max(row['concrete'] for row in accepted) < .66
    print(f'Независимо проверено 25 коротких состояний. Последнее λ = {accepted[-1]["factor"]:.6f}.')


def verify_two_directions(root, engine, reference):
    """Сверяет два допустимых промежуточных поля на общей истории без принятия проб."""
    origin = root / BRANCH['ORIGIN']
    raw, *inputs = engine['A']['PAIR']['load_states'](origin, reference, PREFIX)
    assert raw['mask'] == 49 and raw['geometryFixture'] == 'Circle'
    model = engine['T']['model'](inputs)
    samples = GUIDE['read'](root / 'Independent/CircleColdTurnMinimax.json')
    candidates = [row for row in samples if row['admitted'] and row['fraction'] == .75]
    assert {row['label'] for row in candidates} == {'normal', 'compression'}
    anchor = inputs[-1][-1, 1]
    for row in candidates:
        field = model.coordinates(row['field'], row['factor'])
        replay = engine['A']['inspect'](model, field)
        assert max(*replay['equilibrium'].values(), replay['concrete'], replay['longitudinal'], replay['hoop']) <= 1.
        assert (replay['factor'] < anchor) == (row['label'] == 'normal')
        print(f'Промежуточное состояние {row["label"]}. λ = {replay["factor"]:.6f}.')


def verify_handoff(root, engine, reference):
    """Сверяет самостоятельно достигнутое сжатие и отдельную проверку максимума."""
    audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
    first = root / HANDOFF / 'Cases/full-49-1'
    base, = GUIDE['read'](first.parent / 'Latest.json')
    assert base['status'] == 'NumFail' and not base['confirmed']
    states, material = GUIDE['CTRL']['verify_material'](first, reference, audit)
    assert len(states) == 113 and np.argmax(states[:, 1]) + 1 == 68
    proven = GUIDE['SENS']['DATA']['ORDER']['fields'](root / 'Circle49PeakPhaseAligned20261219/Cases/full-49-1')
    np.testing.assert_array_equal(states[:111], proven[:111])
    _, *inputs = engine['A']['PAIR']['load_states'](first, reference, len(states) - 1)
    model = engine['T']['model'](inputs)
    final = model.coordinates(states[-1, 2:], states[-1, 1])
    state = engine['A']['inspect'](model, final)
    assert state['point'] == 2 * model.s.nc + 135 and .998 < state['concrete'] <= 1.
    np.testing.assert_allclose(state['concrete'], material[-1][0], atol=1.e-10, rtol=0.)
    score = engine['assess'](model, final, state['point'] - 1)
    assert 0. < score['ratio'] <= .02
    report = (first / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Материальное ограничение после максимума' in report
    assert 'Погрешность охватывает заданную нагрузку' in report
    print(f'Холодное окончание λ = {state["factor"]:.6f}, сжатие {state["concrete"]:.6%}, оценка {score["ratio"]:.6%}.')
    second = root / WITNESS / 'Cases/full-49-1'
    proof, = GUIDE['read'](second.parent / 'Latest.json')
    raw = GUIDE['read'](second / 'InputToResults.json')
    np.testing.assert_array_equal(states, GUIDE['SENS']['DATA']['ORDER']['fields'](second))
    with (second / 'TestMaterialPeakSupport.csv').open(encoding='ascii', newline='') as stream:
        support, = csv.reader(stream)
    assert support[0] == '63' and support[4] == '1'
    assert proof['status'] == 'OK' and proof['confirmed'] and 0. < proof['seconds'] < 240.
    maximum = max(states[:, 1])
    assert raw['strength'][2][37] == proof['factor'] == maximum
    expected = np.asarray(raw['loadsAtPoint']) * [maximum, 1., 1., 1., maximum, maximum]
    np.testing.assert_allclose(proof['efforts'], expected, atol=1.e-9, rtol=0.)
    curve = BRANCH['STOCK']['chart'](second)
    np.testing.assert_allclose(curve[:, 1], states[:, 1], atol=1.e-10, rtol=0.)
    lower = float(support[2]) - float(support[3])
    assert lower > 1. and (maximum - lower) / maximum < .02
    print(f'Максимум λ = {maximum:.6f}, нижняя граница λ = {lower:.6f}.')
    fast = root / HANDOFF / 'FastControl/peak-49-1'
    timed, = GUIDE['read'](fast.parent / 'Latest.json')
    assert timed['budget'] == 120 and timed['status'] == 'TimeOut' and not timed['confirmed']
    stopped = GUIDE['SENS']['DATA']['ORDER']['fields'](fast)
    assert PREFIX < len(stopped) < len(states)
    np.testing.assert_array_equal(stopped, states[:len(stopped)])
    with (fast / 'TestPhaseOnly.csv').open(encoding='ascii', newline='') as stream:
        retained = [row for row in csv.reader(stream) if row[3] == '1']
    assert retained
    for row in retained:
        np.testing.assert_allclose(float(row[5]), states[int(row[0]), 1], atol=1.e-11, rtol=0.)
    print('Тот же переход в быстром режиме завершился по времени. Сохранённые поля совпали с полной ветвью.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        reference = root / 'Singles/Circle/full/Tplus'
        NATIVE['load_runs'](root, BRANCH['ARCHIVE'])
        NATIVE['load_runs'](root, Path('tests/fixtures/CoupledStandardCirclePeakSupport20261219.zip'))
        NATIVE['load_runs'](root, ARCHIVE)
        baseline = GUIDE['SENS']['DATA']['ORDER']['fields'](root / BRANCH['ORIGIN'])
        verify_excel_controls(root, baseline)
        verify_subdivision(root, engine, reference)
        verify_two_directions(root, engine, reference)
        verify_handoff(root, engine, reference)


if __name__ == '__main__':
    main()
