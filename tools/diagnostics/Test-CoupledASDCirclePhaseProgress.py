"""ДЛЯ ТЕСТОВ. Сверяет повторное использование невязки, короткую и минимакс-поправки."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


PHASE = run_path(str(Path(__file__).with_name('Test-CoupledASDCirclePhaseCost.py')))
GUIDE, NATIVE, CASE, PREFIX = (PHASE[key] for key in ('GUIDE', 'NATIVE', 'CASE', 'PREFIX'))
ARCHIVE = Path('tests/fixtures/CoupledStandardCirclePhaseProgress20261219.zip')
CACHE = 'Circle49PhaseCachedResidual20261219'
SHORT = 'Circle49PhaseShortFirst20261219'
MINIMAX = 'Circle49PhaseMinimaxRescue20261219'
SHORT_COLD = 'Circle49PhaseShortCold20261219'
MINIMAX_COLD = 'Circle49PhaseMinimaxCold20261219'


def verify_contraction(case, costs):
    """Сопоставляет улучшение в пределах попытки с номером контекста и решением о приёмке."""
    data = np.loadtxt(case / 'TestPhaseContraction.csv', delimiter=',', ndmin=2)
    assert costs.shape[1] == 14 and data.shape[1] == 6
    index = {int(row[13]): row for row in costs}
    stalled = []
    for context in np.unique(data[:, 0]):
        base = index[int(context)]
        trial = data[data[:, 0] == context]
        assert base[1] == 1 and len(trial) <= base[6] + 1
        np.testing.assert_array_equal(trial[:, 2], np.arange(1, len(trial) + 1))
        assert np.all(np.diff(trial[:, 3]) <= 1.e-13)
        assert np.all(trial[:, 4] > 1.)
        if not base[3] and len(trial) == 18:
            stalled.append(trial[-1, 4])
    assert len(stalled) > 0
    print(f'  {len(stalled)} исчерпанных поправок, последний коэффициент невязки '
          f'от {min(stalled):.4f} до {max(stalled):.4f}.')
    return index


def terminal_score(case, reference, engine, states):
    """Восстанавливает оценку нагрузки в последнем поле на истории до его принятия."""
    _, *inputs = engine['A']['PAIR']['load_states'](case, reference, len(states) - 1)
    model = engine['T']['model'](inputs)
    last = model.coordinates(states[-1, 2:], states[-1, 1])
    state = engine['A']['inspect'](model, last)
    return engine['assess'](model, last, state['point'] - 1)


def cold_result(source, name, reference, audit, prefix, warm):
    """Проверяет холодный запуск, согласие с фазовой записью и статус по общему сроку."""
    case = source / name / CASE
    build = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    outcome, = GUIDE['read'](case.parent / 'Latest.json')
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert raw['mask'] == 49 and raw['actualForcePointCount'] == 100 and raw['full']
    assert raw['contours'][1][4] == 'Outer' and len(raw['contours']) == 2
    assert outcome['budget'] == 240 and outcome['status'] == 'TimeOut'
    continuation = (case.parents[1] / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
    assert 'TestLoadCondensedPrefix' not in continuation
    assert not (case.parents[1] / 'docs/regression/PeakSupportWitness.bin').exists()
    fields, material = GUIDE['CTRL']['verify_material'](case, reference, audit)
    np.testing.assert_array_equal(fields[:PREFIX], prefix)
    assert len(fields) == (118 if name == SHORT_COLD else 105)
    np.testing.assert_array_equal(fields, warm[:len(fields)])
    assert max(fields[:, 1]) == max(warm[:, 1])
    assert not outcome['confirmed'] and raw['strength'][2][37:44] == [None] * 7
    print(f'{name}. Полей {len(fields)}, максимум {max(fields[:, 1]):.9f}, '
          f'последнее использование {material[-1][0]:.6%}, статус {outcome["status"]}.')
    return fields, material


def main(source=None, skip_cold=False):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PHASE['ARCHIVE'])
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        baseline_path = root / PHASE['RUNS'][0] / CASE
        baseline = GUIDE['SENS']['DATA']['ORDER']['fields'](baseline_path)
        prefix = baseline[:PREFIX]
        original_cost = np.loadtxt(baseline_path / 'TestPhaseCost.csv', delimiter=',')
        cache, cost = PHASE['verify_phase_cost'](source / CACHE / CASE, reference, audit, prefix)
        np.testing.assert_array_equal(cache, baseline)
        np.testing.assert_array_equal(cost[:, :5], original_cost[:, :5])
        np.testing.assert_array_equal(cost[:, 6:9], original_cost[:, 6:9])
        assert np.sum(original_cost[:, 9] - cost[:, 9]) == 312
        assert np.all(cost[:, 9] <= original_cost[:, 9])
        verify_contraction(source / CACHE / CASE, cost)
        short, short_cost = PHASE['verify_phase_cost'](source / SHORT / CASE, reference, audit, prefix)
        assert short_cost.shape[1] == 15
        assert len(short) == 120 and max(short[:, 1]) == max(baseline[:, 1])
        np.testing.assert_array_equal(short[:90], baseline[:90])
        assert short_cost[:, 8].sum() == 381
        assert np.all(short_cost[short_cost[:, 14] == 0., 6] <= 6.)
        path = source / MINIMAX / CASE
        minimax, minimax_cost = PHASE['verify_phase_cost'](path, reference, audit, prefix)
        contexts = verify_contraction(path, minimax_cost)
        improvements = np.loadtxt(path / 'TestPhaseMinimax.csv', delimiter=',', ndmin=2)
        assert improvements.shape[1] == 5 and np.all(improvements[:, 1] >= 6.)
        assert np.all((improvements[:, 2] > 1.) & (improvements[:, 2] <= 2.))
        assert np.all(improvements[:, 3] > 0.)
        for context in improvements[improvements[:, 4] == 1., 0]:
            assert contexts[int(context)][3] == 1.
        print(f'  Минимакс вернул проверенное равновесие в {int(improvements[:, 4].sum())} из {len(improvements)} проб.')
        for name, states, lower, upper in ((SHORT, short, .07, .08), (MINIMAX, minimax, .48, .50)):
            score = terminal_score(source / name / CASE, reference, engine, states)
            assert lower <= score['ratio'] <= upper
            print(f'  {name}. Независимая оценка в последнем поле {score["ratio"]:.4%}.')
        if not skip_cold:
            cold_result(source, SHORT_COLD, reference, audit, prefix, short)
            cold_result(source, MINIMAX_COLD, reference, audit, prefix, minimax)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с исходными прогонами.')
    parser.add_argument('--skip-cold', action='store_true', help='Проверить только сравнение от общего префикса.')
    args = parser.parse_args()
    main(args.source, args.skip_cold)
