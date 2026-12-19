"""ДЛЯ ТЕСТОВ. Сверяет воспроизведённые равновесия и затраты фазовых поправок сплошного круга."""

import argparse
import csv
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TURN = run_path(str(Path(__file__).with_name('Test-CoupledASDCircleColdTurn.py')))
GUIDE, NATIVE = (TURN[key] for key in ('GUIDE', 'NATIVE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardCirclePhaseCost20261219.zip')
RUNS = (
    'Circle49PhaseCost20261219',
    'Circle49PhaseSpectralCost20261219',
    'Circle49PhaseQuadraticCost20261219',
    'Circle49PhaseRectangularCost20261219',
)
CASE = 'Cases/full-49-1'
PREFIX = 60


def verify_phase_cost(case, reference, audit, prefix):
    """Сверяет исходные настройки, принятые состояния, отвергнутые пробы и счётчики."""
    read = GUIDE['read']
    raw = read(case / 'InputToResults.json')
    proof = read(case.parents[1] / 'docs/regression/CodeUpdate.json')
    result, = read(case.parent / 'Latest.json')
    assert proof['Compiled'] and not proof['ProductionChanged']
    assert proof['WorkbookSHA256'].lower() == raw['source'].lower()
    assert set(proof['Modules']) == {'CCoupledFieldContinuation', 'CCoupledFieldPeakSearch', 'CCoupledNewtonSolver'}
    assert raw['mask'] == result['mask'] == 49 and raw['geometryFixture'] == 'Circle' and raw['full']
    contour_header, circle = raw['contours']
    contour = dict(zip(contour_header, circle))
    assert contour['LoopRole'] == 'Outer' and contour['SegmentType'] == 'CONTOUR_CIRCLE'
    assert contour['Radius'] == 450.
    assert raw['actualForcePointCount'] == 100 and raw['compressionLimit'] == .0035
    assert raw['steelLimits'] == [.025] * 4 and raw['searchSeconds'] == result['budget'] == 240
    assert not result['confirmed'] and result['status'] == 'NumFail'
    assert raw['strength'][2][37:44] == [None] * 7
    states, material = GUIDE['CTRL']['verify_material'](case, reference, audit)
    np.testing.assert_array_equal(states[:PREFIX], prefix)
    with (case / 'TestPhaseCost.csv').open(encoding='ascii', newline='') as stream:
        costs = np.asarray(list(csv.reader(stream)), dtype=np.float64)
    with (case / 'TestPhaseOnly.csv').open(encoding='ascii', newline='') as stream:
        attempts = np.asarray(list(csv.reader(stream)), dtype=np.float64)
    assert 12 <= costs.shape[1] <= 15 and attempts.shape == (len(costs), 15)
    np.testing.assert_array_equal(costs[:, :3], attempts[:, :3])
    np.testing.assert_array_equal(costs[:, 4], attempts[:, 3])
    assert np.all(costs[:, 3] >= costs[:, 4])
    assert np.all(costs[:, 5:] >= 0.)
    np.testing.assert_allclose(costs[1:, 5], np.minimum(costs[1:, 5], np.diff(attempts[:, 11])), atol=.02, rtol=0.)
    kept = attempts[attempts[:, 3] == 1.]
    np.testing.assert_array_equal(kept[:, 0], np.arange(PREFIX, len(states)))
    np.testing.assert_allclose(states[PREFIX:, 1], kept[:, 5], atol=1.e-11, rtol=0.)
    np.testing.assert_allclose([row[0] for row in material[PREFIX:]], kept[:, 6], atol=1.e-10, rtol=0.)
    assert max(states[:, 1]) > 1.
    if case.parents[1].name == RUNS[-1]:
        terminal = kept[-1]
        assert terminal[12] == 1. and terminal[10] == 0. and .9998 < terminal[6] <= 1.
        assert 0.059 <= (terminal[13] + terminal[14]) / terminal[5] < 0.060
    print(case.parents[1].name, len(states), f'λmax={max(states[:, 1]):.9f}',
          f'сжатие={max(row[0] for row in material):.6%}', f'фаза={costs[:, 5].sum():.2f} с')
    for mode in (1, 2):
        for accepted in (False, True):
            selection = costs[(costs[:, 1] == mode) & (costs[:, 4] == float(accepted))]
            print(f'  Метод {mode}, принято {accepted}. Проб {len(selection)}, время {selection[:, 5].sum():.2f} с, '
                  f'матриц {int(selection[:, 8].sum())}, полных разностей {int(selection[:, 7].sum())}.')
    return states, costs


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, TURN['ARCHIVE'])
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        cold = GUIDE['SENS']['DATA']['ORDER']['fields'](root / TURN['HANDOFF'] / CASE)
        baseline, costs = verify_phase_cost(source / RUNS[0] / CASE, reference, audit, cold[:PREFIX])
        np.testing.assert_array_equal(baseline[:111], cold[:111])
        assert len(baseline) == 112 and int(costs[:, 7].sum()) == 1
        for run in RUNS[1:]:
            states, costs = verify_phase_cost(source / run / CASE, reference, audit, baseline[:PREFIX])
            print(f'  Δλmax = {max(states[:, 1]) - max(baseline[:, 1]):+.6f}')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с исходными прогонами.')
    main(parser.parse_args().source)
