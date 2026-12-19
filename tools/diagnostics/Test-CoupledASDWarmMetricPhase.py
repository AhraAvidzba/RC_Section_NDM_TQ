"""ДЛЯ ТЕСТОВ. Сверяет фазовые пробы с передачей поправки и результат штатного расчёта."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


PAIR = run_path(str(Path(__file__).with_name('Test-CoupledASDDistributedPhase.py')))
GUIDE, NATIVE, CASE = (PAIR[key] for key in ('GUIDE', 'NATIVE', 'CASE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardWarmMetricPhase20261219.zip')
PILOT = 'Circle49WarmMetricPhase60_20261219'


def verify_attempts(case, control, fields):
    """Связывает две пробы корректора с одной фазой и проверяет принятый множитель."""
    name = 'TestCompressionPhaseCosts.csv'
    standard = np.loadtxt(control / name, delimiter=',', ndmin=2)
    corrected = np.loadtxt(case / name, delimiter=',', ndmin=2)
    warm = np.loadtxt(case / 'TestWarmMetricPhase.csv', delimiter=',', ndmin=2)
    assert warm.shape[1] == 9 and corrected.shape[1] == standard.shape[1] == 12
    passed = warm[:, 3] == 1
    assert np.all(warm[:, 4] >= warm[:, 3]) and np.all(np.diff(warm[:, 6:], axis=1) >= 0.)
    for row in warm:
        index, cut, width, solved, fallback, factor, *_ = row
        second, = np.flatnonzero((corrected[:, 0] == index) & (corrected[:, 1] == 2) &
                                 (corrected[:, 2] == cut) & (corrected[:, 9] == width))
        first = corrected[second - 1]
        assert first[0] == index and first[1] == 1 and first[2] == cut and first[9] == width and first[4] == 0
        assert corrected[second, 4] == fallback
        if corrected[second, 5]:
            np.testing.assert_allclose(fields[int(index), 1], corrected[second, 10], rtol=2.e-14)
    print(f'Передано поправок {len(warm)}, этап решён с переданной поправкой {sum(passed)}, '
          f'с обычным стартом после неё {sum(warm[:, 4] > warm[:, 3])}. '
          f'Дополнительные пробы заняли {sum(warm[:, 7] - warm[:, 6]):.3f} с.')
    for title, rows in (('Контроль', standard), ('Проверка', corrected)):
        metric = rows[rows[:, 1] == 2]
        report = f'Метрических проб {len(metric)}, принято {int(sum(metric[:, 5]))}'
        print(f'{title}. {report}, время {sum(metric[:, 7] - metric[:, 6]):.3f} с.')


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PAIR['ARCHIVE'])
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        control = root / PAIR['CONTROL'] / CASE
        baseline = GUIDE['SENS']['DATA']['ORDER']['fields'](control)
        case, result, fields, indicators = PAIR['verify_run'](source, PILOT, reference, audit, baseline)
        assert result['status'] == 'TimeOut' and len(fields) == 100
        verify_attempts(case, control, fields)
        differences = np.flatnonzero(np.any(fields[:len(baseline)] != baseline[:len(fields)], axis=1))
        common = differences[0] if len(differences) else min(len(baseline), len(fields))
        assert common == 67
        print(f'Общий участок с контролем содержит {common} полей.')
        previous = PAIR['PREVIOUS']['MATERIAL']['PROBE']
        score = previous['terminal_score'](case, reference, engine, fields)
        assert .9999 <= indicators[-1][0] <= 1. and score['floor'] / fields[-1, 1] > .02
        np.testing.assert_allclose(score['ratio'], 4.742674575, rtol=2.e-4)
        print(f'Независимая оценка неопределённости в последнем поле {score["ratio"]:.5%}.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с опытным прогоном.')
    main(parser.parse_args().source)
