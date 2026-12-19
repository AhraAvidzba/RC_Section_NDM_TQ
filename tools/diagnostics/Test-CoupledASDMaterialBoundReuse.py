"""ДЛЯ ТЕСТОВ. Сверяет смену радиуса линейной поправки и материальное окончание ASD."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


PREVIOUS = run_path(str(Path(__file__).with_name('Test-CoupledASDMaterialCertificate.py')))
GUIDE, NATIVE, CASE, MATERIAL = (PREVIOUS[name] for name in ('GUIDE', 'NATIVE', 'CASE', 'MATERIAL'))
ARCHIVE = Path('tests/fixtures/CoupledStandardMaterialBoundReuse20261219.zip')
PILOT = 'Circle49MaterialBoundReuse20261219'
REPEAT = 'Circle49MaterialFixedRepeat20261219'


def read_reuse(case, corrections):
    """Проверяет порядок проб и сохраняет измерения повторных и холодных линейных решений."""
    path = case / 'TestMaterialBoundReuse.csv'
    log = np.loadtxt(path, delimiter=',', ndmin=2)
    assert log.shape == (len(corrections), 10)
    np.testing.assert_array_equal(log[:, 1], corrections[:, 3])
    np.testing.assert_array_equal(log[:, 4], corrections[:, 9])
    assert np.all((0 <= log[:, 3]) & (log[:, 3] <= log[:, 2]) & (log[:, 3] <= log[:, 4]))
    assert np.all(np.diff(log[:, 7:10], axis=1) >= 0.)
    attempts = log[:, 2] == 1
    reused = log[:, 3] == 1
    assert not attempts[0] and 0 < np.count_nonzero(reused) <= np.count_nonzero(attempts)
    assert np.all((log[1:, 0] == log[:-1, 0])[attempts[1:]])
    assert np.all((log[1:, 1] < log[:-1, 1])[attempts[1:]])
    assert np.all((log[1:, 5] == log[:-1, 5])[reused[1:]])
    print(f'Повторно решено {np.count_nonzero(reused)} из {np.count_nonzero(attempts)} линейных проб. '
          f'Время принятых повторов {sum(log[reused, 8] - log[reused, 7]):.3f} с.')
    return log


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREVIOUS['ARCHIVE'])
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        _, fixed, fixed_fields, _, _ = PREVIOUS['read_native'](root, PREVIOUS['FIXED'], reference, audit)
        _, repeat, repeat_fields, _, control = PREVIOUS['read_native'](source, REPEAT, reference, audit)
        case, pilot, fields, material, corrections = PREVIOUS['read_native'](source, PILOT, reference, audit)
        assert pilot['confirmed'] and repeat['confirmed'] and pilot['efforts'] == repeat['efforts'] == fixed['efforts']
        np.testing.assert_array_equal(repeat_fields, fixed_fields)
        np.testing.assert_array_equal(fields, repeat_fields)
        score = MATERIAL['PROBE']['terminal_score'](case, reference, engine, fields)
        assert .99 <= material[-1][0] <= 1. and score['ratio'] <= .02
        read_reuse(case, corrections)
        print(f'Контроль {repeat["seconds"]:.3f} с, опыт {pilot["seconds"]:.3f} с, полей {len(fields)}. '
              f'Материальное окончание {material[-1][0]:.5%}, оценка нагрузки {score["ratio"]:.5%}.')
        print(f'Суммарное время линейных задач {sum(control[:, 13] - control[:, 12]):.3f} с и '
              f'{sum(corrections[:, 13] - corrections[:, 12]):.3f} с. Принятые поля совпали.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с опытным прогоном.')
    main(parser.parse_args().source)
