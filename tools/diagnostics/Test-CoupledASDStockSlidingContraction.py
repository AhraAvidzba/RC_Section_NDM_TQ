"""ДЛЯ ТЕСТОВ. Сверяет холодный поиск из рабочих модулей с исходной ветвью и записанными полями."""

from io import BytesIO
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


NATIVE = run_path(str(Path(__file__).with_name('Test-CoupledASDNativeCondensation.py')))
GUIDE = NATIVE['GUIDE']
DATA = Path('tests/fixtures/CoupledStandardStockSlidingContraction20261219.zip')
SLIDING = Path('tests/fixtures/CoupledStandardSlidingContraction20261219.zip')
PREVIOUS = 'Pointed59RateOrder20261218/Cases/peak-59-1'


def chart(case):
    """Восстанавливает график нагружения из сохранённого вывода Excel."""
    packed = BytesIO()
    with ZipFile(packed, 'w') as archive:
        for path in (case / 'xl/charts').glob('chart*.xml'):
            archive.write(path, path.relative_to(case).as_posix())
    label, curve = GUIDE['BAND']['EVENT']['CHART'](packed)
    assert label == 'Нагружение'
    return np.asarray(curve)


def verify_stock(case, other, root):
    """Сверяет два холодных запуска без экспериментальных корректоров и записи поля."""
    compiled = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    row, = GUIDE['read'](case.parent / 'Latest.json')
    assert compiled['Compiled'] and not compiled['ProductionChanged']
    assert raw['source'].lower() == compiled['WorkbookSHA256'].lower()
    assert row['status'] == 'OK' and row['confirmed'] and 0. < row['seconds'] <= 120.
    assert row['mask'] == 59 and row['mode'] == 'peak' and row['actual_points'] == [100]
    assert row['factor'] == other['factor'] and row['efforts'] == other['efforts']
    values = chart(case)
    maximum = float(max(values[:, 1]))
    assert abs(maximum - row['factor']) < 1.e-10
    case_result = dict(shape='PointedSection', mask=59, mode='peak', data=row, curve=values.tolist(),
                       source=raw['source'].lower(), efforts=row['efforts'], maximum=maximum)
    GUIDE['BAND']['verify_worksheet'](root, case.relative_to(root).as_posix(), case_result)
    return row, values


def verify_hollow(case, reference, root):
    """Сверяет рабочий полный поиск с независимо проверенным пределом хомута."""
    row, = GUIDE['read'](case.parent / 'Latest.json')
    expected, = GUIDE['read'](reference.parent / 'Latest.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    compiled = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    assert compiled['Compiled'] and not compiled['ProductionChanged']
    assert raw['source'].lower() == compiled['WorkbookSHA256'].lower()
    assert row['status'] == 'OK' and row['confirmed'] and 0. < row['seconds'] <= 240.
    assert row['mask'] == 18 and row['actual_points'] == [100]
    assert row['factor'] == expected['factor'] and row['efforts'] == expected['efforts']
    values = chart(case)
    np.testing.assert_array_equal(values, chart(reference))
    assert len(values) == 51
    case_result = dict(shape='HollowRectangle', mask=18, mode='full', data=row, curve=values.tolist(),
                       source=raw['source'].lower(), efforts=row['efforts'], maximum=float(max(values[:, 1])))
    GUIDE['BAND']['verify_worksheet'](root, case.relative_to(root).as_posix(), case_result)
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16').lower()
    assert 'хомут' in report and 'растяж' in report
    print('Рабочие исходники, полный предел по хомуту', row['factor'], 'за', row['seconds'], 'с')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        NATIVE['load_runs'](root, DATA)
        NATIVE['load_runs'](root, SLIDING)
        traced = root / 'PointedStockSlidingTrace20261219/Cases/peak-59-1'
        stock = root / 'PointedStockSliding20261219/Cases/peak-59-1'
        original = root / 'PointedStockPrevious20261219/Cases/peak-59-1'
        other, states, _ = GUIDE['verify'](traced, root, audit, reference, 'PointedSection', 59, 'peak')
        assert other['status'] == 'OK' and other['confirmed'] and len(states) == 44
        previous = root / PREVIOUS / 'TestAcceptedBranch.bin'
        assert (traced / 'TestAcceptedBranch.bin').read_bytes() == previous.read_bytes()
        row, values = verify_stock(stock, other, root)
        initial, values_initial = verify_stock(original, other, root)
        np.testing.assert_array_equal(values, chart(traced))
        np.testing.assert_array_equal(values, values_initial)

        base_src, new_src = (case.parents[1] / 'src' for case in (original, stock))
        changed = {'CCoupledHybridSolver.cls', 'CCoupledNewtonSolver.cls'}
        compared = {path.name for path in base_src.glob('*.cls')}
        assert changed < compared and compared == {path.name for path in new_src.glob('*.cls')}
        actual = {name for name in compared if (base_src / name).read_text(encoding='utf-8-sig').lstrip('\ufeff').rstrip('\n') !=
                  (new_src / name).read_text(encoding='utf-8-sig').lstrip('\ufeff').rstrip('\n')}
        assert actual == changed
        print(f'Рабочие исходники: λ = {row["factor"]:.8f}, '
              f'прежний поиск {initial["seconds"]:.3f} с, поиск с новым условием {row["seconds"]:.3f} с. '
              f'Независимо проверено {len(states)} полей.')
        verify_hollow(stock.parents[1] / 'HollowFull18/full-18-1',
                      root / 'HollowSlidingFull20261219/Cases/full-18-1', root)


if __name__ == '__main__':
    main()
