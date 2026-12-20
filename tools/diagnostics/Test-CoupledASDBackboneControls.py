"""ДЛЯ ТЕСТОВ. Сверяет резерв границ диаграмм ASD на круге и полом прямоугольнике."""

from pathlib import Path
import re
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TOOLS = Path(__file__).parent
NATIVE_TEST = run_path(str(TOOLS / 'Test-CoupledASDReserveLinearization.py'))
GUIDE, LOADER, WIDTH = (NATIVE_TEST[key] for key in ('GUIDE', 'NATIVE', 'WIDTH'))
ARCHIVE = Path('tests/fixtures/CoupledStandardBackboneControls20261220.zip')
BALANCED = Path('tests/fixtures/CoupledStandardBalancedPhase20261219.zip')
READ_FIELDS = WIDTH['HOLLOW']['WINDOW']['read_field_trace']


def paired_results(root, label, reference, signature, mode, mask, shape, endings):
    """Проверяет один путь на двух известных сборках VBA с той же геометрией."""
    geometry = signature(GUIDE['read'](reference / 'GeometryReadback.json'))
    results = []
    for (variant, original), ending in zip((('Current', 'CoreCurrent'), ('Reserve', 'BackboneFallback')), endings, strict=True):
        run = root / label / variant
        build = Path('docs/regression/CodeUpdate.json')
        assert (run / build).read_bytes() == (root / original / build).read_bytes()
        results.append(NATIVE_TEST['read_case'](run, mode, signature, geometry, mask=mask, shape=shape, ending=ending))
    return results


def verify_circle(root, signature):
    """Сверяет удостоверенный спад и прежнюю ветвь до предельного сжатия."""
    full_end = 'деформации бетона при сжатии'
    current, reserve = paired_results(root, 'Circle49peak', root / 'Reference/49-peak', signature,
                                      'peak', 49, 'Circle', (None, full_end))
    first, first_case, first_curve = current
    last, last_case, last_curve = reserve
    assert first['confirmed'] and last['confirmed'] and len(first_curve) == 44 and len(last_curve) == 60
    np.testing.assert_array_equal(first_curve[:42], last_curve[:42])
    np.testing.assert_allclose([first['factor'], first_curve[42, 1], first_curve[-1, 1], last['factor']],
                               [167.56360572569437, 136.40590040798352, 52.852964683939, 178.18104866903462],
                               atol=1.e-9, rtol=0.)
    assert not (first_case / 'TestBackboneFallback.tsv').exists() and not (last_case / 'TestBackboneFallback.tsv').exists()
    independently_checked = READ_FIELDS(root / 'Runs/CircleStock/TestAcceptedBranch.bin')
    np.testing.assert_allclose(last_curve[:, 1], independently_checked[:, 1], atol=1.e-10, rtol=0.)
    actual, _, actual_curve = NATIVE_TEST['read_case'](
        root / 'Circle49peak/Production', 'peak', signature,
        signature(GUIDE['read'](root / 'Reference/49-peak/GeometryReadback.json')), mask=49, shape='Circle')
    assert actual['confirmed'] and actual['efforts'] == last['efforts']
    np.testing.assert_array_equal(actual_curve, last_curve)


def verify_hollow_control(root, signature):
    """Сверяет ход полного поиска и шесть усилий для предела растяжения хомута."""
    reference = root / 'Circle49BalancedPhaseIntegration20261219/HollowControl/full-18-1'
    current, reserve = paired_results(root, 'HollowRectangle18full', reference, signature,
                                      'full', 18, 'HollowRectangle', ('растяжения хомута',) * 2)
    first, _, first_curve = current
    last, last_case, last_curve = reserve
    assert first['confirmed'] and last['confirmed'] and first['efforts'] == last['efforts']
    assert first['factor'] == last['factor'] and abs(first['factor'] - 65.04547256115832) < 1.e-10
    assert not (last_case / 'TestBackboneFallback.tsv').exists()
    np.testing.assert_array_equal(first_curve, last_curve)
    independently_checked = READ_FIELDS(reference / 'TestAcceptedBranch.bin')
    np.testing.assert_allclose(last_curve[:, 1], independently_checked[:, 1], atol=1.e-10, rtol=0.)


def verify_hollow_retry(root, signature):
    """Сверяет затраты первой ветви и общую часть повтора на трудном пути."""
    reference = root / 'HollowRectangle34full/Current/Cases/full-34-1'
    current, reserve = paired_results(root, 'HollowRectangle34full', reference, signature,
                                      'full', 34, 'HollowRectangle', ('растяжения хомута',) * 2)
    first, first_case, first_curve = current
    last, last_case, last_curve = reserve
    assert first['status'] == last['status'] == 'TimeOut' and len(first_curve) == 45 and len(last_curve) == 44
    np.testing.assert_array_equal(first_curve[:44], last_curve)
    np.testing.assert_allclose([max(first_curve[:, 1]), max(last_curve[:, 1])],
                               [109.80063837752704, 97.29757411224028], rtol=0., atol=1.e-10)
    for case in (first_case, last_case):
        report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
        assert 'Первая попытка: NumFail: предел деформаций не достигнут.' in report
        entered = re.search(r'Начальная силовая ветвь: полей 13, общий счётчик на входе ([\d.]+) с', report)
        assert entered and 180. < float(entered[1]) < 200.
    assert not (last_case / 'TestBackboneFallback.tsv').exists()
    normalized, normalized_case, normalized_curve = NATIVE_TEST['read_case'](
        root / 'HollowRectangle34full/NormalizedFirst', 'full', signature,
        signature(GUIDE['read'](reference / 'GeometryReadback.json')), mask=34, shape='HollowRectangle')
    assert normalized['status'] == 'TimeOut' and len(normalized_curve) == 60
    np.testing.assert_array_equal(normalized_curve[:45], first_curve)
    np.testing.assert_allclose(max(normalized_curve[:, 1]), 115.63440616645505, rtol=0., atol=1.e-10)
    report = (normalized_case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Первая попытка: NumFail' not in report
    entered = re.search(r'Начальная силовая ветвь: полей 13, общий счётчик на входе ([\d.]+) с', report)
    assert entered and 0. < float(entered[1]) < 6.


def verify_pointed_production(root, signature):
    """Сверяет рабочий код с полным диагностическим расчётом клиновидного сечения."""
    geometry = signature(GUIDE['read'](root / 'Reference/59/GeometryReadback.json'))
    expected, _, expected_curve = NATIVE_TEST['read_case'](root / 'BackboneFallback', 'full', signature, geometry)
    actual, _, actual_curve = NATIVE_TEST['read_case'](root / 'PointedSection59full/Production', 'full', signature, geometry)
    assert actual['confirmed'] and actual['efforts'] == expected['efforts']
    np.testing.assert_array_equal(actual_curve, expected_curve)


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        for archive in (ARCHIVE, BALANCED, WIDTH['ARCHIVE'], NATIVE_TEST['ARCHIVE']):
            LOADER['load_runs'](root, archive)
        signature = run_path(str(TOOLS / 'Test-CoupledRectangleSingles.py'))['test_geometry']
        verify_circle(root, signature)
        verify_hollow_control(root, signature)
        verify_hollow_retry(root, signature)
        verify_pointed_production(root, signature)


if __name__ == '__main__':
    main()
