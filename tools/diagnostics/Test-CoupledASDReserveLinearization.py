"""ДЛЯ ТЕСТОВ. Сверяет холодный поиск до и после добавления границ диаграмм ASD."""

from pathlib import Path
import re
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TOOLS = Path(__file__).parent
WIDTH = run_path(str(TOOLS / 'Test-CoupledASDRecentWidthRegression.py'))
STOCK = run_path(str(TOOLS / 'Test-CoupledASDStockSlidingContraction.py'))
GUIDE, NATIVE = (WIDTH[key] for key in ('GUIDE', 'NATIVE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardNativeReserveLinearization20261220.zip')


def read_case(pilot, mode, geometry, expected_geometry, *, mask=59, shape='PointedSection',
              ending='деформации бетона при сжатии'):
    """Проверяет параметры и статус из сохранённой книги и читает график нагрузки."""
    row, = [item for item in GUIDE['read'](pilot / 'Cases/Latest.json') if item['mode'] == mode]
    case = pilot / 'Cases' / row['folder']
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](pilot / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and len(build['Modules']) == 11
    assert raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert raw['mask'] == row['mask'] == mask and raw['geometryFixture'] == shape
    assert raw['searchSeconds'] == row['budget'] == (240 if mode == 'full' else 120)
    assert raw['full'] == (mode == 'full') and raw['dropPercent'] == (None if raw['full'] else 5)
    assert raw['compressionLimit'] == .0035 and raw['steelLimits'] == [.025] * 4
    assert raw['actualForcePointCount'] == 100 and raw['integrationMode'] == 'User'
    assert geometry(GUIDE['read'](case / 'GeometryReadback.json')) == expected_geometry
    strength = raw['strength'][2]
    assert row['direct_status'] == strength[29] == 'OK'
    assert row['status'] == strength[51] and row['confirmed'] == (row['status'] == 'OK')
    curve = STOCK['chart'](case)
    peak = max(curve[:, 1])
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    if row['confirmed']:
        assert 0. < row['seconds'] <= row['budget'] and row['factor'] == peak == strength[37]
        if ending is not None:
            assert f'Пик ветви; предел {ending}.' in report
        else:
            assert 'Первый пик; подтверждён спад 5%.' in report and mode == 'peak'
            bound = re.search(r'После пика ([\d.E+-]+) достигнуто ([\d.E+-]+)\. '
                              r'Неопределённости равновесий ([\d.E+-]+) и ([\d.E+-]+)\.', report)
            assert bound
            left, right, left_error, right_error = map(float, bound.groups())
            np.testing.assert_allclose([left, right], [peak, curve[-1, 1]], rtol=0., atol=1.e-10)
            assert left_error >= 0. and right_error >= 0. and right + right_error <= .95 * (left - left_error)
        expected = np.asarray(raw['loadsAtPoint']) * [peak if mask & (1 << component) else 1.
                                                      for component in range(6)]
        np.testing.assert_allclose(strength[38:44], expected, atol=1.e-9, rtol=0.)
    else:
        assert row['status'] == 'TimeOut' and strength[37:44] == [None] * 7 and strength[50] in (None, '')
        assert f'Достигнуто λ = {peak:.6f}.' in report
    print(f'{pilot.name} {mode}. {row["status"]}, {len(curve)} точек, максимум λ = {peak:.9f}.')
    return row, case, curve


def different_modules(root, candidate):
    """Сравнивает записанные при сборке модули с контрольной книгой."""
    current = root / 'CoreCurrent/src'
    compared = root / candidate / 'src'
    modules = {path.name for path in current.glob('*.cls')}
    assert len(modules) == 11 and {path.name for path in compared.glob('*.cls')} == modules
    return {name for name in modules if (current / name).read_bytes() != (compared / name).read_bytes()}


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        NATIVE['load_runs'](root, WIDTH['ARCHIVE'])
        NATIVE['load_runs'](root, ARCHIVE)
        assert different_modules(root, 'BeforeBackbone') == {
            'CCoupledASDFlow.cls', 'CCoupledConcreteBackbone.cls', 'CCoupledConcreteResponse.cls', 'CCoupledNewtonSolver.cls'}
        assert different_modules(root, 'ReserveReuse') == different_modules(root, 'ReserveVerify') == {
            'CCoupledHybridSolver.cls', 'CCoupledNewtonSolver.cls'}
        assert different_modules(root, 'BackboneFallback') == {'CCoupledFieldContinuation.cls', 'CCoupledNewtonSolver.cls'}
        geometry = run_path(str(TOOLS / 'Test-CoupledRectangleSingles.py'))['test_geometry']
        expected_geometry = geometry(GUIDE['read'](root / 'Reference/59/GeometryReadback.json'))
        current, _, current_curve = read_case(root / 'CoreCurrent', 'full', geometry, expected_geometry)
        assert current['status'] == 'TimeOut' and len(current_curve) == 62
        _, _, early = read_case(root / 'CoreCurrent', 'peak', geometry, expected_geometry)
        expected = WIDTH['HOLLOW']['WINDOW']['read_field_trace'](root / 'Runs/PointedSectionStock/TestAcceptedBranch.bin')
        np.testing.assert_allclose(current_curve[:46, 1], expected[:46, 1], rtol=0., atol=1.e-10)
        np.testing.assert_allclose(current_curve[46, 1], 81.56687846814408, rtol=0., atol=1.e-10)

        reused, reuse_case, reuse_curve = read_case(root / 'ReserveReuse', 'peak', geometry, expected_geometry)
        verified, verify_case, verify_curve = read_case(root / 'ReserveVerify', 'peak', geometry, expected_geometry)
        assert reused['status'] == verified['status'] == 'TimeOut'
        np.testing.assert_array_equal(reuse_curve, verify_curve)
        np.testing.assert_array_equal(early, reuse_curve[:len(early)])
        first = np.loadtxt(reuse_case / 'TestReserveLinearization.tsv', delimiter='\t', ndmin=2)
        second = np.loadtxt(verify_case / 'TestReserveLinearization.tsv', delimiter='\t', ndmin=2)
        np.testing.assert_array_equal(first[:, :6], [[60, 75, 10, 2, 4, 0]])
        np.testing.assert_array_equal(second[:, :6], [[60, 75, 14, 2, 0, 4]])

        prior, _, prior_curve = read_case(root / 'BeforeBackbone', 'full', geometry, expected_geometry)
        assert prior['confirmed'] and len(prior_curve) == len(expected)
        np.testing.assert_allclose(prior_curve[:, 1], expected[:, 1], rtol=0., atol=1.e-10)
        fallback, case, fallback_curve = read_case(root / 'BackboneFallback', 'full', geometry, expected_geometry)
        assert fallback['confirmed'] and fallback['efforts'] == prior['efforts']
        assert not (case / 'TestBackboneFallback.tsv').exists()
        np.testing.assert_array_equal(fallback_curve, prior_curve)


if __name__ == '__main__':
    main()
