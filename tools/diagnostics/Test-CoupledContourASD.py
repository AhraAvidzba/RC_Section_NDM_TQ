"""ДЛЯ ТЕСТОВ. Сверяет холодный опыт ASD с точными срезами и парой на штатной квадратуре."""

from argparse import ArgumentParser
from hashlib import sha256
import json
import math
from pathlib import Path
import re
from runpy import run_path


CRITERIA = run_path(str(Path(__file__).with_name('Test-CoupledASDWorksheetCriteria.py')))
LOADS_AT_POINT = (-50000., 2400000., -1700000., 280000., 2500., -1900.)
PATH_COMPONENTS = {'LambdaAll6': tuple(range(6)), 'LambdaQy': (5,)}
AREAS = {'Circle': math.pi * 150.**2, 'Ring': math.pi * (150.**2 - 80.**2), 'TwoHoles': 340.*270. - 2.*math.pi*50.**2}
POINTS = re.compile(r'заданная цель (\d+); фактически силовых точек (\d+)')


def test_values(path):
    """Читает данные опыта без обращения к Excel и отделяет ошибку запуска от ответа решателя."""
    data = {}
    for line in path.read_text('utf-8-sig').splitlines():
        if line.startswith('EXCEPTION'):
            raise ValueError(f'{path.parent.name}: {line}')
        name, sep, value = line.partition('=')
        if sep:
            assert name not in data, name
            data[name] = value
    return data


def test_equilibrium(record, state, factor):
    """Независимо проверяет перенос и масштабирование шести целевых усилий."""
    loads = [float(record[f'{state}Target{i}']) for i in range(1, 7)]
    results = [float(record[f'{state}Actual{i}']) for i in range(1, 7)]
    area = float(record[f'{state}Area'])
    length = float(record[f'{state}Length'])
    assert area > 0. and length > 0.
    assert math.isclose(AREAS[record['Shape']], area, rel_tol=1.e-7), (record['Shape'], area)
    assert all(map(math.isfinite, results))
    errors = []
    selected = PATH_COMPONENTS[record['Path']]
    n, mx, my, torsion, qx, qy = (value * (factor if axis in selected else 1.)
                                   for axis, value in enumerate(LOADS_AT_POINT))
    expected = (n, mx - 20. * n, my + 15. * n, torsion + 15. * qy + 20. * qx, qx, qy)
    for i, (load, actual, reference) in enumerate(zip(loads, results, expected, strict=True)):
        assert math.isclose(load, reference, rel_tol=1.e-12, abs_tol=1.e-9), (state, i, load, reference)
        scale = area * (length if i in (1, 2, 3) else 1.)
        errors.append(abs(actual - load) / scale)
    return dict(resultants=results, max_residual_mpa=max(errors))


def test_case(folder, user_contour=False):
    """Сверяет идентичность сборки, критерий и фактическую квадратуру в двух этапах поиска."""
    record = test_values(folder / 'Trace.txt')
    own = json.loads((folder / 'OwnedExcel.json').read_bytes())
    assert all((p['ID'], p['UtcTicks']) != (own['PID'], own['UtcTicks']) for p in own['Prior'])
    workbook = folder / 'Route.xlsm'
    if workbook.is_file():
        assert sha256(workbook.read_bytes()).hexdigest().upper() == own['Source'].upper()
    assert record['Direct'] == 'rsSuccess' and record['Path'] in PATH_COMPONENTS
    assert 'Прямое НДС на общей ветви при lambda = 1' in record['TargetDiagnostic']
    q = POINTS.findall(record['CapacityDiagnostic'])
    assert q and len(set(q)) == 1
    target, actual = map(int, q[0])
    assert target == int(record['ForceTarget']) and actual > 0
    assert {q[0]} == set(POINTS.findall(record['TargetDiagnostic']))
    slices = 'узлы по точным срезам' in record['CapacityDiagnostic']
    assert slices == (record['Slices'] == 'True' or user_contour)
    if user_contour:
        assert .8 * target <= actual <= 1.2 * target
    result = dict(shape=record['Shape'], path=record['Path'], full=record['Full']=='True', slices=slices, target_points=target, actual_points=actual, capacity=record['Capacity'],
                  direct=test_equilibrium(record, 'Direct', 1.), prepare_seconds=float(record['SetupSeconds']),
                  time_seconds=float(record['ElapsedSeconds']), direct_seconds=float(record['TargetSeconds']),
                  control=record['Reason'])
    if result['capacity'] != 'OK':
        assert 'Lambda' not in record and 'CapacityActual1' not in record
        result.update(diagnostic=record['CapacityDiagnostic'])
        return result
    factor = float(record['Lambda'])
    assert factor > 1. and int(record['TargetSteps']) <= int(record['CapacitySteps'])
    result.update(factor=factor, peak=test_equilibrium(record, 'Capacity', factor))
    diagnostic = record['CapacityDiagnostic']
    matches = CRITERIA['MATERIAL'].findall(diagnostic)
    if record['Reason'] == 'Максимум нагрузки на прослеженной ветви':
        (kind, point, station, utilization, error, value, limit), = matches
        values = [float(v.replace(',', '.')) for v in (utilization, error, value, limit)]
        utilization, error, value, limit = values
        assert .99 <= utilization <= 1. and 0. <= error <= .02 * factor
        assert limit > 0. and math.isclose(abs(value) / limit, utilization, rel_tol=1.e-12)
        result.update(material=int(kind), control_point=int(point), station=int(station), utilization=utilization)
    else:
        assert record['Full'] == 'False' and record['Reason'] == 'Первый максимум нагрузки, подтверждённый спадом lambda на 5%'
        values, = CRITERIA['DROP'].findall(diagnostic)
        peak, after, peak_error, after_error = [float(v.replace(',', '.')) for v in values]
        assert math.isclose(peak, factor, rel_tol=1.e-12) and after + after_error <= .95 * (peak - peak_error)
        result['certified_drop_percent'] = 100. * (1. - (after + after_error) / (peak - peak_error))
    return result


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('folders', nargs='+', type=Path)
    parser.add_argument('--report', type=Path)
    parser.add_argument('--user-contour', action='store_true')
    args = parser.parse_args()
    checks = {folder.name: test_case(folder, args.user_contour) for folder in args.folders}
    if args.report:
        args.report.write_text(json.dumps(checks, ensure_ascii=False, indent=2) + '\n', 'utf-8')
    for name, result in checks.items():
        print(name, result['capacity'], result['actual_points'], result.get('factor'), result['time_seconds'],
              'capacity residual MPa', result.get('peak', {}).get('max_residual_mpa'))


if __name__ == '__main__':
    main()
