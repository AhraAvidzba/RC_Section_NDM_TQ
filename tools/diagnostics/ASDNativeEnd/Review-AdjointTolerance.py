"""ДЛЯ ТЕСТОВ. Сверка изменённого процента в повторно открытых книгах по одному и тому же сценарию."""

from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
import sys


HERE = Path(__file__).resolve().parent
HARNESS = run_path(str(HERE / 'Run-CompareAdjointTolerance.py'))
QA = run_path(str(HERE.parent / 'Test-CoupledPathPairing.py'))['QA']
READ = QA['READ']


def review(base, percent):
    """Проверяет лист, график и допуск конечной точки. Основная матрица остаётся со своим порогом 2 %."""
    series = base / f'Tolerance{percent}'
    driver = series / HARNESS['MATRIX']['DRIVER'].name
    assert driver.read_text(encoding='utf-8-sig') == HARNESS['driver'](percent)
    inputs = QA['plan'](series, sha256(driver.read_bytes()).hexdigest())
    parent = READ(base/'Cases/Inputs.json')
    for key in ('source_sha256', 'geometry', 'limits', 'max_lambda', 'points', 'modes', 'masks'):
        assert inputs[key] == parent[key]
    assert sha256(Path(inputs['source']).read_bytes()).hexdigest() == inputs['source_sha256']
    row, = READ(series/'Latest.json')
    case = series / row['folder']
    assert row == READ(case.with_suffix('.json')) and row['status'] in ('OK', 'TimeOut', 'NumFail')
    raw = READ(case/'InputToResults.json')
    assert raw['capacityPercent'] == percent and raw['source'].lower() == inputs['source_sha256']
    assert raw['mask'] == 59 and raw['full'] and raw['dropPercent'] is None and raw['searchSeconds'] == 240
    assert raw['actualForcePointCount'] == 100 and raw['geometryFixture'] == 'PointedSection'
    assert raw['loadsAtPoint'] == [-100., -8., 3., 1., 12., -9.] and raw['offset'] == [15., -20.]
    HARNESS['MATRIX']['check_limits'](raw, inputs['limits'])
    result = raw['strength'][2]
    assert result[29] == 'OK' and result[51] == row['status'] and result[34] == row['reason']
    data = dict(status=row['status'], percent=percent, reason=row['reason'])
    report = (case/'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    if row['confirmed']:
        assert row['return_code'] == 0 and result[37] == row['factor'] == result[50] and 0. < row['seconds'] <= 240.
        curve, design, peak = QA['CHECK']['test_read_chart'](case/'Route.xlsm')
        assert design[1] == 1. and peak in curve and max(y for _, y in curve) == row['factor']
        detail, = QA['CHECK']['MATERIAL'].findall(report)
        kind, point, station = map(int, detail[:3])
        use, error, strain, limit = (float(v.replace(',', '.')) for v in detail[3:])
        end = curve[-1][1]
        assert kind == 2 and .99 <= use <= 1. and abs(strain/limit-use) < 1.e-10 and limit == .0035
        assert 0. <= error <= .01 * percent * end + 1.e-12
        data.update(factor=row['factor'], seconds=row['seconds'], criterion=dict(reason='material', limit_kind=kind,
                    point=point, station=station, utilization=use, strain=strain, strain_limit=limit,
                    lambda_error=error, end_lambda=end))
    else:
        assert row['status'] != 'OK' and all(v in ('', None) for v in [*result[37:44], result[50]])
        label, curve = run_path(str(HERE.parent/'Test-CoupledPathPairing.py'))['chart_points'](case/'Route.xlsm')
        assert label == 'Нагружение'
    print(percent, data, len(curve), max(y for _, y in curve))
    return {case.relative_to(base.parent).as_posix():dict(shape='PointedSection', mask=59, mode='full', data=data,
            path=row['path'], curve=curve, source=inputs['source_sha256'], efforts=row['efforts'],
            maximum=max(y for _, y in curve), end=curve[-1][1])}


if __name__ == '__main__':
    source, output, value = sys.argv[1:]
    Path(output).write_text(json.dumps(review(Path(source), int(value)), ensure_ascii=False, indent=2,
                                      allow_nan=False)+'\n', encoding='utf-8')
