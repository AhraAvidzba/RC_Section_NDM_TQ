"""Проверяет случай, когда максимум совпадает с материальным окончанием только на одном из двух разбиений."""
import argparse
import json
import struct
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
COLD = run_path(str(HERE / 'Test-CoupledASDMxTColdTurn.py'))
REPLAY = COLD['REPLAY']
API = REPLAY['API']


def verify(source, fixture, candidate, tolerance, output):
    model, _, _ = API['model_from_case'](source, fixture)
    read = API['REPLAY']['read_matrix']
    fields = read(candidate / 'History.bin', 60, True)
    trace = read(candidate / 'LoadTrace.bin', 2, False)
    proof = REPLAY['verify_sequence'](model, fields, trace, tolerance, 0, output)
    end = proof['terminal']
    if end is None or end['index'] != len(trace) or proof['verified_states'] != len(trace):
        raise ValueError('Первая подтверждённая предельная деформация должна завершать проверяемую историю.')
    peak = proof['peak']
    at_end = peak['index'] == end['index']
    if at_end:
        error = end['sensitivity']['combined_lambda_estimate']
    else:
        # Процедура проверки внутренней вершины сверяет все исходные усилия, материал и заданный допуск.
        for name in ('Input.bin', 'Limits.bin', 'ReferenceSteel.bin', 'LambdaAccuracy.bin'):
            (candidate / name).write_bytes((source / name).read_bytes())
        peak_checks = COLD['PEAK']['audit'](source, fixture, candidate)
        if peak_checks['peak_index'] != peak['index'] or peak_checks['peak_lambda'] != peak['lambda']:
            raise ValueError('Уточнение проверило другую вершину.')
        error = max(item['systems']['weak']['lambda_error_bound_at_residual_norm']
                    for item in peak_checks['controls']['compression'])
    if error <= 0. or not end['sensitivity']['local_accuracy_passed']:
        raise ValueError('Численная точность определяющей точки или окончания не подтверждена.')
    return dict(states=len(trace), at_endpoint=at_end, peak=peak['lambda'], terminal=end['factor'],
                critical_point=end['sensitivity']['point'], station=end['sensitivity']['station'], error=error)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', required=True, type=Path)
    output = parser.parse_args().out.resolve()
    output.mkdir(parents=True, exist_ok=False)
    fixture_files = COLD['FIXTURES']
    with ZipFile(fixture_files / 'CoupledASDMxTPostPeakExcel_20261203.zip') as archive:
        COLD['extract'](archive, output, 'Fixture/')
    with ZipFile(fixture_files / 'CoupledASDMaterialEndpointMaximum_20261204.zip') as archive:
        COLD['extract'](archive, output)
    source = output / 'full-50'
    tolerance, = struct.unpack('<d', (source / 'LambdaAccuracy.bin').read_bytes())
    report = {}
    for parts in (2, 4):
        folder = output / f'Step{parts}'
        independent = folder / 'Independent'
        independent.mkdir()
        report[parts] = verify(source, output / 'Fixture', folder, tolerance, independent)
    coarse, fine = report[2], report[4]
    same_witness = (coarse['critical_point'], coarse['station']) == (fine['critical_point'], fine['station'])
    if not same_witness or not coarse['at_endpoint'] or fine['at_endpoint']:
        raise ValueError('Не воспроизведены характер двух максимумов и определяющее сжатие.')
    estimate = abs(coarse['peak'] - fine['peak']) + coarse['error'] + fine['error']
    allowed = tolerance * min(coarse['peak'], fine['peak'])
    report['comparison'] = dict(error=estimate, allowable=allowed)
    if not 0. < estimate <= allowed:
        raise ValueError('Две оценки определяющей нагрузки выходят за общий допуск.')
    data = json.dumps(report, indent=2, allow_nan=False)
    (output / 'Comparison.json').write_text(data + '\n', encoding='utf-8')
    print(data)


if __name__ == '__main__':
    main()
