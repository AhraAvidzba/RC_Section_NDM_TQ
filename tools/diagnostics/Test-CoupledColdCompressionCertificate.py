"""ДЛЯ ТЕСТОВ: независимо проверяет холодный PathMx до явного ограничения сжатия ASD."""
import argparse
import hashlib
import io
import json
import os
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]


def verify_terminal_compression(source, fixture, records, values, native_coordinates):
    """Проверяет локальную точность предельной нагрузки на истории, возвращённой рабочим решателем."""
    diagnostics = ROOT / 'tools/diagnostics'
    reference = run_path(str(diagnostics/'Test-CoupledASDStepIntegration.py'))
    model, fields, trace = reference['model_from_case'](source, fixture)
    if not (values[0] == values[4] == 1 and values[3] == 2 and trace[-1, 0] == 1
            and values[1] == trace[-1, 1] and np.max(trace[trace[:, 0] == 1, 1]) == values[1]):
        raise ValueError('Ожидался конечный предел сжатия, не уступающий предыдущему максимуму.')
    model.TestReset(len(fields) - 1)
    use = records[-1]['concrete_use']
    prior = dict(factor=trace[-2, 1], compression_use=records[-2]['concrete_use'])
    if not 0.99 <= use <= 1 or use <= prior['compression_use']:
        raise ValueError('Конечная точка должна приближаться к пределу сжатия с допустимой стороны.')
    relative_accuracy, = struct.unpack('<d', (source/'LambdaAccuracy.bin').read_bytes())
    check = run_path(str(diagnostics/'Test-CoupledMyMinimaxCompression.py'))['TestTerminalSensitivity']
    result = check(model, fields[-1], values[1], use, prior, relative_accuracy)
    result['native_x'] = float(native_coordinates[result['station'] + 1, result['point'] - 1, 1])
    if not result['local_accuracy_passed'] or abs(result['native_x'] - result['stored']) > 1.e-10:
        raise ValueError('Не удалось подтвердить точность предельной нагрузки и фактическую координату материала.')
    return result


def verify_timeout_bound(source, trace):
    """Сверяет нижнюю границу при фиксированной квадратуре с историей, прошедшей независимый повтор."""
    status = (source/'Status.txt').read_text(encoding='utf-16').splitlines()[0]
    if status != 'TimeOut':
        raise ValueError(f'Проверка нижней границы требует TimeOut, получено {status!r}.')
    saved = (source/'ConfirmedLoadTrace.bin').read_bytes()
    if saved != (source/'LoadTrace.bin').read_bytes():
        raise ValueError('Возвращённая траектория отличается от траектории независимо проверенных полей.')
    if len(saved) != 4 + 16 * len(trace) or struct.unpack_from('<i', saved)[0] != len(trace):
        raise ValueError('Число точек в заголовке возвращённой траектории расходится с фактическим.')
    eligible = trace[trace[:, 0] == 1., 1]
    lower, = struct.unpack('<d', (source/'ConfirmedLower.bin').read_bytes())
    if not len(eligible) or not np.isfinite(lower) or lower != float(np.max(eligible)):
        raise ValueError(f'Достигнутая λ = {lower} не совпадает с максимумом при полной постоянной нагрузке.')
    return dict(lambda_reached=lower, states=len(trace), trace_sha256=hashlib.sha256(saved).hexdigest(),
                fields_sha256=hashlib.sha256((source/'History.bin').read_bytes()).hexdigest())


def TestMain():
    """Повторяет всю фактическую историю настоящим ASD, проверяет материал и локальную точность; эталон берётся из отдельного решения."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True)
    parser.add_argument('--audit-case', choices=('PathN', 'PathMx', 'PathMy', 'PathT', 'PathQx', 'PathQy', 'PathMxy', 'PathNMxy', 'PathAll6'))
    parser.add_argument('--mask', type=int, choices=range(1,64), metavar='1..63',
                        help='Независимо проверить историю строки с шестью признаками масштабирования.')
    parser.add_argument('--drop-percent', type=int, choices=range(1,100), metavar='1..99',
                        help='Проверить приёмку спада из папки с процентом после имени пути.')
    parser.add_argument('--verify-returned-timeout', action='store_true',
                        help='Для контрольного прямоугольника сверить возвращённую нижнюю границу с полями нативного повтора.')
    parser.add_argument('--verify-terminal-compression', action='store_true',
                        help='Проверить погрешность конечной нагрузки по линеаризации равновесия и принятому пределу сжатия.')
    args = parser.parse_args()
    if args.verify_terminal_compression and (not args.mask or args.drop_percent):
        parser.error('Для проверки конечного сжатия укажите --mask в полном режиме.')
    if args.mask and args.audit_case:
        parser.error('Задайте один источник пути.')
    if args.verify_returned_timeout and not args.mask:
        parser.error('Проверка возвращённой траектории требует --mask.')
    audit = bool(args.mask or args.audit_case)
    if args.drop_percent and not audit:
        parser.error('Для проверки спада требуется --audit-case или --mask.')
    case_name = args.audit_case or 'PathMx'
    saved_case = case_name + (str(args.drop_percent) if args.drop_percent else '')
    if args.mask:
        saved_case = ('peak' if args.drop_percent else 'full')+f'-{args.mask:02d}'
    source = args.run/saved_case
    output = args.run/('HistoryAudit-'+saved_case if audit else 'CompressionCertificate')
    output.mkdir(exist_ok=True)
    fixture = output/'Fixture'
    fixture.mkdir(exist_ok=True)
    archive_path = ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip'
    with ZipFile(archive_path) as archive:
        assert (source/'Limits.bin').read_bytes() == archive.read('Warm58/Limits.bin')
        if not audit:
            assert (source/'Input.bin').read_bytes() == archive.read('Warm58/Input.bin')
        for name in archive.namelist():
            if name.startswith('Full/Fixture/'):
                path = fixture/name.removeprefix('Full/Fixture/')
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(archive.read(name))
        control = output/'ControlSource.py'
        control.write_bytes(archive.read('Full/ControlSource.py'))
        reference_lambda = float(np.load(io.BytesIO(archive.read('Full/Accepted.npy')))[-1, 60])
    raw = (source/'History.bin').read_bytes()
    assert struct.unpack_from('<i', raw)[0] == 60
    fields = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 60).copy()
    raw = (source/'LoadTrace.bin').read_bytes()
    trace = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 2).copy()
    assert len(fields) == len(trace) >= 2 and trace[-1, 0] == 1.
    values = np.fromfile(source/'Result.bin', '<f8')
    if not audit:
        assert values[0] == 1. and values[4] == 1. and values[3] == 2.
    api = run_path(str(control))
    model = api['TestFrozenASDReference'](fixture)
    reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledVBARawCompression.py'))
    if not audit:
        _, _, _, _, rsc, rs, modulus = struct.unpack('<7d',(source/'ReadBack.bin').read_bytes())
        assert np.all(model.fyc[:,model.long]==rsc) and np.all(model.fyt[:,model.long]==rs) and model.E==modulus, 'Диаграмма продольной стали отличается от эталона Mx.'
    steel = reader['TestApplySteelReadback'](model, source)
    if audit:
        if args.mask:
            case_name = 'PathAll6'
        case = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases'][case_name]
        expected = struct.pack('<6dii5d', *case['loads'], 64+args.mask if args.mask else case['path'], case['order'], 8., case.get('spacing_mm', 37.5),
                               args.drop_percent or case.get('drop_percent', 0.), *case.get('reference_mm', (0., 0.)))
        assert (source/'Input.bin').read_bytes() == expected and case['order'] == 5
        reader['TestApplyInputPath'](model, source)
    model.fields, model.trace = fields, trace
    model.state = model.kernel.InitialTest((3, len(model.coords)))
    model.plastic = np.zeros((3, 20))
    model.back = np.zeros((3, 20))
    native = api['TestCreateNativeContext'](model, 0, output)
    offset = model.offset.copy()
    records = []
    final_trial = None
    for index, (field, (fraction, factor)) in enumerate(zip(fields, trace), 1):
        model.offset = fraction*offset
        _, errors, actual, _ = native.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
        _, np_errors, tolerance, cuse, suse, trial = model.TestEvaluate(field, factor)
        row = dict(index=index, lambda_value=float(factor), offset_fraction=float(fraction), errors_MPa=errors.tolist(),
                   numpy_errors_MPa=np_errors.tolist(), tolerance_MPa=float(tolerance), concrete_use=cuse, steel_use=suse,
                   passed=bool(max(max(errors), max(np_errors)) <= tolerance and max(cuse, suse) <= 1.))
        records.append(row)
        assert row['passed'], row
        if index < len(fields):
            model.TestResponse(field, True)
            native.ResponseTest(field, True)
        else:
            final_trial = trial
    coordinates = np.empty((3, model.nc, 2))
    saved = os.dup(2)
    try:
        with (output/'NativeReadback.log').open('wb') as log:
            os.dup2(log.fileno(), 2)
            for station in range(3):
                for point in range(model.nc):
                    coordinates[station, point] = native.ops.NDTest('GetResponse', int(station*len(model.coords)+point+1), 'equivalentTotalStrain')
    finally:
        os.dup2(saved, 2)
        os.close(saved)
        native.CloseTest()
    error = float(np.max(abs(coordinates[:, :, 1]-final_trial[2][1, :, :model.nc])))
    assert error < 1.e-10
    if audit:
        proof = dict(case=saved_case if args.mask else case_name, states=len(fields), native_all_states_passed=True,
                     native_concrete_coordinates_checked=3*model.nc, maximum_coordinate_error=error,
                     terminal_lambda=float(trace[-1, 1]), concrete_use=records[-1]['concrete_use'],
                     steel_use=records[-1]['steel_use'], longitudinal_steel=steel, vba_has_ultimate=bool(values[0]),
                     physical_limit_certified=False, records=records)
        if args.drop_percent and values[0] and values[2] > 0. and not values[4]:
            assert values[32] == args.drop_percent and trace[-1,1] == values[25]
            assert values[1] == values[2] and np.any((trace[:-1,0] == 1.) & (trace[:-1,1] == values[2]))
            actual_drop = 100.*(1.-trace[-1,1]/values[2])
            assert actual_drop >= args.drop_percent
            proof['verified_peak_drop'] = dict(peak_lambda=float(values[2]),requested_percent=args.drop_percent,
                                               actual_percent=float(actual_drop))
        if args.mask and values[0] and 'verified_peak_drop' not in proof:
            assert .99 <= max(records[-1]['concrete_use'], records[-1]['steel_use']) <= 1.+1.e-9
            assert np.any((trace[:,0] == 1.) & (trace[:,1] == values[1]))
            proof['verified_material_usage'] = max(records[-1]['concrete_use'], records[-1]['steel_use'])
        if args.verify_terminal_compression:
            proof['terminal_accuracy'] = verify_terminal_compression(source, fixture, records, values, coordinates)
            proof['physical_limit_certified'] = True
        if args.verify_returned_timeout:
            if values[0]:
                raise ValueError('У результата TimeOut не может быть установлен предельный множитель.')
            proof['verified_timeout_bound'] = verify_timeout_bound(source, trace)
        (output/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        print(json.dumps({key: value for key, value in proof.items() if key != 'records'}, indent=2), flush=True)
        return
    station, point = map(int, np.unravel_index(np.argmax(final_trial[2][1, :, :model.nc]), (3, model.nc)))
    field, factor = fields[-1], float(trace[-1, 1])
    target = float(model.TestRawCompression(field)[station, point])

    def TestResidual(candidate):
        """Дифференцирует тот же конечный шаг от неизменной предшествующей истории."""
        residual, _, _, _, _, _ = model.TestEvaluate(candidate, factor)
        return np.r_[residual, 30000.*(model.TestRawCompression(candidate)[station, point]-target)]

    residual = TestResidual(field)
    calculations = []
    actual_norm = max(.0001, max(records[-1]['errors_MPa']), max(abs(residual)))
    for step in (1.e-6, 5.e-7):
        columns = []
        for degree in range(60):
            perturbation = np.zeros(60)
            perturbation[degree] = step*model.scale[degree]
            columns.append((TestResidual(field+perturbation)-TestResidual(field-perturbation))/(2.*step))
        load_column = -(model.L@model.direction)*np.r_[np.ones(56), np.full(4, 30000.)]
        matrix = np.column_stack((*columns, np.r_[load_column, 0.]))
        unit = np.zeros(61)
        unit[-1] = 1.
        adjoint = np.linalg.solve(matrix.T, unit)
        calculations.append(dict(difference_step=step, adjoint_residual=float(max(abs(matrix.T@adjoint-unit))),
                                 lambda_uncertainty=actual_norm*float(sum(abs(adjoint)))))
    use = records[-1]['concrete_use']
    prior = records[-2]
    assert use > prior['concrete_use']
    remainder = (1.-use)*abs(factor-prior['lambda_value'])/(use-prior['concrete_use'])
    combined = remainder+max(row['lambda_uncertainty'] for row in calculations)
    requested = .02*factor
    assert .99 <= use <= 1. and combined <= requested
    assert factor == float(trace[:, 1].max()) and abs(factor-values[1]) < 1.e-10
    assert abs(use-values[20]) < 1.e-10 and values[5] <= 240.
    difference = abs(factor/reference_lambda-1.)
    assert difference <= .02
    proof = dict(schema='NDM-Test-ColdCompressionCertificate-1', cold_states=len(fields), native_all_states_passed=True,
                 native_concrete_coordinates_checked=3*model.nc, maximum_coordinate_error=error,
                 critical_point=point+1, critical_station=station-1, lambda_value=factor, concrete_use=use,
                 steel_use=records[-1]['steel_use'], seconds=float(values[5]), remaining_lambda_estimate=float(remainder),
                 actual_residual_norm_MPa=float(actual_norm), calculations=calculations, combined_lambda_estimate=float(combined),
                 requested_lambda_tolerance=requested, independent_reference_lambda=reference_lambda,
                 relative_difference_to_reference=difference, input_archive_sha256=hashlib.sha256(archive_path.read_bytes()).hexdigest(),
                 input_sha256={name: hashlib.sha256((source/name).read_bytes()).hexdigest() for name in ('Input.bin', 'Limits.bin', 'History.bin', 'LoadTrace.bin', 'Result.bin')},
                 cold_vba_limit_certified=True, full_acceptance_passed=False, records=records)
    np.save(output/'NativeTerminalCoordinates.npy', coordinates)
    (output/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    print(json.dumps({key: value for key, value in proof.items() if key != 'records'}, indent=2), flush=True)


if __name__ == '__main__':
    TestMain()
