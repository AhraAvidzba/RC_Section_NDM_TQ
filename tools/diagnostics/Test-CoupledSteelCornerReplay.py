"""ДЛЯ ТЕСТОВ. Повторяет поля My на фактической стали книги и нативном материале OpenSees ASDConcrete3D."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import shutil
import struct

import numpy as np


TOOLS = Path(__file__).parent
SHEAR = run_path(str(TOOLS / 'Test-CoupledShearReturn.py'))
CREATE = run_path(str(TOOLS / 'Test-CoupledASDStrainControl.py'))['TestCreateNativeContext']


def TestColdFields(case):
    """Читает полный журнал Excel с контрольными размерами массивов и фактической долей постоянной нагрузки."""
    with (case / 'History.bin').open('rb') as stream:
        width, = struct.unpack('<i', stream.read(4))
        assert width == 60
        fields = np.frombuffer(stream.read(), '<f8').reshape(-1, width)
    with (case / 'LoadTrace.bin').open('rb') as stream:
        count, = struct.unpack('<i', stream.read(4))
        trace = np.frombuffer(stream.read(), '<f8').reshape(-1, 2)
    assert count == len(trace) == len(fields)
    return [(f, a, b, None) for f, (a, b) in zip(fields, trace, strict=True)]


def TestRefinedFields(folder, up_to=None):
    """Восстанавливает принятые подшаги по журналу соответствующего разбиения."""
    proof = json.loads((folder / 'Subdivision.json').read_bytes())
    records = []
    for segment in proof['segments']:
        if up_to is not None and segment['index'] > up_to:
            break
        assert 'failure' not in segment and len(segment['substeps']) == proof['subdivisions']
        for part, step in enumerate(segment['substeps'], 1):
            field = np.load(folder / f"Segment{segment['index']}Part{part}.npy")
            records.append((field[:60], 1., field[60], step['verified']))
    return records


def TestWorkbookSteps(folder, prefix):
    """Сверяет точный префикс частной книги и читает только самостоятельно решённые VBA приращения."""
    packet = (folder / 'SpatialArc.bin').read_bytes()
    width, length, seeded = struct.unpack_from('<iii', packet)
    assert (width, length, seeded) == (60, len(prefix), 0)
    saved = np.frombuffer(packet, '<f8', offset=44).reshape(length, width)
    np.testing.assert_array_equal(saved, [item[0] for item in prefix])
    assert json.loads((folder / 'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    targets = np.fromfile(folder / 'ASDStrainTargets.bin', '<f8')
    records = []
    for target, path in zip(targets, sorted(folder.glob('ASDStrainStep_*.bin')), strict=True):
        data = np.fromfile(path, '<f8')
        if data[0]:
            assert len(data) == 74 and 0. < data[3] <= 1.
            records.append((data[14:], 1., data[1], dict(vba_material=data[3], target=target,
                            resultant_N_Nmm=data[8:14].tolist())))
        else:
            assert len(data) == 8
    series = np.fromfile(folder / 'ASDStrainSeries.bin', '<f8')
    assert len(records) == int(series[8]) and records[-1][2] == series[1]
    return records


def TestReplay(folder, case, records):
    """Проверяет равновесие, историю двух координат ASD и обе стали в каждом принятом состоянии."""
    folder.mkdir()
    model = SHEAR['TestModel'](folder, case)
    limits = np.fromfile(case / 'ReadBack.bin', '<f8')[:3]
    ctx = CREATE(model, 0, folder)
    coords = np.zeros((3, model.nc, 2))
    worst = maximum = 0.
    try:
        for field, fraction, factor, expected in records:
            if expected and 'target' in expected:
                # Точка 70 и станция +1 проверяются по обратному чтению конкретного опыта.
                assert 30000. * abs(model.TestRawCompression(field)[2, 69] - expected['target']) <= .0001
            row, coords = SHEAR['TestRecord'](ctx, model, field, factor, fraction * model.offset,
                                              model.direction, limits, np.zeros(60), coords)
            worst = max(worst, row['max_error_MPa'] / row['tolerance_MPa'])
            maximum = max(maximum, factor)
            if expected:
                delta = (np.array(row['resultant_N_Nmm']) - expected['resultant_N_Nmm']) / model.force_scales
                assert np.max(abs(delta)) < 1.e-8
                if 'vba_material' in expected:
                    assert abs(max(row[k] for k in ('compression_use', 'bar_use', 'hoop_use')) - expected['vba_material']) < 1.e-9
                else:
                    for key in ('compression_use', 'bar_use', 'hoop_use'):
                        assert abs(row[key] - expected[key]) < 1.e-10
        coordinate_error = float(np.max(abs(SHEAR['TestReadCoordinates'](ctx) - coords)))
        assert coordinate_error < 1.e-10
        return dict(count=len(records), maximum_lambda=float(maximum), final=row,
                    maximum_residual_over_tolerance=worst, coordinate_error=coordinate_error)
    finally:
        ctx.CloseTest()


def TestYieldDiagnostic(folder, case, cold):
    """Разделяет вклад смены касательной стали и отклик остальных точек в секущем прогнозе."""
    guide = run_path(str(TOOLS / 'Test-CoupledSteelCorner.py'))
    folder.mkdir()
    model = SHEAR['TestModel'](folder, case)
    for field, _, _, _ in cold[:88]:
        model.TestResponse(field, True)
    prior, anchor = cold[86][0], cold[87][0]
    projection, bar = guide['CONTROL']['TestBarProjection'](model, anchor, (.018, .025, .001))
    step = 2.e-6
    corner = guide['TestCorner'](model, prior, anchor, projection, bar, projection @ anchor + step)
    seed = corner.prediction
    increment = step / (projection @ (anchor - prior))
    factor = cold[87][2] + increment * (cold[87][2] - cold[86][2])
    raw, errors, tolerance, *_ = model.TestEvaluate(seed, factor)
    difference, _, active = corner.TestSteel(seed, np.zeros(3, dtype=bool))
    extrapolation = corner.steel_weak @ difference
    assert active.all() and errors[2] <= tolerance < abs(raw[52])
    # Численная производная проверяется при том же самом неизменном наборе внутренних переменных.
    direction = corner.basis[:, 15]
    free = seed[:56]
    h = .0001
    numerical = (corner.TestField(free + h * direction, None)[2] -
                 corner.TestField(free - h * direction, None)[2]) / (2 * h)
    tangent = SHEAR['TestTangent'](model, seed)
    analytic = corner.left @ tangent[:56, :56] @ direction
    derivative_error = np.linalg.norm(analytic - numerical) / np.linalg.norm(numerical)
    assert derivative_error < 1.e-5
    j = corner.bar
    margin = model.fyt[0, j] + model.back[:, j] - model.E * (corner.stations @ anchor - model.plastic[:, j])
    return dict(point=bar['point'], yield_margins_MPa=margin.tolist(), steel_strain_increment=step,
                seed_factor=float(factor), resultant_error_MPa=float(errors[2]), tolerance_MPa=float(tolerance),
                gradient_rows_MPa=raw[52:56].tolist(), elastic_extrapolation_rows_MPa=(raw[52:56]+extrapolation[52:56]).tolist(),
                derivative_relative_error=float(derivative_error))


def TestRerunExcel(work, source_book, evidence, prefix, case):
    """Запускает готовый префикс в новой частной книге и проверяет каждое вновь полученное равновесие."""
    api = run_path(str(TOOLS / 'Run-CoupledCapacityRegression.py'))
    work.mkdir()
    book = api['prepare'](work, source_book)
    folder = work / 'WarmMy'
    folder.mkdir()
    for name in ('Input.bin', 'Limits.bin', 'SpatialArc.bin', 'ASDStrainAutomatic.flag',
                 'ASDStrainSeries.flag', 'ASDStrainControl.bin'):
        shutil.copyfile(evidence / name, folder / name)
    api['run_ps'](work / 'tools/build_workbook/Run-Audit03Watchdog.ps1', [
        '-SourceWorkbook', book, '-ReportPath', 'WarmMy/Probe.txt',
        '-Macro', 'modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
        '-MacroArgument1', folder, '-TimeoutSeconds', '290'], work, folder / 'Runner.log')
    point, side = struct.unpack_from('<ii', (folder / 'ASDStrainSelectedControl.bin').read_bytes())
    assert (point, side) == (70, 1)
    tail = TestWorkbookSteps(folder, prefix)
    actual = TestReplay(work / 'Native', case, prefix + tail)
    target = np.fromfile(evidence / 'ASDStrainSeries.bin', '<f8')[3]
    assert actual['final']['compression_use'] >= target - .0001 / (30000. * .001)
    return actual


def TestMain():
    """Проверяет все зафиксированные разбиения, исходный и экспериментальный холодные поиски, продолжение в Excel."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--data', type=Path, required=True)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--workbook', type=Path, help='Дополнительно повторить семь проб или их продолжение в частной книге Excel.')
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=False)
    case = args.data / 'Cold'
    cold = TestColdFields(case)
    result = dict(Cold=TestReplay(args.out / 'Cold', case, cold))
    for count in (2, 4, 8):
        name = f'End{count}'
        tail = TestRefinedFields(args.data / name)
        result[name] = TestReplay(args.out / name, case, cold[:88] + tail)
    vba = args.data / 'VBA'
    assert all((vba / n).read_bytes() == (case / n).read_bytes() for n in ('Limits.bin', 'Input.bin'))
    point, side = struct.unpack_from('<ii', (vba / 'ASDStrainSelectedControl.bin').read_bytes())
    assert (point, side) == (70, 1)
    prefix = cold[:88] + TestRefinedFields(args.data / 'End4', up_to=30)
    result['VBA'] = TestReplay(args.out / 'VBA', case, prefix + TestWorkbookSteps(vba, prefix))
    repeated = args.data / 'RepeatedVBA'
    if repeated.is_dir():
        assert all((repeated / n).read_bytes() == (vba / n).read_bytes()
                   for n in ('Limits.bin', 'Input.bin', 'ASDStrainSelectedControl.bin', 'SpatialArc.bin'))
        result['RepeatedVBA'] = TestReplay(args.out / 'RepeatedVBA', case, prefix + TestWorkbookSteps(repeated, prefix))
    candidate = args.data / 'WeightedCold'
    if candidate.is_dir():
        result['WeightedCold'] = TestReplay(args.out / 'WeightedCold', candidate, TestColdFields(candidate))
    guard = args.data / 'StagnationCold'
    if guard.is_dir():
        result['StagnationCold'] = TestReplay(args.out / 'StagnationCold', guard, TestColdFields(guard))
    details = TestYieldDiagnostic(args.out / 'Yield', case, cold)
    (args.out / 'Yield.json').write_text(json.dumps(details, indent=2), encoding='utf-8')
    (args.out / 'Audit.json').write_text(json.dumps(result, indent=2), encoding='utf-8')
    if args.workbook:
        result['NewExcel'] = TestRerunExcel(args.out / 'NewExcel', args.workbook, vba, prefix, case)
        (args.out / 'Audit.json').write_text(json.dumps(result, indent=2), encoding='utf-8')
    for name, row in result.items():
        print(name, row['count'], row['maximum_lambda'], row['final']['compression_use'], flush=True)


if __name__ == '__main__':
    TestMain()
