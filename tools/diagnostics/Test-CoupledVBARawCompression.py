"""ДЛЯ ТЕСТОВ: компилирует рабочую меру сжатия ASD и проверяет собственный шаг VBA на неизменном префиксе."""
import argparse
from datetime import datetime
import json
import os
import struct
from pathlib import Path
from runpy import run_path
from uuid import uuid4
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ')


def TestCaseFolder(work):
    """Находит единственный явно сохранённый вход префикса, не предполагая номер состояния."""
    paths = list(work.glob('Warm*/Expected.json'))
    assert len(paths) == 1, paths
    return paths[0].parent


def TestControl(folder):
    """Читает фактически выбранную VBA точку; при ручном тесте читает явный вход."""
    selected = folder/'ASDStrainSelectedControl.bin'
    if selected.is_file():
        point, side, value, limit, target = struct.unpack('<ii3d', selected.read_bytes())
        return point, side, target
    return struct.unpack('<iid', (folder/'ASDStrainControl.bin').read_bytes())


def TestApplyInputPath(model, folder, *, quadrature_order=5):
    """Восстанавливает все шесть компонент контрольного пути и перенос к центру из фактической записи входа."""
    values = struct.unpack('<6dii5d', (folder/'Input.bin').read_bytes())
    assert values[7:10] == (quadrature_order, 8., 37.5)
    components = np.array(values[:6])
    masks = {1:(0,), 2:(1,), 3:(2,), 4:(3,), 5:(4,), 6:(5,), 7:tuple(range(6)), 8:(1, 2), 9:(0, 1, 2)}
    selected = np.zeros(6, bool)
    path_code = values[6]
    if 65 <= path_code <= 127:
        selected = np.array([bool((path_code-64) & (1 << component)) for component in range(6)])
    else:
        selected[list(masks[path_code])] = True

    def TestAtCenter(load):
        """Переносит полный силовой винт с пользовательским эксцентриситетом без округления."""
        n, mx, my, torsion, qx, qy = load
        x, y = values[-2:]
        return np.array([n, mx+y*n, my+x*n, torsion+x*qy-y*qx, qx, qy])

    model.offset = TestAtCenter(np.where(selected, 0., components))
    model.direction = TestAtCenter(np.where(selected, components, 0.))


def TestApplySteelReadback(model, folder):
    """Задаёт прочности продольной стали по фактическому чтению книги, сохраняя собственную диаграмму хомута."""
    sc, st, bc, _, compression, tension, modulus = struct.unpack('<7d',(folder/'ReadBack.bin').read_bytes())
    assert (sc, st, bc) == struct.unpack('<3d',(folder/'Limits.bin').read_bytes())
    if modulus != model.E or not (np.isfinite(compression) and np.isfinite(tension) and min(compression,tension)>0.):
        raise ValueError('Модуль или прочности продольной арматуры не согласованы с моделью контрольного сечения.')
    model.fyc[:,model.long] = compression
    model.fyt[:,model.long] = tension
    return dict(compression_MPa=compression,tension_MPa=tension,modulus_MPa=modulus)


def TestSelection(model, folder):
    """Проверяет автоматический выбор по всему независимому массиву принятого сжатия, включая нулевые силовые веса."""
    selected = folder/'ASDStrainSelectedControl.bin'
    if not selected.is_file():
        return True
    point, side, value, limit, target = struct.unpack('<ii3d', selected.read_bytes())
    compression = model.state[2][1, :, :model.nc]
    return bool(abs(value-float(compression.max())) < 1.e-10 and
                abs(value-float(compression[side+1, point-1])) < 1.e-10 and
                limit == .001 and abs(target-value-.01*limit) < 1.e-15)


def TestVerifyWarm(work):
    """Проверяет величины новых читателей и поле VBA независимым NumPy и настоящим ASDConcrete3D от той же истории."""
    TestVerifyWarmFixture(work)
    fixture_folder = work/'Fixture'
    code = work/'ResearchControlSource.py'
    reference = run_path(str(code))
    model = reference['TestFrozenASDReference'](fixture_folder)
    folder = TestCaseFolder(work)
    TestApplyInputPath(model, folder)
    if (folder/'ReadBack.bin').is_file():
        TestApplySteelReadback(model, folder)
    prefix = json.loads((folder/'Expected.json').read_bytes())['fixed_prefix_count']
    if (work/'FrozenFields.npy').is_file():
        model.fields = np.load(work/'FrozenFields.npy')
        model.trace = np.load(work/'FrozenTrace.npy')
        prefix = len(model.fields)
    extra_path = work/'AdditionalHistory.npy'
    if extra_path.is_file():
        extra = np.load(extra_path)
        model.fields = np.vstack((model.fields, extra[:, :60]))
        model.trace = np.vstack((model.trace, np.column_stack((np.ones(len(extra)), extra[:, 60]))))
        prefix += len(extra)
    model.TestReset(prefix)
    gradients = np.fromfile(folder/'ASDStrainGradients.bin', '<f8').reshape(-1, 16)
    raw = model.TestRawCompression(model.anchor)
    maximum = max(abs(row[2]-raw[int(row[1])+1, int(row[0])-1]) for row in gradients)
    result = dict(maximum_coordinate_error=float(maximum), values_passed=bool(maximum <= 1.e-10))
    result['automatic_selection_passed'] = TestSelection(model, folder)
    result['values_passed'] = result['values_passed'] and result['automatic_selection_passed']
    data = np.fromfile(folder/'ASDStrainResult.bin', '<f8')
    if data[0] == 1.:
        field, factor = data[14:], data[1]
        point, side, target = TestControl(folder)
        native = reference['TestVerifyNative'](model, prefix, field, factor, side+1, point-1, folder)
        result['control_error_MPa'] = float(30000.*(model.TestRawCompression(field)[side+1, point-1]-target))
        result['native'] = native
        result['material_use_error'] = abs(native['concrete_use']-data[3])
        result['force_packet_error_MPa'] = float(max(abs((np.array(native['forces'])-data[8:14])/model.force_scales)))
        result['passed'] = bool(result['values_passed'] and native['passed'] and abs(result['control_error_MPa']) <= .0001 and result['material_use_error'] < 1.e-10 and result['force_packet_error_MPa'] < 1.e-8)
    else:
        result['passed'] = False
    (folder/'IndependentVerification.json').write_text(json.dumps(result, indent=2)+'\n', encoding='utf-8')
    return result


def TestVerifySeries(work):
    """Проверяет все собственные опубликованные поля и последовательность принятия; неудачные пробы не меняют независимый материал."""
    TestVerifyWarmFixture(work)
    reference = run_path(str(work/'ResearchControlSource.py'))
    model = reference['TestFrozenASDReference'](work/'Fixture')
    folder = TestCaseFolder(work)
    TestApplyInputPath(model, folder)
    if (folder/'ReadBack.bin').is_file():
        TestApplySteelReadback(model, folder)
    prefix = json.loads((folder/'Expected.json').read_bytes())['fixed_prefix_count']
    if (work/'FrozenFields.npy').is_file():
        model.fields = np.load(work/'FrozenFields.npy')
        model.trace = np.load(work/'FrozenTrace.npy')
        prefix = len(model.fields)
    model.TestReset(prefix)
    assert TestSelection(model, folder), 'Автоматический выбор не совпал с независимым максимумом сжатия.'
    ctx = reference['TestCreateNativeContext'](model, prefix, folder)
    point, side, first_target = TestControl(folder)
    targets = np.fromfile(folder/'ASDStrainTargets.bin', '<f8')
    paths = sorted(folder.glob('ASDStrainStep_*.bin'))
    assert len(targets) == len(paths)
    records, accepted = [], []
    for path, target in zip(paths, targets):
        data = np.fromfile(path, '<f8')
        row = dict(file=path.name, solved=bool(data[0]), accepted=False, target=float(target))
        if data[0] == 1.:
            assert len(data) == 74
            field, factor = data[14:], data[1]
            _, errors, forces, _ = ctx.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
            _, _, tolerance, cuse, suse, _ = model.TestEvaluate(field, factor)
            control = 30000.*(model.TestRawCompression(field)[side+1, point-1]-target)
            row.update(lambda_value=float(factor), native_errors_MPa=errors.tolist(), tolerance_MPa=float(tolerance),
                       control_error_MPa=float(control), concrete_use=cuse, steel_use=suse,
                       material_packet_error=float(abs(max(cuse, suse)-data[3])),
                       force_packet_error_MPa=float(max(abs((forces-data[8:14])/model.force_scales))))
            row['passed'] = bool(max(errors) <= tolerance and abs(control) <= .0001 and row['material_packet_error'] < 1.e-9 and row['force_packet_error_MPa'] < 1.e-8)
            assert row['passed'], row
            if max(cuse, suse) <= 1. and factor <= 100.:
                row['accepted'] = True
                accepted.append(np.r_[field, factor])
                ctx.ResponseTest(field, True)
                model.TestResponse(field, True)
        records.append(row)
    coordinates = np.empty((3, model.nc, 2))
    saved = os.dup(2)
    try:
        with (folder/'NativeSeriesReadback.log').open('wb') as log:
            os.dup2(log.fileno(), 2)
            for station_index in range(3):
                for point_index in range(model.nc):
                    coordinates[station_index, point_index] = ctx.ops.NDTest('GetResponse', int(station_index*len(model.coords)+point_index+1), 'equivalentTotalStrain')
    finally:
        os.dup2(saved, 2)
        os.close(saved)
    ctx.CloseTest()
    coordinate_error = float(np.max(abs(coordinates[:, :, 1]-model.state[2][1, :, :model.nc])))
    use = float(coordinates[:, :, 1].max())/.001
    result = dict(records=records, accepted_count=len(accepted), terminal_native_use=use,
                  terminal_coordinate_error=coordinate_error,
                  passed=bool(coordinate_error < 1.e-10 and .99 <= use <= 1.),
                  initial_prefix=prefix, point=point, station=side, cold_vba_limit_certified=False)
    np.save(folder/'VBAAccepted.npy', np.array(accepted))
    np.save(folder/'NativeTerminalCoordinates.npy', coordinates)
    (folder/'IndependentSeriesVerification.json').write_text(json.dumps(result, indent=2)+'\n', encoding='utf-8')
    return result


def TestVerifyWarmFixture(work):
    """Распаковывает неизменный физический вход и независимый контрольный класс без подстановки его решения в VBA."""
    fixture_folder = work/'Fixture'
    fixture_folder.mkdir(exist_ok=True)
    with ZipFile(ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip') as archive:
        for name in archive.namelist():
            if name.startswith('Full/Fixture/'):
                path = fixture_folder/name.removeprefix('Full/Fixture/')
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(archive.read(name))
        (work/'ResearchControlSource.py').write_bytes(archive.read('Full/ControlSource.py'))


def TestMain():
    """Внешнее поле используется только для сравнения; макрос начинает из собственного принятого поля и истории."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--series', action='store_true')
    parser.add_argument('--refine-from', type=Path)
    parser.add_argument('--prefix', type=int, default=58)
    parser.add_argument('--automatic-control', action='store_true')
    parser.add_argument('--initial-step-fraction', type=float, default=1.)
    parser.add_argument('--check-force-projection', action='store_true')
    parser.add_argument('--full-reading-projection', action='store_true')
    args = parser.parse_args()
    work = BASE/'NativeSpatialArc'/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'VBARawCompression-'+uuid4().hex[:8])
    work.mkdir()
    print(work, flush=True)
    patches = work/'Patches'
    patches.mkdir()
    names = ('CConcreteCapacityHistoryTest.cls', 'modTestConcreteCapacityPaths.bas')
    for name in names:
        (patches/name).write_bytes((ROOT/'tests'/name).read_bytes())
    material_names = ('CCoupledASDFlow.cls', 'CCoupledASDTangent.cls', 'CCoupledConcreteBackbone.cls', 'CCoupledConcreteResponse.cls', 'CCoupledReinforcedResponse.cls')
    for name in material_names:
        (patches/name).write_bytes((ROOT/'src/Materials'/name).read_bytes())
    (patches/'CCoupledMaterialConstraint.cls').write_bytes((ROOT/'src/Solver/CCoupledMaterialConstraint.cls').read_bytes())
    api = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    api['prepare'].__globals__['MODULES'] = names+material_names+('CCoupledMaterialConstraint.cls',)
    newton = ROOT/'src/Solver/CCoupledNewtonSolver.cls'
    if args.full_reading_projection:
        text = newton.read_text('utf-8')
        token = 'forceEquationsOnly:=HasPrincipalBoundaries'
        assert text.count(token) == 1
        newton = patches/'CCoupledNewtonSolver.cls'
        newton.write_text(text.replace(token, 'forceEquationsOnly:=False'), encoding='utf-8')
    book = api['prepare'](work, BASE/'CriteriaWorkbook_20261201/RC_Section_NDM_Criteria.xlsm',
        deformation_controller=ROOT/'src/Solver/CCoupledDeformationContinuation.cls',
        newton_solver=newton, test_modules_dir=patches)
    assert 2 <= args.prefix <= 58
    folder = work/f'Warm{args.prefix}'
    folder.mkdir()
    with ZipFile(ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip') as fixture:
        for name in fixture.namelist():
            if name.startswith('Warm58/'):
                (folder/Path(name).name).write_bytes(fixture.read(name))
    if args.prefix != 58:
        with ZipFile(ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip') as archive:
            raw = archive.read('Full/Fixture/History.bin')
            fields = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 60)[:args.prefix]
            trace = np.frombuffer(archive.read('Full/Fixture/LoadTrace.bin'), '<f8', offset=4).reshape(-1, 2)[:args.prefix]
        (folder/'SpatialArc.bin').write_bytes(struct.pack('<iiidddd', 60, args.prefix, 0, 1.e-6, trace[-2, 1], trace[-1, 1], trace[-1, 1])+fields.astype('<f8').tobytes())
        expected = json.loads((folder/'Expected.json').read_bytes())
        expected['fixed_prefix_count'] = args.prefix
        expected['lambda_value'] = None
        (folder/'Expected.json').write_text(json.dumps(expected, indent=2)+'\n', encoding='utf-8')
    if args.automatic_control:
        (folder/'ASDStrainAutomatic.flag').touch()
    if args.check_force_projection:
        (folder/'ASDForceProjectionTest.flag').touch()
    if args.series:
        (folder/'ASDStrainSeries.flag').touch()
        assert 1./16. <= args.initial_step_fraction <= 1.
        if args.initial_step_fraction != 1.:
            (folder/'ASDStrainInitialStep.bin').write_bytes(struct.pack('<d', args.initial_step_fraction))
    else:
        assert args.initial_step_fraction == 1.
    if args.refine_from:
        assert not args.series
        assert args.prefix == 58 and not args.automatic_control
        source = TestCaseFolder(args.refine_from)
        own = np.load(source/'VBAAccepted.npy')
        packet_paths = sorted(source.glob('ASDStrainStep_*.bin'))
        targets = np.fromfile(source/'ASDStrainTargets.bin', '<f8')
        last_target = None
        for path, target in zip(packet_paths, targets):
            data = np.fromfile(path, '<f8')
            if len(data) == 74 and np.array_equal(data[14:], own[-1, :60]):
                last_target = float(target)
        assert last_target is not None
        with ZipFile(ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip') as archive:
            raw = archive.read('Full/Fixture/History.bin')
            original = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 60)
            trace = np.frombuffer(archive.read('Full/Fixture/LoadTrace.bin'), '<f8', offset=4).reshape(-1, 2)
        before = np.vstack((original, own[:-1, :60]))
        factors = np.r_[trace[:, 1], own[:-1, 60]]
        np.save(work/'AdditionalHistory.npy', own[:-1])
        (folder/'SpatialArc.bin').write_bytes(struct.pack('<iiidddd', 60, len(before), 1, 1.e-6, factors[-2], factors[-1], own[-1, 60])+before.astype('<f8').tobytes()+own[-1, :60].astype('<f8').tobytes())
        (folder/'ASDStrainControl.bin').write_bytes(struct.pack('<iid', 70, 1, last_target))
        (folder/'ASDStrainTolerance.bin').write_bytes(struct.pack('<2d', .0001, 1.e-8))
        expected = json.loads((folder/'Expected.json').read_bytes())
        expected.update(lambda_value=float(own[-1, 60]), source_vba_run=str(args.refine_from), own_seed=True, frozen_history_count=len(before), compression_target=last_target)
        (folder/'Expected.json').write_text(json.dumps(expected, indent=2)+'\n', encoding='utf-8')
    api['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1', ['-SourceWorkbook', book,
        '-ReportPath', f'{folder.name}/Probe.txt', '-Macro', 'modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
        '-MacroArgument1', folder, '-TimeoutSeconds', '290' if args.series else '170'], work, folder/'Runner.log')
    assert json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    gradients = np.fromfile(folder/'ASDStrainGradients.bin', '<f8').reshape(-1, 16)
    projection_proof = None
    if args.check_force_projection:
        projection = np.fromfile(folder/'ASDForceProjectionTest.bin', '<f8').reshape(-1, 3)
        assert projection.shape == (18, 3) and np.all(projection[:, 2] == 0.)
        np.testing.assert_array_equal(projection[:, :2], np.array([(mode, matrix) for mode in range(9) for matrix in range(2)]))
        projection_proof = dict(cases=len(projection), maximum_error=float(projection[:, 2].max()), exact=True)
    if args.series:
        data = np.fromfile(folder/'ASDStrainSeries.bin', '<f8')
        proof = dict(material_neighborhood_reached=bool(data[0]), terminal_lambda=float(data[1]), maximum_lambda=float(data[2]),
                     material_use=float(data[3]), seconds=float(data[7]), accepted_count=int(data[8]), attempts=int(data[9]),
                     maximum_gradient_error=float(max(gradients[:, -1])), cold_vba_limit_certified=False)
        proof['independent_verification'] = TestVerifySeries(work)
        if projection_proof is not None:
            proof['force_equation_projection'] = projection_proof
        (work/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        summary = dict(proof)
        summary['independent_verification'] = {key: value for key, value in proof['independent_verification'].items() if key != 'records'}
        print(summary, flush=True)
        if not proof['material_neighborhood_reached'] or not proof['independent_verification']['passed']:
            raise SystemExit(1)
        return
    data = np.fromfile(folder/'ASDStrainResult.bin', '<f8')
    proof = dict(solved=bool(data[0]), lambda_value=float(data[1]), seconds=float(data[2]), material_use=float(data[3]),
                 steel_use=float(data[4]), iterations=float(data[7]), gradient_count=len(gradients),
                 maximum_gradient_error=float(max(gradients[:, -1])), cold_vba_limit_certified=False)
    if projection_proof is not None:
        proof['force_equation_projection'] = projection_proof
    if proof['solved']:
        assert len(data) == 74
        expected = json.loads((folder/'Expected.json').read_bytes())
        proof['relative_lambda_difference'] = abs(data[1]/expected['lambda_value']-1.) if expected['lambda_value'] else None
        np.save(folder/'VBAField.npy', np.r_[data[14:], data[1]])
        proof['independent_verification'] = TestVerifyWarm(work)
        if (folder/'ASDStrainUncertainty.bin').is_file():
            uncertainty = np.fromfile(folder/'ASDStrainUncertainty.bin', '<f8')
            proof['uncertainty_estimated'] = bool(uncertainty[0])
            proof['lambda_uncertainty'] = float(uncertainty[1])
    (work/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    print(proof, flush=True)
    if not proof['solved'] or proof['material_use'] > 1. or proof['maximum_gradient_error'] > 5.e-5 or (proof['relative_lambda_difference'] is not None and proof['relative_lambda_difference'] > .02) or not proof['independent_verification']['passed']:
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
