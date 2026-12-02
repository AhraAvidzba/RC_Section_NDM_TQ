"""ДЛЯ ТЕСТОВ: сравнивает доступность следующего материального равновесия от фактической холодной истории VBA."""
import argparse
from datetime import datetime
import hashlib
import json
import shutil
import struct
from pathlib import Path
from runpy import run_path
from uuid import uuid4
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc')


def TestMain():
    """Повторяет реальные принятые поля, затем проверяет два собственных старта TRF; новое поле в VBA не импортируется."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True)
    parser.add_argument('--case', choices=('PathMx', 'PathMy', 'PathQx', 'PathQy'), default='PathMx')
    parser.add_argument('--seconds', type=float, default=25.)
    parser.add_argument('--vba', action='store_true')
    parser.add_argument('--series', action='store_true')
    parser.add_argument('--material-step', type=float, default=.01)
    parser.add_argument('--seed', choices=('secant', 'accepted'), default='secant')
    parser.add_argument('--drive-difference-factor', type=int, choices=(1, 10, 100), default=1)
    parser.add_argument('--newton-solver', type=Path, help='Явный частный исходник для сравнительной VBA-пробы; внешний результат в старт не передаётся.')
    args = parser.parse_args()
    assert not args.series or args.vba
    assert args.drive_difference_factor == 1 or args.vba
    assert args.newton_solver is None or (args.vba and args.drive_difference_factor == 1)
    assert 0. < args.seconds <= 60.
    assert 0. < args.material_step <= .1
    folder = BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'FrozenCompressionProbe-'+uuid4().hex[:8])
    folder.mkdir()
    (folder/'TestSource.py').write_bytes(Path(__file__).read_bytes())
    source = args.run/args.case
    print(folder, flush=True)
    fixture = folder/'Fixture'
    fixture.mkdir()
    with ZipFile(ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip') as archive:
        case = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases'][args.case]
        expected = struct.pack('<6dii5d', *case['loads'], case['path'], case['order'], 8., case.get('spacing_mm', 37.5),
                               case.get('drop_percent', 0.), *case.get('reference_mm', (0., 0.)))
        assert (source/'Input.bin').read_bytes() == expected
        assert (source/'Limits.bin').read_bytes() == archive.read('Warm58/Limits.bin')
        for name in archive.namelist():
            if name.startswith('Full/Fixture/'):
                path = fixture/name.removeprefix('Full/Fixture/')
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(archive.read(name))
        (folder/'ControlSource.py').write_bytes(archive.read('Full/ControlSource.py'))
    api = run_path(str(folder/'ControlSource.py'))
    model = api['TestFrozenASDReference'](fixture)
    material_reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledVBARawCompression.py'))
    material_reader['TestApplyInputPath'](model, source)
    material_reader['TestApplySteelReadback'](model, source)
    raw = (source/'History.bin').read_bytes()
    assert int.from_bytes(raw[:4], 'little') == 60
    fields = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 60).copy()
    raw = (source/'LoadTrace.bin').read_bytes()
    trace = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 2).copy()
    assert len(fields) == len(trace) and len(fields) >= 2 and trace[-1, 0] == 1.
    model.fields = fields
    model.trace = trace
    model.TestReset(len(fields))
    station, point = map(int, np.unravel_index(np.argmax(model.state[2][1, :, :model.nc]), (3, model.nc)))
    measure = float(model.state[2][1, station, point])
    previous_measure = float(model.previous_state[2][1, station, point])
    step = args.material_step*float(np.fromfile(source/'Limits.bin', '<f8')[2])
    anchor, factor = fields[-1].copy(), float(trace[-1, 1])
    prediction = np.r_[anchor, factor]
    if measure > previous_measure:
        ratio = step/(measure-previous_measure)
        prediction[:60] += ratio*(anchor-fields[-2])
        prediction[60] += ratio*(factor-trace[-2, 1])
    proof = dict(source_run=str(args.run), case=args.case, offset=model.offset.tolist(), direction=model.direction.tolist(), prefix=len(fields), point=point+1, station=station-1,
                 initial_lambda=factor, initial_use=measure/.001, target=measure+step,
                 input_sha256={name: hashlib.sha256((source/name).read_bytes()).hexdigest()
                               for name in ('Input.bin', 'Limits.bin', 'ReadBack.bin', 'History.bin', 'LoadTrace.bin')},
                 records=[], cold_vba_limit_certified=False, physical_limit_certified=False)
    np.save(folder/'FrozenFields.npy', fields)
    np.save(folder/'FrozenTrace.npy', trace)
    for mode, seed in (('OwnSecant', prediction), ('OwnAccepted', None)):
        case = folder/mode
        case.mkdir()
        candidate, row = api['TestSolveRawControl'](model, anchor, factor, station, point, measure+step, args.seconds, initial=seed)
        row['mode'] = mode
        if candidate is not None:
            np.save(case/'Candidate.npy', candidate)
        if row['outcome'] == 'EquilibriumCandidate':
            row['native'] = api['TestVerifyNative'](model, len(fields), candidate[:60], float(candidate[60]), station, point, case)
            assert row['native']['passed']
        proof['records'].append(row)
        (folder/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        print(row, flush=True)
    if args.vba:
        case = folder/f'Warm{len(fields)}'
        case.mkdir()
        for name in ('Input.bin', 'Limits.bin', 'ReadBack.bin'):
            shutil.copyfile(source/name, case/name)
        if (source/'ReferenceSteel.bin').exists():
            shutil.copyfile(source/'ReferenceSteel.bin',case/'ReferenceSteel.bin')
        (case/'SpatialArc.bin').write_bytes(struct.pack('<iiidddd', 60, len(fields), 1, 1.e-6, float(trace[-2, 1]), factor, float(prediction[60]))+
                                           fields.astype('<f8').tobytes()+prediction[:60].astype('<f8').tobytes())
        if args.seed == 'accepted':
            (case/'SpatialArc.bin').write_bytes(struct.pack('<iiidddd', 60, len(fields), 1, 1.e-6, float(trace[-2, 1]), factor, factor)+
                                               fields.astype('<f8').tobytes()+anchor.astype('<f8').tobytes())
        (case/'ASDStrainControl.bin').write_bytes(struct.pack('<iid', point+1, station-1, measure+step))
        if args.material_step == .01:
            (case/'ASDStrainAutomatic.flag').touch()
        if args.series:
            (case/'ASDStrainSeries.flag').touch()
        expected = dict(fixed_prefix_count=len(fields), lambda_value=None,
                        initial_field='own accepted field followed by own secants' if args.series else 'own '+args.seed+' from actual cold VBA states')
        (case/'Expected.json').write_text(json.dumps(expected, indent=2)+'\n', encoding='utf-8')
        api_run = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
        if args.drive_difference_factor != 1 or args.newton_solver is not None:
            patches = folder/'Patches'
            patches.mkdir()
            newton = args.newton_solver or ROOT/'src/Solver/CCoupledNewtonSolver.cls'
            text = newton.read_text('utf-8')
            start = text.index('Friend Function TryASDCompressionDriveStep(')
            finish = text.index('\nEnd Function', start)
            part = text[start:finish]
            token = 'relativeDifferenceStep:=HYBRID_DIFFERENCE_STEP'
            if args.newton_solver is not None:
                proof['explicit_newton_source'] = str(args.newton_solver.resolve(strict=True))
            elif part.count(token) == 1:
                part = part.replace(token, f'relativeDifferenceStep:={args.drive_difference_factor}# * HYBRID_DIFFERENCE_STEP')
            else:
                initial = 'phaseSteps = remainingSteps: differenceStep = HYBRID_DIFFERENCE_STEP'
                fallback = 'If phase = 2 Then differenceStep = HYBRID_DIFFERENCE_STEP * (0.001 / HYBRID_STRAIN_SCALE)'
                assert part.count(initial) == 1 and part.count(fallback) == 1
                part = part.replace(initial, f'phaseSteps = remainingSteps: differenceStep = {args.drive_difference_factor}# * HYBRID_DIFFERENCE_STEP')
                part = part.replace(fallback, f'If phase = 2 Then differenceStep = {args.drive_difference_factor}# * HYBRID_DIFFERENCE_STEP')
            newton = patches/'CCoupledNewtonSolver.cls'
            newton.write_text(text[:start]+part+text[finish:], encoding='utf-8')
            book = api_run['prepare'](folder, args.run/'docs/regression/Test.xlsm', newton_solver=newton)
            proof['drive_difference_factor'] = args.drive_difference_factor
            proof['newton_sha256'] = hashlib.sha256(newton.read_bytes()).hexdigest()
        else:
            shutil.copytree(ROOT/'tools/build_workbook', folder/'tools/build_workbook', ignore=shutil.ignore_patterns('__pycache__', '*.xlsm'))
            (folder/'Temp').mkdir()
            (folder/'docs/regression').mkdir(parents=True)
            book = folder/'docs/regression/Test.xlsm'
            shutil.copyfile(args.run/'docs/regression/Test.xlsm', book)
        api_run['run_ps'](folder/'tools/build_workbook/Run-Audit03Watchdog.ps1', ['-SourceWorkbook', book,
            '-ReportPath', f'{case.name}/Probe.txt', '-Macro', 'modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
            '-MacroArgument1', case, '-TimeoutSeconds', '290' if args.series else '170'], folder, case/'Runner.log')
        assert json.loads((case/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
        values = np.fromfile(case/('ASDStrainSeries.bin' if args.series else 'ASDStrainResult.bin'), '<f8')
        row = dict(solved=bool(values[0]), lambda_value=float(values[1]), seconds=float(values[7] if args.series else values[2]))
        if not args.series:
            row['iterations'] = int(values[7])
        row['mode'] = 'own accepted field followed by own secants' if args.series else 'own '+args.seed+' from actual cold VBA states'
        if row['solved'] or args.series:
            reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledVBARawCompression.py'))
            row['independent'] = reader['TestVerifySeries' if args.series else 'TestVerifyWarm'](folder)
            if row['solved']:
                assert row['independent']['passed']
        proof['vba'] = row
        (folder/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        print('VBA:', {key: value for key, value in row.items() if key != 'independent'}, flush=True)


if __name__ == '__main__':
    TestMain()
