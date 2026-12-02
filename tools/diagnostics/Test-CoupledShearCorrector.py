"""ДЛЯ ТЕСТОВ. Сверяет касательную и шаг решателя при одной истории, нагрузке и заданном среднем сдвиге."""
import argparse
from datetime import datetime
import json
from pathlib import Path
from runpy import run_path
import struct
from uuid import uuid4
from zipfile import ZipFile

import numpy as np
from scipy.optimize import root


ROOT = Path(__file__).resolve().parents[2]
TOOLS = ROOT/'tools/diagnostics'
SHEAR = run_path(str(TOOLS/'Test-CoupledShearReturn.py'))
REGRESSION = run_path(str(TOOLS/'Run-CoupledCapacityRegression.py'))
MEMORY = run_path(str(TOOLS/'Test-CoupledMaterialPartition.py'))['TestFreeMemory']
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc')
TURN = ROOT/'docs/reports/Coupled6DVBAShearTurn_2026-12-02.zip'
RETURN = ROOT/'docs/reports/Coupled6DShearReturn_2026-12-02.zip'


def TestInput(work, case, reference, replay=False):
    """Замораживает все собственные поля Excel вплоть до отказа. Независимый корень используется только для сверки."""
    data = work/'Previous/Standard'/case
    status = (data/'MeanShearStatus.txt').read_text('utf-16').splitlines()
    assert status[0] == 'NumFail'
    accepted = int(status[1])
    packet = (data/'SpatialArc.bin').read_bytes()
    width, length, seeded, _, old, last, _ = struct.unpack_from('<iii4d', packet)
    assert width == 60 and seeded == 0
    history = list(np.frombuffer(packet, '<f8', offset=44).reshape(length, width))
    for i in range(1, accepted+1):
        state = np.frombuffer((data/f'MeanShearStep_{i:04d}.bin').read_bytes(), '<f8')
        assert state.shape == (74,) and state[0] == 1.
        history.append(state[14:])
        old, last = last, state[1]
    target = np.frombuffer((data/'MeanShearTargets.bin').read_bytes(), '<f8', offset=4)[accepted]
    field = np.frombuffer((data/'IndependentTrial.bin').read_bytes(), '<f8')
    assert len(field) == width and reference['target'] == target
    prefix = np.asarray(history, dtype='<f8')
    folder = work/case
    folder.mkdir(exist_ok=replay)
    inputs = {name:(data/name).read_bytes() for name in ('Input.bin','Limits.bin')}
    inputs['SpatialArc.bin'] = struct.pack('<iii4d', width, len(history), 1, 0., old, last, reference['factor'])+prefix.tobytes()+field.tobytes()
    inputs['ShearLinearization.bin'] = struct.pack('<d', target)
    for name, raw in inputs.items():
        if replay:
            assert (folder/name).read_bytes() == raw, name
        else:
            (folder/name).write_bytes(raw)
    return prefix, old, last, target, field


def TestIndependentDogleg(model, seed, factor, shear, target):
    """Измеряет первую фактически допустимую пробу HYBRJ из исходного прогноза при двух начальных радиусах."""
    results = {}
    scale = model.scale[:60]
    weights = np.r_[np.ones(56), np.full(4, 30000.)]
    external = -(model.L@model.direction)*weights
    for radius in (.2, 100.):
        calls = 0
        jacobians = 0
        first = None

        def residual(q):
            nonlocal calls, first
            calls += 1
            field, value = seed+q[:60]*scale, factor+q[-1]
            equations, errors, tolerance, concrete, steel, _ = model.TestEvaluate(field, value)
            control = 30000.*(shear@field-target)
            if first is None and value > 0. and max(errors) <= tolerance and abs(control) <= .0001 and max(concrete, steel) <= 1.:
                first = dict(function_call=calls, jacobians=jacobians, factor=float(value), residual_MPa=float(max(errors)))
            return np.r_[equations, control]

        def derivative(q):
            nonlocal jacobians
            jacobians += 1
            matrix = SHEAR['TestTangent'](model, seed+q[:60]*scale)*scale
            return np.vstack((np.column_stack((matrix, external)), np.r_[30000.*shear*scale, 0.]))

        solved = root(residual, np.zeros(61), jac=derivative, method='hybr',
                      options=dict(factor=radius, xtol=1.e-10, maxfev=100))
        results[str(radius)] = dict(first_acceptable=first, function_calls=calls, jacobians=jacobians,
                                    stop=int(solved.status), final_weak_and_control_MPa=float(max(abs(solved.fun))))
    return results


def TestAudit(work, case, prefix, old, last, target, known, reference):
    """Проверяет полные уравнения двух реализаций, включая заданный сдвиг и касательную на предикторе и контрольном поле."""
    folder = work/case
    source = work/'Cold'/case.split('-')[0]
    (folder/'Input').mkdir(exist_ok=True)
    model = SHEAR['TestModel'](folder, source)
    limits = struct.unpack('<7d', (source/'ReadBack.bin').read_bytes())
    ctx = SHEAR['TestContext'](folder, limits)
    force_scale = np.r_[np.ones(56), np.full(4, 30000.)]
    result = dict(prefix=len(prefix), target=float(target), capacity_confirmed=False, matrices=[])
    try:
        for field in prefix:
            model.TestResponse(field, True)
            ctx.ResponseTest(field, True)
        axis = 4 if case.startswith('PathQx') else 5
        shear = np.sign(model.direction[axis])*np.average(ctx.op[1, :89, axis], weights=ctx.weights[:89], axis=0)
        ratio = (target-shear@prefix[-1])/(shear@(prefix[-1]-prefix[-2]))
        seed, factor = prefix[-1]+ratio*(prefix[-1]-prefix[-2]), last+ratio*(last-old)
        for i, (field, value) in enumerate(((seed, factor), (known, reference['factor'])), 1):
            packet = np.frombuffer((folder/f'ShearMatrix_{i}.bin').read_bytes(), '<f8')
            assert packet.size == 121+60*61 and np.isfinite(packet).all()
            assert abs(packet[0]-value) < 1.e-9 and np.allclose(packet[1:61], field, atol=1.e-11, rtol=1.e-11)
            assert np.allclose(packet[61:121], shear, rtol=1.e-12, atol=1.e-14)
            # Сверка матриц использует точные координаты VBA, чтобы округление прогноза не выбирало сторону излома.
            actual_field, value = packet[1:61], packet[0]
            saved = packet[121:].reshape(60,61)*force_scale[:,None]
            r, errors, tolerance, _, _, _ = model.TestEvaluate(actual_field, value)
            _, native_errors, _, native_stress = ctx.EvaluateTest(actual_field, value, model.offset, model.direction, np.zeros(60), 0., 0.)
            assert np.max(abs(native_stress-model.TestResponse(actual_field)[0])) < 1.e-6
            residual_error = float(np.max(abs(saved[:,0]-r)))
            assert residual_error < 1.e-7 and np.allclose(errors, native_errors[:3], atol=1.e-7, rtol=1.e-7)
            vba = saved[:,1:]*model.scale[:60]
            numerical = SHEAR['TestTangent'](model, actual_field)*model.scale[:60]
            difference = vba-numerical
            scales = np.maximum(np.linalg.norm(numerical, axis=0), np.finfo(float).eps)
            direction = (known-seed)/model.scale[:60]
            result['matrices'].append(dict(factor=float(value), max_error_MPa=float(max(errors)), tolerance_MPa=float(tolerance),
                residual_difference_MPa=residual_error, relative_matrix_difference=float(np.linalg.norm(difference)/np.linalg.norm(numerical)),
                maximum_relative_column=float(max(np.linalg.norm(difference,axis=0)/scales)),
                relative_difference_along_correction=float(np.linalg.norm(difference@direction)/np.linalg.norm(numerical@direction))))
            finer = []
            for h in (2.5e-11, 3.125e-12):
                local = SHEAR['TestTangent'](model, actual_field, h)*model.scale[:60]
                finer.append(dict(strain_step=h, difference=float(np.linalg.norm(vba-local)/np.linalg.norm(local))))
            result['matrices'][-1]['refined_differences'] = finer
        trial = np.frombuffer((folder/'ReferenceTrial.bin').read_bytes(), '<f8')
        result['from_independent_field'] = dict(solved=bool(trial[0]), iterations=int(trial[7]), same_field=False)
        if trial[0]:
            assert len(trial) == 74
            result['from_independent_field']['same_field'] = bool(np.array_equal(known,trial[14:]) and reference['factor'] == trial[1])
        if reference['accepted']:
            assert result['from_independent_field']['same_field']
        result['from_own_prediction'] = {}
        for limit in (30, 80):
            packet = np.frombuffer((folder/f'OwnTrial{limit}.bin').read_bytes(), '<f8')
            entry = dict(solved=bool(packet[0]), accepted=False, iterations=int(packet[7]), seconds=float(packet[2]))
            if entry['solved']:
                assert packet.shape == (74,)
                field, value = packet[14:], packet[1]
                _, errors, actual, stress = ctx.EvaluateTest(field,value,model.offset,model.direction,shear,target,0.)
                _, vector_errors, bound, concrete, steel, _ = model.TestEvaluate(field, value)
                assert np.max(abs(stress-model.TestResponse(field)[0])) < 1.e-6
                assert np.allclose(vector_errors,errors[:3],rtol=1.e-7,atol=1.e-7)
                assert np.allclose(packet[8:14],actual,rtol=2.e-8,atol=.001) and abs(packet[3]-max(concrete,steel)) < 1.e-8
                entry.update(factor=float(value), max_error_MPa=float(max(errors[:3])), tolerance_MPa=float(bound),
                             control_error_MPa=float(errors[3]), compression=float(concrete), steel=float(steel),
                             accepted=bool(value > 0. and max(concrete, steel) <= 1. and max(errors[:3]) <= bound and errors[3] <= .0001))
            result['from_own_prediction'][str(limit)] = entry
        result['independent_dogleg'] = TestIndependentDogleg(model, seed, factor, shear, target)
    finally:
        ctx.CloseTest()
    return result


def TestSolverVariant(work, variant):
    """Готовит частную копию рабочего класса, изменяя только способ поиска поправки линейного контроля ASD."""
    source = ROOT/'src/Solver/CCoupledNewtonSolver.cls'
    if variant == 'Trust':
        return source
    code = source.read_text(encoding='utf-8')
    begin = code.index('        Converged = hybrid.TrySolveLeastSquaresTrust(equations, coordinates, ordinaryCalls, ordinarySteps,')
    end = code.index('    Else\n    Converged = hybrid.TrySolve(equations, coordinates, ordinaryCalls', begin)
    if variant == 'ProjectedTrust':
        change = """        Dim linear As New CCoupledLinearConstraint, projected As New CCoupledConstraintEquations
        Dim gradient() As Double, mapped() As Double
        ReDim gradient(1 To size)
        For i = 1 To mGaugeStart - 1
            gradient(i) = mControlProjection(i) * mHybridScales(i) * mReferenceModulus
        Next i
        linear.Initialize gradient, ControlResidual(startField)
        projected.Initialize Me, linear, coordinates, 0.0000000001, 3, acceptance
        Set equations = projected: Set acceptance = projected
        Converged = hybrid.TrySolveLeastSquaresTrust(equations, coordinates, ordinaryCalls, ordinarySteps, _
            hybridTolerance, solution, relativeDifferenceStep:=0#, initialRadius:=0.2, acceptance:=acceptance)
        If hybrid.HasBestPoint Then
            If Not projected.TryMap(solution, mapped) Then GoTo RestoreFailure
            solution = mapped
        End If
"""
    elif variant == 'ReducedDogleg':
        change = """        Dim reduced As New CCoupledGaugeEquations, freeCoordinates() As Double, mapped() As Double
        If Not reduced.Prepare(equations, coordinates, 1, retainLoadCoordinate:=False) Then GoTo RestoreFailure
        ReDim freeCoordinates(1 To reduced.Count)
        Set equations = reduced
        Converged = hybrid.TrySolve(equations, freeCoordinates, ordinaryCalls, ordinarySteps, _
            GeomMin(hybridTolerance, absoluteTolerance), 0.0000000001, 100#, solution, automaticScaling:=True)
        If hybrid.HasBestPoint Then
            If Not reduced.TryMap(solution, mapped) Then GoTo RestoreFailure
            solution = mapped
        End If
"""
    else:
        radius = '0.2' if variant == 'DoglegSmall' else '100#'
        change = f"""        Converged = hybrid.TrySolve(equations, coordinates, ordinaryCalls, ordinarySteps, _
            GeomMin(hybridTolerance, absoluteTolerance), 0.0000000001, {radius}, solution, automaticScaling:=True)
"""
    path = work/'CCoupledNewtonSolver.cls'
    path.write_text(code[:begin]+change+code[end:], encoding='utf-8')
    return path


def TestMain():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--cases', nargs='+', choices=('PathQx-4','PathQx-8','PathQy-4','PathQy-8'),
                        default=['PathQx-4','PathQx-8','PathQy-4','PathQy-8'])
    parser.add_argument('--variant', choices=('Trust','DoglegSmall','DoglegLarge','ProjectedTrust','ReducedDogleg'), default='Trust')
    parser.add_argument('--replay', type=Path, help='Повтор независимой сверки сохранённых протоколов Excel.')
    args = parser.parse_args()
    work = args.replay or BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'ShearCorrector-'+uuid4().hex[:8])
    if not args.replay:
        work.mkdir()
    print(work, flush=True)
    for archive, expected, name in ((TURN,'cedb3f861c19ebad7ea181986e8e570757d3257791aa12a53656e56acae8c87d','Previous'),
                                    (RETURN,json.loads(RETURN.with_suffix('.json').read_bytes())['archive_sha256'],'Cold')):
        assert REGRESSION['digest'](archive) == expected
        with ZipFile(archive) as source:
            source.extractall(work/name)
    previous = json.loads((work/'Previous/Standard/Proof.json').read_bytes())
    book_proof = json.loads((work/'Cold/PathQx/CodeUpdate.json').read_bytes())
    source = Path(book_proof['Workbook'])
    MEMORY()
    if not args.replay:
        assert REGRESSION['digest'](source) == book_proof['WorkbookSHA256'].lower()
        solver = TestSolverVariant(work, args.variant)
        extra = (ROOT/'src/Solver/CCoupledGaugeEquations.cls',) if args.variant == 'ReducedDogleg' else ()
        book = REGRESSION['prepare'](work, source, newton_solver=solver, extra_components=extra)
        proof = dict(variant=args.variant, solver_sha256=REGRESSION['digest'](solver),
                     source_sha256=REGRESSION['digest'](source), compiled_sha256=REGRESSION['digest'](book), cases={})
    else:
        proof = json.loads((work/'Proof.json').read_bytes())
        assert proof['source_sha256'] == book_proof['WorkbookSHA256'].lower()
    cert = json.loads((work/'docs/regression/CodeUpdate.json').read_bytes())
    assert cert['Compiled'] and proof['compiled_sha256'] == cert['WorkbookSHA256'].lower()
    for case in args.cases:
        entry = previous['cases'][case]['independent_retry_same_history']
        inputs = TestInput(work, case, entry, bool(args.replay))
        MEMORY()
        if not args.replay:
            REGRESSION['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1', [
                '-SourceWorkbook',book,'-ReportPath',f'{case}/Probe.txt','-Macro','modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
                '-MacroArgument1',work/case,'-TimeoutSeconds','130'],work,work/case/'Runner.log')
        assert json.loads((work/case/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
        assert f"SOURCE_SHA256: {cert['WorkbookSHA256']}" in (work/case/'Probe.txt').read_text('utf-8-sig').splitlines()
        result = TestAudit(work, case, *inputs, entry)
        if args.replay:
            assert proof['cases'][case] == result, case
        else:
            proof['cases'][case] = result
            (work/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        print(case, result['from_own_prediction'], flush=True)
    if not args.replay:
        assert REGRESSION['digest'](book) == proof['compiled_sha256']


if __name__ == '__main__':
    TestMain()
