"""ДЛЯ ТЕСТОВ. Полный холодный поиск с проверкой сдвиговой меры после первого пика в частной книге."""
import argparse
from datetime import datetime
import json
from pathlib import Path
from runpy import run_path
import struct
from uuid import uuid4
from zipfile import ZipFile

import numpy as np


LOCAL = run_path(str(Path(__file__).with_name('Test-CoupledShearCorrector.py')))
ROOT, BASE, API = LOCAL['ROOT'], LOCAL['BASE'], LOCAL['REGRESSION']


def TestReplace(code, old, new):
    if code.count(old) != 1:
        raise ValueError(f'Частная сборка не распознала участок исходника: {old[:80]}')
    return code.replace(old, new)


def TestBuild(work, recover, reduced=False, continue_shear=False):
    """Сохраняет штатную политику до подтверждения пика; отдельный ограниченный резерв запускается после численного отказа."""
    controller = ROOT/'src/Solver/CCoupledDeformationContinuation.cls'
    source = ROOT/'src/Solver/CCoupledNewtonSolver.cls'
    code = source.read_text(encoding='utf-8')
    continuation = controller.read_text(encoding='utf-8')
    check = '                If Not mSearchAccuracy.StopAfterFirstPeak Then\n                    Dim triedArcBeforePeak'
    continuation = TestReplace(continuation, check, check.replace('StopAfterFirstPeak Then',
                               'StopAfterFirstPeak And Not mUsesTransverseControl Then'))
    if continue_shear:
        if not reduced:
            raise ValueError('Удержание сдвига проверяется с точным исключением двух координат.')
        # На гладком участке разрешаем тот же относительный рост, что для других геометрических мер.
        # После отказа проверяем разрешимые деления шага; штатный резерв включается до исчерпания разрешения.
        switch = 'If lastProbeFailed And Not unresolvedMaterial And Not mUsesPostPeakSpatialArc And Not mSolver.WallTimeExpired Then'
        continuation = TestReplace(continuation, switch, switch.replace(' Then',
            ' And _\n                    (Not mUsesTransverseControl Or increment <= 2# * minimum) Then'))
        ceiling = 'If mUsesTransverseControl Then stepCeiling = TRANSVERSE_STEP_RATIO * nominal'
        continuation = TestReplace(continuation, ceiling, ceiling + """
            If mUsesTransverseControl And mFollowingLocalPeak And smoothSteps >= 2 Then _
                stepCeiling = GeomMax(stepCeiling, 0.25 * Abs(current.coordinate))""")
    if recover or reduced:
        # Выбор действует только внутри новой пробы. Материальная координата, псевдодуга и быстрый режим сохраняют свои уравнения.
        variant = 'ReducedDogleg' if reduced else 'DoglegLarge'
        dogleg = LOCAL['TestSolverVariant'](work, variant).read_text(encoding='utf-8')
        begin = code.index('        Converged = hybrid.TrySolveLeastSquaresTrust(equations, coordinates, ordinaryCalls, ordinarySteps,')
        end = code.index('    Else\n    Converged = hybrid.TrySolve(equations, coordinates, ordinaryCalls', begin)
        change = dogleg[begin:dogleg.index('    Else\n    Converged = hybrid.TrySolve(equations, coordinates, ordinaryCalls', begin)]
        code = code[:begin]+'        If mTestLinearDogleg Then\n'+change+'        Else\n'+code[begin:end]+'        End If\n'+code[end:]
        code = TestReplace(code, 'Private mHybridActive As Boolean,', 'Private mTestLinearDogleg As Boolean\nPrivate mHybridActive As Boolean,')
        code += """
' -------------------- ДЛЯ ТЕСТОВ --------------------
' Конечный повтор с собственным прогнозом и независимым контролем заданного линейного сдвига.
Friend Function TestTryPostPeakDogleg(ByRef offset() As Double, ByRef direction() As Double, ByRef projection() As Double, _
        ByVal target As Double, ByVal initialLambda As Double, ByRef factor As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal iterations As Long, ByRef prediction As Variant) As Boolean
    On Error GoTo Failed
    mTestLinearDogleg = True
    If TryDeformationStep(offset, direction, projection, target, initialLambda, factor, absoluteTolerance, relativeTolerance, iterations, _
            initialField:=prediction, allowHybridRecovery:=True) Then
        TestTryPostPeakDogleg = Abs(ControlResidual(mCandidate)) <= absoluteTolerance
        If Not TestTryPostPeakDogleg Then DiscardStep
    End If
    mTestLinearDogleg = False: Exit Function
Failed:
    mTestLinearDogleg = False
    Err.Raise Err.number, Err.source, Err.description
End Function
"""
        marker = '    If solved And mSolver.NearArcRecoveryUsed Then'
        if reduced:
            first = '    solved = mSolver.TryDeformationStep(mOffset, mDirection, mProjection, point.coordinate, initialLambda, _'
            continuation = TestReplace(continuation, first, """    If mUsesTransverseControl And mFollowingLocalPeak And Not mUsesPostPeakSpatialArc And _
            Not robustDeparture And IsArray(initialField) And Not mSearchAccuracy.StopAfterFirstPeak Then
        mTestDoglegCalls = mTestDoglegCalls + 1
        solved = mSolver.TestTryPostPeakDogleg(mOffset, mDirection, mProjection, point.coordinate, initialLambda, point.Lambda, _
            probeAbs, probeRel, mMaxIterations, initialField)
        If solved Then mTestDoglegSolved = mTestDoglegSolved + 1
    Else
""" + first)
            continuation = TestReplace(continuation, marker, '    End If\n' + marker)
        else:
            continuation = TestReplace(continuation, marker, """    If Not solved And mUsesTransverseControl And mFollowingLocalPeak And Not mSearchAccuracy.StopAfterFirstPeak Then
        If mSolver.ResultMeta.InternalStatus = rsNumericalFailure And IsArray(initialField) And Not mSolver.WallTimeExpired Then
            If mProbeCount + guideProbes + 3 <= mProbeBudget Then
                mProbeCount = mProbeCount + 3: mTestDoglegCalls = mTestDoglegCalls + 1
                solved = mSolver.TestTryPostPeakDogleg(mOffset, mDirection, mProjection, point.coordinate, initialLambda, point.Lambda, _
                    probeAbs, probeRel, 3 * mMaxIterations, initialField)
                If solved Then mTestDoglegSolved = mTestDoglegSolved + 1
            End If
        End If
    End If
"""+marker)
        continuation = TestReplace(continuation, 'Private mProbeCount As Long\n',
                                  'Private mProbeCount As Long\nPrivate mTestDoglegCalls As Long, mTestDoglegSolved As Long\n')
        marker = '    If mUnverifiedDips > 0 Then details ='
        continuation = TestReplace(continuation, marker, '    details = details & "; TestDogleg=" & CStr(mTestDoglegSolved) & "/" & CStr(mTestDoglegCalls)\n'+marker)
    test_controller, test_solver = work/controller.name, work/source.name
    test_controller.write_text(continuation, encoding='utf-8')
    test_solver.write_text(code, encoding='utf-8')
    return test_controller, test_solver


def TestAudit(work, case, record):
    """С нуля перепроверяет равновесие, историю материала и положение пика на новой вынужденной траектории."""
    read = run_path(str(LOCAL['TOOLS']/'Test-CoupledArchivedDirections.py'))['TestReadMatrix']
    folder = work/case
    fields = read(folder/'History.bin', 60)
    trace = read(folder/'LoadTrace.bin', 2)
    limits = struct.unpack('<7d', (folder/'ReadBack.bin').read_bytes())
    (folder/'Input').mkdir(exist_ok=True)
    assert json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    raw = struct.unpack('<33d',(folder/'Result.bin').read_bytes())
    assert [record[k] for k in ('has_ultimate','lambda','peak','limit_kind','material_flag','seconds')] == list(raw[:6])
    assert [record['status'],record['comment']] == (folder/'Status.txt').read_text('utf-16').splitlines()[:2]
    model = LOCAL['SHEAR']['TestModel'](folder, folder)
    ctx = LOCAL['SHEAR']['TestContext'](folder, limits)
    states = []
    try:
        axis = 4 if case == 'PathQx' else 5
        shear = np.sign(model.direction[axis])*np.average(ctx.op[1, :89, axis], weights=ctx.weights[:89], axis=0)
        coords = np.zeros((3,89,2))
        for field, (fraction, factor) in zip(fields, trace, strict=True):
            row, coords = LOCAL['SHEAR']['TestRecord'](ctx,model,field,factor,fraction*model.offset,model.direction,limits[:3],shear,coords)
            states.append(row)
        assert np.allclose(LOCAL['SHEAR']['TestReadCoordinates'](ctx), coords, atol=1.e-11, rtol=0.)
    finally:
        ctx.CloseTest()
    old = work/'Reference'/case
    before = read(old/'History.bin',60)
    old_trace = read(old/'LoadTrace.bin',2)
    equal = 0
    for i in range(min(len(fields),len(before))):
        if not np.array_equal(fields[i], before[i]) or not np.array_equal(trace[i], old_trace[i]):
            break
        equal += 1
    return dict(common_prefix=equal, peak=float(max(trace[:,1])), last=states[-1], number=len(states), states=states,
                signed_mean_shear_max=max(row['signed_mean_shear'] for row in states), record=record)


def TestMain():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', choices=('PathQx','PathQy'))
    parser.add_argument('--recover', action='store_true')
    parser.add_argument('--reduced', action='store_true', help='Исключать средний сдвиг и множитель нагрузки в постпиковой пробе.')
    parser.add_argument('--continue-shear', action='store_true', help='Проверить деление шага сдвига до штатного разрешения перед сменой координаты.')
    parser.add_argument('--replay',type=Path,help='Повторить независимую проверку всех принятых полей из архива опыта.')
    args = parser.parse_args()
    if not args.replay and not args.case:
        parser.error('Для нового поиска требуется --case.')
    work = args.replay or BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'ColdShearCorrector-'+uuid4().hex[:8])
    if not args.replay:
        work.mkdir()
    print(work, flush=True)
    archive = LOCAL['RETURN']
    assert API['digest'](archive) == json.loads(archive.with_suffix('.json').read_bytes())['archive_sha256']
    with ZipFile(archive) as source:
        source.extractall(work/'Reference')
    cert = json.loads((work/'Reference/PathQx/CodeUpdate.json').read_bytes())
    source = Path(cert['Workbook'])
    if args.replay:
        proof = json.loads((work/'Proof.json').read_bytes())
        assert proof['source_hash'] == cert['WorkbookSHA256'].lower()
        compiled = json.loads((work/'docs/regression/CodeUpdate.json').read_bytes())
        assert compiled['Compiled'] and proof['workbook_hash'] == compiled['WorkbookSHA256'].lower()
        case = proof['case']
        assert f"SOURCE_SHA256: {compiled['WorkbookSHA256']}" in (work/case/'Probe.txt').read_text('utf-8-sig').splitlines()
        LOCAL['MEMORY']()
        audit = TestAudit(work,case,proof['record'])
        assert all(proof[k] == v for k,v in audit.items())
        print(case, 'replayed', audit['number'], 'states', flush=True)
        return
    assert API['digest'](source) == cert['WorkbookSHA256'].lower()
    controller, solver = TestBuild(work, args.recover, args.reduced, args.continue_shear)
    LOCAL['MEMORY']()
    components = [ROOT/'src/Common/modResultStatus.bas', ROOT/'src/Common/CResultStatusPolicy.cls',
                  ROOT/'src/Solver/CCapacityResult.cls', ROOT/'src/Solver/CCoupledQuadratureProgress.cls',
                  ROOT/'src/Solver/CCoupledSectionAnalysis.cls']
    if args.reduced:
        components.append(ROOT/'src/Solver/CCoupledGaugeEquations.cls')
    book = API['prepare'](work,source,deformation_controller=controller,newton_solver=solver,extra_components=components)
    catalog = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())
    LOCAL['MEMORY']()
    record = API['run_case'](work,book,args.case,catalog['cases'][args.case],catalog['relative_capacity_tolerance'])
    proof = dict(case=args.case, extra_recovery=args.recover, reduced=args.reduced, continue_shear=args.continue_shear, source_hash=API['digest'](source),
                 solver_hash=API['digest'](solver), controller_hash=API['digest'](controller), workbook_hash=API['digest'](book))
    proof.update(TestAudit(work,args.case,record))
    (work/'Proof.json').write_text(json.dumps(proof,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')
    print(proof['common_prefix'],proof['number'],proof['peak'],record['seconds'],record['status'],record['comment'],
          proof['last']['compression_use'],flush=True)


if __name__ == '__main__':
    TestMain()
