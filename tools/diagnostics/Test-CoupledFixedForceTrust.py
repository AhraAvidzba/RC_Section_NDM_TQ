"""ДЛЯ ТЕСТОВ: подключает существующую доверительную минимизацию к фиксированной силовой пробе в частной книге."""
from datetime import datetime
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
import subprocess
from uuid import uuid4

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ')


def TestNewtonCode():
    """Создаёт исследовательский адаптер 60 силовых уравнений; рабочие исходники не меняет."""
    code = subprocess.check_output(['git', 'show', '5d8e73e:src/Solver/CCoupledNewtonSolver.cls'],
                                   cwd=ROOT).decode('utf-8-sig').replace('\r\n', '\n')
    code = code.replace('Option Explicit', 'Option Explicit\nPrivate mTestForceTrust As Boolean', 1)
    start = code.index('Private Function ReadEquationSystem(')
    end = code.index('\nEnd Function', start)
    body = code[start:end]
    body = body.replace('size = mDegreeCount + 1', 'size = mDegreeCount + 1\n    If mTestForceTrust Then size = mDegreeCount', 1)
    body = body.replace('    Lambda = mHybridSeed(size) + mHybridScales(size) * coordinates(size)\n    SetControlledLoad Lambda, load',
        '    If Not mTestForceTrust Then\n        Lambda = mHybridSeed(size) + mHybridScales(size) * coordinates(size)\n        SetControlledLoad Lambda, load\n    End If', 1)
    body = body.replace('    residual(size) = ControlResidual(field)', '    If Not mTestForceTrust Then residual(size) = ControlResidual(field)', 1)
    body = body.replace('        BuildControlledMatrix jacobian, size, field',
        '        If mTestForceTrust Then\n            jacobian = mMatrix\n        Else\n            BuildControlledMatrix jacobian, size, field\n        End If', 1)
    code = code[:start]+body+code[end:]
    start = code.index('Friend Sub ReadEquationField(')
    end = code.index('\nEnd Sub', start)
    body = code[start:end]
    body = body.replace('    If LBound(coordinates) <> 1 Or UBound(coordinates) <> mDegreeCount + 1 Then _',
        '    Dim size As Long: size = mDegreeCount + 1\n    If mTestForceTrust Then size = mDegreeCount\n    If LBound(coordinates) <> 1 Or UBound(coordinates) <> size Then _', 1)
    body = body.replace('    factor = mHybridSeed(mDegreeCount + 1)', '    factor = 0#\n    If Not mTestForceTrust Then factor = mHybridSeed(mDegreeCount + 1)', 1)
    code = code[:start]+body+code[end:]
    code += '''

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет существующий доверительный алгоритм на фиксированных шести усилиях и неизменной истории.
' Прогноз задаёт только начало; приёмка использует штатный допуск, все усилия и связи.
Friend Function TestTryForceTrust(ByRef load() As Double, ByRef seed() As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maximum As Long) As Boolean
    On Error GoTo Failed
    ResetSolveState
    mControlActive = False: mConsistentControl = False
    mSection.LoadEquations load(1), load(2), load(3), load(4), load(5), load(6), mExternal
    If Not PrepareHybridScales() Then Exit Function
    ReDim mBaseLoad(1 To 6): ReDim mLoadDirection(1 To 6)
    Dim i As Long, pass As Long, used As Long, steps As Long
    For i = 1 To 6: mBaseLoad(i) = load(i): Next i
    mHybridSeed = seed: mHybridOriginRevision = mAcceptedRevision
    mHybridAbsoluteTolerance = absoluteTolerance: mHybridRelativeTolerance = relativeTolerance
    mTestForceTrust = True: ActivateHybridContext
    Dim coordinates() As Double, solution() As Double, field() As Double, factor As Double, difference As Double
    ReDim coordinates(1 To mDegreeCount)
    Dim equations As ICoupledEquationSystem, acceptance As ICoupledEquationAcceptance
    Set equations = Me: Set acceptance = Me
    Dim hybrid As CCoupledHybridSolver, solved As Boolean, remaining As Long, tolerance As Double, details As String
    tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    For pass = 1 To 2
        remaining = maximum - used
        If remaining < 1 Then Exit For
        steps = remaining
        If pass = 1 Then steps = GeomMax(1, remaining \\ 2)
        difference = 0#: If pass = 2 Then difference = 0.000001
        Set hybrid = New CCoupledHybridSolver
        solved = hybrid.TrySolveLeastSquaresTrust(equations, coordinates, (2 * mDegreeCount + 2) * (steps + 1), _
            steps, tolerance, solution, relativeDifferenceStep:=difference, acceptance:=acceptance)
        used = used + hybrid.steps
        mIterations = used: mHybridSteps = used
        mHybridMatrices = mHybridMatrices + hybrid.JacobianCalls
        mHybridEvaluations = mHybridEvaluations + hybrid.FunctionCalls
        details = details & "; силовой trust, проход " & CStr(pass) & "; код " & CStr(hybrid.StopCode) & "; невязка " & CStr(hybrid.BestResidual)
        If hybrid.HasBestPoint Then
            coordinates = solution
            ReadEquationField solution, field, factor
            If Evaluate(field, False) Then
                If EquilibriumNorm(load, field) <= tolerance And GaugesVerified(tolerance) Then
                    mCandidate = field: PublishCandidate 0#
                    TestTryForceTrust = True
                    Exit For
                End If
            End If
        End If
    Next pass
    If Not TestTryForceTrust Then RecordFailure sfcNumericalFailure, "Тестовая силовая доверительная проба не сошлась."
    mMeta.diagnosticDetails = DiagnosticSummary() & details
Finished:
    mTestForceTrust = False: mHybridActive = False
    Exit Function
Failed:
    Dim number As Long, origin As String, reason As String
    number = Err.number: origin = Err.source: reason = Err.description
    mTestForceTrust = False: mHybridActive = False
    Err.Raise number, origin, reason
End Function
'''
    return code


def TestMain():
    """Собирает частную книгу и сравнивает собственную секущую с прогнозом IMPL-EX, не объявляя предел."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--series', action='store_true')
    args = parser.parse_args()
    work = BASE/'NativeSpatialArc'/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'FixedForceTrust-'+uuid4().hex[:8])
    work.mkdir()
    print(work, flush=True)
    patches = work/'Patches'
    patches.mkdir()
    newton = patches/'CCoupledNewtonSolver.cls'
    newton.write_text(TestNewtonCode(), encoding='utf-8')
    test = (ROOT/'tests/modTestConcreteCapacityPaths.bas').read_text('utf-8-sig')
    anchor = '    solved = solver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), _\n        absoluteTolerance, relativeTolerance, 80, initialField:=seed, fallbackField:=fallback)'
    assert test.count(anchor) == 1
    test = test.replace(anchor, '    solved = solver.TestTryForceTrust(load, prediction, absoluteTolerance, relativeTolerance, 80)', 1)
    (patches/'modTestConcreteCapacityPaths.bas').write_text(test, encoding='utf-8')
    modules = ('CConcreteCapacityHistoryTest.cls', 'CCoupledASDFlow.cls', 'CCoupledConcreteBackbone.cls')
    for name in modules:
        source = ROOT/('tests' if name.startswith('CConcreteCapacity') else 'src/Materials')/name
        (patches/name).write_bytes(source.read_bytes())
    api = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    api['prepare'].__globals__['MODULES'] += modules[1:]
    book = api['prepare'](work, BASE/'CriteriaWorkbook_20261201/RC_Section_NDM_Criteria.xlsm',
        deformation_controller=ROOT/'src/Solver/CCoupledDeformationContinuation.cls', newton_solver=newton, test_modules_dir=patches)
    origin = BASE/'NativeSpatialArc/20261202-012722-ImplexSeedVBA-ddc13e2a'
    proof = {}
    cases = (('OwnSeries', False),) if args.series else (('OwnSecant', False), ('ImplexSeed', True))
    for label, external in cases:
        folder = work/label
        folder.mkdir()
        for name in ('Input.bin', 'Limits.bin', 'SpatialArc.bin', 'FrozenLoad.bin', 'FrozenTolerance.bin', 'SourceHistory.npy'):
            (folder/name).write_bytes((origin/'Cold46_Implex0.0'/name).read_bytes())
        if external:
            (folder/'FrozenSeed.bin').write_bytes((origin/'Cold46_Implex0.0/FrozenSeed.bin').read_bytes())
        if args.series:
            (folder/'FrozenSeries.flag').touch()
        api['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1', ['-SourceWorkbook', book,
            '-ReportPath', label+'/Probe.txt', '-Macro', 'modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
            '-MacroArgument1', folder, '-TimeoutSeconds', '230' if args.series else '180'], work, folder/'Runner.log')
        assert json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
        if args.series:
            rows, accepted = [], []
            for child in sorted(folder.glob('Step??-*')):
                if not (child/'FrozenLoadResult.bin').exists():
                    continue
                values = np.fromfile(child/'FrozenLoadResult.bin', dtype='<f8')
                row = dict(step=child.name, solved=bool(values[0]), lambda_value=values[1], seconds=values[2],
                           material=values[3], iterations=values[7], accepted=(child/'Accepted.flag').exists())
                rows.append(row)
                if row['accepted']:
                    accepted.append(np.r_[values[14:], values[1]])
            np.save(folder/'OwnAccepted.npy', np.array(accepted))
            proof[label] = dict(records=rows, status=(folder/'SeriesStatus.txt').read_text('utf-16').splitlines(),
                                external_predictor=False, physical_limit_certified=False)
            (work/'Proof.json').write_text(json.dumps(proof, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
            print(proof[label], flush=True)
            continue
        values = np.fromfile(folder/'FrozenLoadResult.bin', dtype='<f8')
        row = dict(solved=bool(values[0]), lambda_value=values[1], seconds=values[2], material=values[3],
                   steel=values[4], iterations=values[7], external_predictor=external,
                   details=(folder/'FrozenLoadStatus.txt').read_text('utf-16').splitlines())
        proof[label] = row
        (work/'Proof.json').write_text(json.dumps(proof, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
        print(label, {k: v for k, v in row.items() if k != 'details'}, flush=True)


if __name__ == '__main__':
    TestMain()
