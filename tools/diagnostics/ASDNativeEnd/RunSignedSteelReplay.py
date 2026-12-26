"""Для тестов. Подключает знаковую проверку VBA к восстановленному стальному равновесию My+Qy."""

import argparse
from hashlib import sha256
import json
from pathlib import Path
import re
from shutil import copy2, copytree, disk_usage, which
from struct import pack, unpack_from
from subprocess import CREATE_NO_WINDOW, run
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]
SCRATCH = Path('D:/CodexScratch/RC_Section_NDM_TQ')
OPTIONS = ('-ConfigureWorksheetPath', '-UseCurrentSolverSources', '-UseCurrentColdPhaseCore',
           '-CoreWindowCorrection', '-CoreWindowContinuation', '-KeepStockPostTargetOrder', '-SkipSourceExport',
           '-Combine', '-ArcPlanes', '-ProjectedLoad', '-FollowPhase', '-AcceptedPhaseRadius', '-ArcMinimax',
           '-ArcCuts', '-DefectFraction', '.25', '-DefectStageShare', '.001', '-GrowthAfterCheapDefectStage',
           '-DefectGrowthAfterPeakOnly', '-PhaseSpan', '1.5', '-SlabProjectionReserve', '-RecomputeArcBasis',
           '-ReuseArcBasis', '-ArcSecantRepair', '-ArcDirectFirst', '-AdaptiveArcOrder', '-PhaseCalls', '180',
           '-PreferProjectedPhase', '-ColdWindowHandoff', '-ReturnToStockOnWindowFailure',
           '-WindowSlopeByFieldDistance', '-ProfileStockField', '-TraceTensilePhase', '-PostPeakArcGrowth',
           '-PhaseDirection', 'WindowThenLast', '-InitialPhasePermille', '.05', '-MaximumPhasePermille', '.25')


def patch_driver(path, continuation=False):
    """Переносит в зафиксированный план только подключение новой диагностической проверки."""
    text = path.read_text(encoding='utf-8-sig')
    current = (HERE/'Run-HollowExactGroupBranches.ps1').read_text(encoding='utf-8-sig')
    marker = "        $materialHelper = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestRecordedMaterialProof.txt')"
    end = '\n    }\n    if ($MeasureRecordedDropPhasesAt)'
    start = current.index(marker)
    addition = current[start:current.index(end, start)]
    old = ('        $helper = $helper.Replace($accept, $measure + "`n" + $accept) + "`n" +\n'
           "            (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestRecordedMaterialProof.txt') -Raw -Encoding UTF8)")
    guards = [line for line in current.splitlines() if "$passport['MeasureRecordedSignedSteelBound']" in line]
    passport_marker = "        $passport['MeasureRecordedMaterialProof'] = [bool]$MeasureRecordedMaterialProof"
    flag_marker = '    [switch]$MeasureRecordedMaterialProof,'
    for before, after in ((old, addition), (flag_marker, flag_marker+'\n    [switch]$MeasureRecordedSignedSteelBound,'),
                          (passport_marker, passport_marker+'\n'+guards[0])):
        assert text.count(before) == 1, before
        text = text.replace(before, after)
    if continuation:
        flag = '    [switch]$FollowRecordedWorksheet,'
        start = "    if ($FollowRecordedWorksheet) {\n        $site = '    branch.Initialize solver, firstPath, INITIAL_STEPS"
        end = '\n    if ($ExportWorksheetMaterialReplay) {'
        first = current.index(start)
        replacement = current[first:current.index(end, first)]
        old_first = text.index(start)
        text = text[:old_first] + replacement + text[text.index(end, old_first):]
        text = text.replace(flag, flag+'\n    [switch]$UseSignedSteelInRecordedContinuation,\n    [switch]$UseSteelResolutionFloor,')
        saved = "        $passport['FollowRecordedWorksheet'] = [bool]$FollowRecordedWorksheet"
        text = text.replace(saved, saved +
                            "\n        $passport['UseSignedSteelInRecordedContinuation'] = [bool]$UseSignedSteelInRecordedContinuation" +
                            "\n        $passport['UseSteelResolutionFloor'] = [bool]$UseSteelResolutionFloor")
    path.write_text(text, encoding='utf-8', newline='\n')


def replace_procedures(body, current, names):
    """Копирует ровно указанные процедуры без изменения соседних диагностических методов."""
    for name in names:
        expression = rf'(?ms)^(?:Friend|Private) Function {name}\(.*?^End Function(?=\n|\Z)'
        new, = re.findall(expression, current)
        previous = re.findall(expression, body)
        if previous:
            old, = previous
            body = body.replace(old, new)
        else:
            body += '\n\n'+new+'\n'
    return body


def build_plan(source, destination, continuation=False):
    """Воспроизводит прежнюю схему подготовки и добавляет только метод оценки и его вызов."""
    copytree(source, destination)
    native = destination/'tools/diagnostics/ASDNativeEnd'
    patch_driver(native/'Run-HollowExactGroupBranches.ps1', continuation)
    copy2(HERE/'TestRecordedSignedSteelProof.txt', native/'TestRecordedSignedSteelProof.txt')
    if continuation:
        copy2(HERE/'TestRecordedContinuationMaterialEnd.txt', native/'TestRecordedContinuationMaterialEnd.txt')
    proof_helper = native/'TestRecordedMaterialProof.txt'
    text = proof_helper.read_text(encoding='utf-8-sig')
    assert text.count('value <= oldValue') == 1 and text.count('/ (value - oldValue)') == 1
    proof_helper.write_text(text.replace('value <= oldValue', 'value = oldValue').replace('/ (value - oldValue)',
                            '/ Abs(value - oldValue)'), encoding='utf-8', newline='\n')
    solver = ROOT/'src/Solver'
    copy2(solver/'CCoupledSignedTerminalBound.cls', destination/'src/Solver/CCoupledSignedTerminalBound.cls')
    current = (solver/'CCoupledNewtonSolver.cls').read_text(encoding='utf-8-sig')
    # Штатный порядок позднее заменяет фазовый вариант исходным модулем решателя плана.
    for location in ('src/CCoupledNewtonSolver.cls', 'src/Solver/CCoupledNewtonSolver.cls'):
        diagnostic = destination/location
        body = diagnostic.read_text(encoding='utf-8-sig')
        body = replace_procedures(body, current, ('TrySignedSteelTerminalBound', 'TrySignedEstimate',
                                                   'TrialLambdaUncertaintyCore', 'TryEstimateFromTrialEquations'))
        diagnostic.write_text(body, encoding='utf-8', newline='\n')
    if continuation:
        current = (solver/'CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
        # CoreWindowContinuation берёт регулятор из src/Solver и добавляет запись ветви.
        diagnostic = destination/'src/Solver/CCoupledFieldContinuation.cls'
        body = diagnostic.read_text(encoding='utf-8-sig')
        member = 'Private mMaterialEnd As Boolean, mEndKind As ECoupledPhysicalLimitKind, mEndPoint As Long, mEndSide As Long'
        signature = 'Optional ByVal allowPhaseWindow As Boolean = False)'
        initialize = '    mUsePhaseWindow = allowPhaseWindow'
        uncertainty = 'mSolver.TrialLambdaUncertainty(mAbsolute, 0#, mUncertainty, componentwise:=True)'
        estimate = 'mSolver.TrialLambdaUncertainty(mAbsolute, 0#, estimate, componentwise:=True)'
        changes = ((member, member+'\nPrivate mUseSignedSteelTerminal As Boolean\nPrivate mUseSteelResolutionFloor As Boolean\n'
                    'Private mSteelResolutionSkips As Long, mLastSteelResolutionRatio As Double'),
                   (signature, 'Optional ByVal allowPhaseWindow As Boolean = False, _\n'
                    '        Optional ByVal useSignedSteelTerminal As Boolean = False, Optional ByVal useSteelResolutionFloor As Boolean = False)'),
                   (initialize, initialize+'\n    mUseSignedSteelTerminal = useSignedSteelTerminal\n'
                    '    mUseSteelResolutionFloor = useSignedSteelTerminal And useSteelResolutionFloor'),
                   (uncertainty, 'EstimateMaterialUncertainty(material, mUncertainty)'),
                   (estimate, 'EstimateMaterialUncertainty(material, estimate)'),
                   ('mSolver.TrialMeasuredLambdaUncertainty(measured)',
                    'EstimateMaterialUncertainty(material, measured, useMeasuredResidual:=True)'))
        for (old, new), expected in zip(changes, (1, 1, 1, 3, 2, 1), strict=True):
            assert body.count(old) == expected, old
            body = body.replace(old, new)
        body = replace_procedures(body, current, ('EstimateMaterialUncertainty', 'TryMaterialRemainder',
                                                   'MeasureMaterialStep', 'ReadSteelResolutionSkips'))
        # Сохраняет параметры опытного корректора, меняя только решение перед его вызовом.
        start = body.index('Private Function TryConfirmPhaseMaterial(')
        finish = body.index('\nEnd Function', start)
        current_start = current.index('Private Function TryConfirmPhaseMaterial(')
        current_finish = current.index('\nEnd Function', current_start)
        original = body[start:finish]
        working = current[current_start:current_finish]
        start_check = '    If Not MeasureMaterialStep('
        end_check = '        If Not TryRefineMaterialAdjoint('
        old_begin = original.index(start_check)
        old_end = original.index('    If mUncertainty + mRemainder > ', old_begin)
        old_end = original.index('\n', old_end)
        new_begin = working.index('    tolerance = mPolicy.MaterialTolerance(')
        new_end = working.index(end_check, new_begin)
        original = original[:old_begin] + working[new_begin:new_end].rstrip('\n') + original[old_end:]
        old_locals = '    Dim estimate As Double, remainder As Double'
        new_locals = next(line for line in working.splitlines() if line.startswith(old_locals))
        assert original.count(old_locals) == 1
        original = original.replace(old_locals, new_locals)
        body = body[:start]+original+body[finish:]
        diagnostic.write_text(body, encoding='utf-8', newline='\n')


def payload(label):
    """Берёт две фиксированные истории, различающиеся итогом знаковой проверки."""
    with ZipFile(ROOT/'tests/fixtures/CoupledASDCircle36NativeShortPlane20261226.zip') as archive:
        previous = archive.read('ShortPlane13/TestAcceptedBranch.bin')
        rejected = archive.read('ShortPlane26/TestAcceptedBranch.bin')
        if label == 'Rejected114':
            expected = json.loads(archive.read('TerminalBound/Summary.json'))['native_own_box']['relative']
            return rejected, expected
    with ZipFile(ROOT/'tests/fixtures/CoupledASDCircle36SignedTerminal20261226.zip') as archive:
        point = archive.read('StrictVBA/VBA/TestTightField-12.bin')
        expected = json.loads(archive.read('NativeCompact/Summary.json'))['Tight'][1]['relative']
    count, degree = unpack_from('<2i', previous)
    assert count == 114 and unpack_from('<2i', point) == (1, degree)
    return pack('<2i', 112, degree) + previous[8:8+111*(degree+2)*8] + point[8:], expected


def launch(args):
    """Проверяет встроенную оценку на действующих уравнениях без принятия новой истории."""
    source = args.source.resolve(strict=True)
    output = args.output.resolve()
    workspace = args.workspace.resolve(strict=True)
    assert source.is_relative_to(SCRATCH) and output.is_relative_to(SCRATCH) and not output.exists()
    assert disk_usage(SCRATCH).free >= 5_000_000_000
    raw, expected = payload(args.case)
    seed = workspace/(output.name+'.bin')
    with seed.open('xb') as stream:
        stream.write(raw)
    plan = workspace/(output.name+'-plan')
    build_plan(args.plan.resolve(strict=True), plan)
    driver = plan/'tools/diagnostics/ASDNativeEnd/Run-HollowExactGroupBranches.ps1'
    source_hash = sha256(source.read_bytes()).hexdigest().upper()
    command = [which('pwsh'), '-NoProfile', '-File', str(driver), '-Source', str(source), '-Output', str(output),
               '-DiagnosticSources', str(plan/'src'), '-Plan', str(plan), '-CaseName', 'full-36-1', '-SearchSeconds', '120',
               *OPTIONS, '-ReplayWorksheetFieldsPath', str(seed), '-MeasureRecordedMaterialProof',
               '-MeasureRecordedSignedSteelBound']
    with output.with_suffix('.log').open('xb') as log:
        result = run(command, cwd=ROOT, timeout=220, check=False, stdout=log, stderr=log, creationflags=CREATE_NO_WINDOW)
    if result.returncode:
        print(output.with_suffix('.log').read_text(encoding='utf-8', errors='replace')[-2400:], flush=True)
        raise SystemExit(result.returncode)
    case = output/'Cases/full-36-1'
    protocol = json.loads((case/'NativeRun.json').read_bytes())
    assert protocol['ReadOnly'] and protocol['SourceSHA256'] == source_hash
    assert protocol['MeasureRecordedSignedSteelBound'] and protocol['ReplayInputSHA256'] == sha256(raw).hexdigest().upper()
    assert protocol['WorksheetPath']['Mask'] == 36 and sha256(source.read_bytes()).hexdigest().upper() == source_hash
    index, factor, utilization, solved, uncertainty, elapsed = map(float, (case/'TestRecordedSignedSteelBound.tsv').read_bytes().split())
    assert index == unpack_from('<i', raw)[0] and solved == 1. and .99 <= utilization <= 1.
    assert abs(uncertainty/factor-expected) <= 2.e-6
    assert (uncertainty/factor <= .02) == (args.case == 'Confirmed112')
    print(args.case, factor, utilization, uncertainty/factor, elapsed, flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', required=True, type=Path)
    parser.add_argument('--plan', required=True, type=Path)
    parser.add_argument('--workspace', required=True, type=Path)
    parser.add_argument('--output', required=True, type=Path)
    parser.add_argument('--case', choices=('Confirmed112', 'Rejected114'), required=True)
    launch(parser.parse_args())
