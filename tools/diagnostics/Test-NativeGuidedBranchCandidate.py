"""Подготавливает и запускает только изолированную VBA-книгу с направляющим прогнозом физической ветви."""
from argparse import ArgumentParser
import hashlib
import json
import os
from pathlib import Path
import re
from runpy import run_path
import shutil
import subprocess
import time
from zipfile import ZipFile

here=Path(__file__).resolve().parent
repo=here.parents[1]
scratch=Path('D:/CodexScratch/RC_Section_NDM_TQ')
gate=scratch/'Gate1946ASDValidatedPeak_20261201'
ancestor=scratch/'Gate1941ASDSpatialPeakCold_20261201'
book=Path('docs/regression/Diagnostic.xlsm')
inp=gate/'NMTQFirstPeak/Input'
helpers=repo/'tmp/material-consistency'
packets=run_path(str(helpers/'TestFixedProjectionVBA.py'))
sha=packets['TestHash']
write=lambda p,d:p.write_text(json.dumps(d,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
common=run_path(str(here/'Test-CoupledSpatialContinuation.py'))


def install_projected_solver(snippet, use_tangent=False, test_half_step=False, steel_control=False, reduced_steel=False, steel_interpolation=False, soft_mode=False, material_pacing=False, extended_half=False, early_midpoint=False):
    """Добавляет резерв на фиксированной истории только в опытную сборку R04 и выше."""
    signature='Optional ByVal guideOnly As Boolean = False) As Boolean'
    assert snippet.count(signature)==1
    snippet=snippet.replace(signature,'Optional ByVal guideOnly As Boolean = False, Optional ByVal past As Collection, _\n        Optional ByVal olderLambda As Double = 0#, Optional ByVal prevLambda As Double = 0#, _\n        Optional ByVal allowPartial As Boolean = False, Optional ByRef reached As Double = 0#) As Boolean')
    snippet=snippet.replace('    ordinaryCalls = 0:', '    reached = target\n    ordinaryCalls = 0:')
    anchor='    If WallTimeExpired Then GoTo Clean'
    assert snippet.count(anchor)==1
    snippet=snippet.replace(anchor,anchor+'''
    If Not past Is Nothing Then
        Dim probeControl As Double
        If TryFrozenProjectionBridge(equations, past, olderLambda, prevLambda, accepted, found, log, allowPartial, probeControl) Then
            mTargetControl = probeControl: ActivateHybridContext
            If ConfirmGuidedPhysicalRoot(found, factor, log) Then
                reached = probeControl: usedGuide = True: TryGuidedSpatialPoint = True: GoTo Clean
            End If
            mTargetControl = target: ActivateHybridContext
        End If
    End If''')
    bridge=(here/'NativeFrozenProjectionBridge.vba').read_text('utf-8')
    if test_half_step:
        anchor='    s = 1# / 16#'
        assert bridge.count(anchor)==1
        bridge=bridge.replace(anchor,'''    If allowPartial Then
        h = 0.5 * fullStep
        For i = 1 To n: guess(i) = accepted(i) + h * velocity(i): Next i
        log = log & " midpoint"
        If TryFrozenProjectionProbe(equations, origin + h, 0.5, guess, trial, log, 32) Then
            If IsLocalProjectedTrial(b, c, trial, h) Then
                reached = origin + h: found = trial: TryFrozenProjectionBridge = True
                log = log & " partial=0.5": GoTo Restore
            End If
        End If
    End If
'''+anchor)
    if use_tangent:
        anchor='    If leftS <= 0# Then GoTo Restore'
        assert bridge.count(anchor)==1
        bridge=bridge.replace(anchor,'''    If leftS <= 0# And rightS > 0# Then
        If TryNeighboringProjectedRoot(equations, origin, fullStep, rightS, right, s, trial, log) Then
            left = right: leftS = rightS: right = trial: rightS = s
        End If
    End If\n'''+anchor)
        bridge+='\n'+(here/'NativeProjectedTangentSeed.vba').read_text('utf-8')
    if steel_control:
        snippet=snippet.replace('Optional ByRef reached As Double = 0#) As Boolean',
                                'Optional ByRef reached As Double = 0#, Optional ByVal quickSteel As Boolean = False) As Boolean')
        anchor='    If Not guideOnly Then\n        If GuidedRoot(equations, initial, found, 0.00000002, 65, log, ordinaryCalls) Then'
        assert snippet.count(anchor)==1
        snippet=snippet.replace(anchor,'''    Dim initialCalls As Long: initialCalls = 65
    If quickSteel Then initialCalls = 32
    If Not guideOnly Then
        If GuidedRoot(equations, initial, found, 0.00000002, initialCalls, log, ordinaryCalls) Then''')
        snippet=snippet.replace('    If WallTimeExpired Then GoTo Clean','    If quickSteel Or WallTimeExpired Then GoTo Clean',1)
        snippet+='\n'+(here/'NativePostpeakSteelControl.vba').read_text('utf-8')
    if reduced_steel:
        anchor='If GuidedRoot(equations, initial, found, 0.00000002, initialCalls, log, ordinaryCalls) Then'
        assert snippet.count(anchor)==1
        snippet=snippet.replace(anchor,'''Dim strictRoot As Boolean
        If quickSteel Then
            strictRoot = TryReducedSteelRoot(equations, initial, initialCalls, found, log, ordinaryCalls)
        Else
            strictRoot = GuidedRoot(equations, initial, found, 0.00000002, initialCalls, log, ordinaryCalls)
        End If
        If strictRoot Then''')
        snippet+='\n'+(here/'NativeReducedSteelRoot.vba').read_text('utf-8')
    if soft_mode:
        changes=[
            ('Optional ByVal quickSteel As Boolean = False) As Boolean',
             'Optional ByVal quickSteel As Boolean = False, Optional ByVal tryMode As Boolean = False) As Boolean'),
            ('Optional ByRef usedCalls As Long) As Boolean',
             'Optional ByRef usedCalls As Long, Optional ByRef hasBest As Boolean) As Boolean'),
            ('    usedCalls = solver.FunctionCalls','    hasBest = solver.HasBestPoint: usedCalls = solver.FunctionCalls'),
            ('Dim strictRoot As Boolean','Dim strictRoot As Boolean, hasBest As Boolean, modeRoot() As Double'),
            ('strictRoot = GuidedRoot(equations, initial, found, 0.00000002, initialCalls, log, ordinaryCalls)',
             '''strictRoot = GuidedRoot(equations, initial, found, 0.00000002, initialCalls, log, ordinaryCalls, hasBest)
            If Not strictRoot And tryMode And hasBest Then
                If TrySoftModeProbe(equations, found, past, acceptedFactor, modeRoot, log) Then
                    found = modeRoot: strictRoot = True: usedGuide = True
                End If
            End If''')]
        for marker,replacement in changes:
            assert snippet.count(marker)==1,marker
            snippet=snippet.replace(marker,replacement)
        snippet+='\n'+(here/'NativeSoftModeProbe.vba').read_text('utf-8')
    if steel_interpolation:
        marker='Optional ByVal tryMode As Boolean = False) As Boolean'
        assert snippet.count(marker)==1
        snippet=snippet.replace(marker,marker.replace(') As Boolean',', Optional ByVal interpolateSteel As Boolean = False) As Boolean'))
        marker='strictRoot = TryReducedSteelRoot(equations, initial, initialCalls, found, log, ordinaryCalls)'
        assert snippet.count(marker)==1
        snippet=snippet.replace(marker,marker+'''
            If Not strictRoot And interpolateSteel Then
                strictRoot = TrySteelStepInterpolation(equations, accepted, initial, past, found, reached, log)
                If strictRoot Then usedGuide = True
            End If''')
        snippet+='\n'+(here/'NativeSteelStepInterpolation.vba').read_text('utf-8')
    if material_pacing:
        marker='Optional ByVal interpolateSteel As Boolean = False) As Boolean'
        assert snippet.count(marker)==1
        snippet=snippet.replace(marker,marker.replace(') As Boolean',', _\n        Optional ByRef interpolated As Boolean) As Boolean'))
        marker='    ordinaryCalls = 0:'
        assert snippet.count(marker)==1
        snippet=snippet.replace(marker,'    interpolated = False\n'+marker)
        marker='If strictRoot Then usedGuide = True'
        assert snippet.count(marker)==1
        snippet=snippet.replace(marker,'If strictRoot Then usedGuide = True: interpolated = True')
    if extended_half:
        marker='Optional ByRef interpolated As Boolean) As Boolean'
        assert snippet.count(marker)==1
        snippet=snippet.replace(marker,marker.replace(') As Boolean',', Optional ByVal extendedHalf As Boolean = False) As Boolean'))
        marker='    If quickSteel Then initialCalls = 32'
        assert snippet.count(marker)==1
        snippet=snippet.replace(marker,marker+'\n    If quickSteel And extendedHalf Then initialCalls = 80')
    if early_midpoint:
        marker='ByVal allowPartial As Boolean, ByRef reached As Double) As Boolean'
        assert bridge.count(marker)==1
        bridge=bridge.replace(marker,'ByVal allowPartial As Boolean, ByRef reached As Double, _\n        Optional ByVal midpointOnly As Boolean, Optional ByVal skipMidpoint As Boolean) As Boolean')
        marker='    If allowPartial Then\n        h = 0.5 * fullStep'
        assert bridge.count(marker)==1
        bridge=bridge.replace(marker,marker.replace('If allowPartial Then','If allowPartial And Not skipMidpoint Then'))
        marker='    s = 1# / 16#'
        bridge=bridge.replace(marker,'    If midpointOnly Then GoTo Restore\n'+marker)
        marker='            If Not strictRoot And tryMode And hasBest Then'
        assert snippet.count(marker)==1
        snippet=snippet.replace(marker,'''            Dim triedMidpoint As Boolean, halfControl As Double, halfRoot() As Double
            If Not strictRoot And tryMode And allowPartial And Not WallTimeExpired Then
                triedMidpoint = True
                If TryFrozenProjectionBridge(equations, past, olderLambda, prevLambda, accepted, halfRoot, log, True, halfControl, midpointOnly:=True) Then
                    mTargetControl = halfControl: ActivateHybridContext
                    If ConfirmGuidedPhysicalRoot(halfRoot, factor, log) Then
                        reached = halfControl: usedGuide = True: TryGuidedSpatialPoint = True: GoTo Clean
                    End If
                    mTargetControl = target: ActivateHybridContext
                End If
            End If
'''+marker)
        marker='found, log, allowPartial, probeControl)'
        assert snippet.count(marker)==1
        snippet=snippet.replace(marker,marker[:-1]+', skipMidpoint:=triedMidpoint)')
    return snippet+'\n'+bridge


def install_postpeak_steel(controller):
    """Сохраняет выбранную проекцию при локализации, оставляя длину шага и контроль ориентации в метрике поля."""
    updates=[
        ('    Set mCurrentFields = fields: Set mTrace = trace: Set mLimitTrace = Nothing\n    a = fields(fields.Count - 1)',
         '''    Dim bar As Long, barStation As Long, steelHalf As Boolean, skipSteel As Boolean, controlled As Boolean
    Dim fixedRow() As Double, fixedCoordinate As Double, fixedBar As Long, fixedStation As Long
    Set mCurrentFields = fields: Set mTrace = trace: Set mLimitTrace = Nothing
    a = fields(fields.Count - 1)'''),
        ('        ds = stepSize: target = value + ds: seed = b',
         '''        bar = 0: barStation = 0: controlled = False
        If haveHigh Then
            row = fixedRow: value = fixedCoordinate: bar = fixedBar: barStation = fixedStation
        ElseIf Not skipSteel Then
            controlled = mSolver.SelectPostpeakSteelControl(fields, tensorSpacing, row, value, bar, barStation)
        End If
        ds = stepSize
        If controlled And steelHalf Then ds = 0.5 * stepSize
        target = value + ds: seed = b'''),
        ('fields, oldFactor, fa, Not haveHigh, reached)','fields, oldFactor, fa, Not haveHigh, reached, controlled)'),
        ('        mProbeDetails = "Число принятых полей " & fields.Count',
         '''        If bar > 0 Then log = "bar=" & bar & ",station=" & barStation & " " & log
        mProbeDetails = "Число принятых полей " & fields.Count'''),
        ('            stepSize = ds * 0.5\n            If stepSize < tensorSpacing / 64# Then Exit Do',
         '''            If controlled Then
                If steelHalf Then skipSteel = True
                steelHalf = Not steelHalf
            Else
                stepSize = ds * 0.5
                If stepSize < tensorSpacing / 64# Then Exit Do
            End If'''),
        ('                Dim uncertainty As Double\n                If Not mSolver.TrialLambdaUncertainty',
         '''                If Not haveHigh Then
                    fixedRow = row: fixedCoordinate = value: fixedBar = bar: fixedStation = barStation
                End If
                Dim uncertainty As Double
                If Not mSolver.TrialLambdaUncertainty'''),
        ('                a = b: b = x: fa = fb: fb = lambda',
         '                steelHalf = False: skipSteel = False\n                a = b: b = x: fa = fb: fb = lambda')]
    for anchor,replacement in updates:
        assert controller.count(anchor)==1,anchor
        controller=controller.replace(anchor,replacement)
    return controller


def install_material_pacing(controller):
    edits=[
        ('    Dim fixedRow() As Double, fixedCoordinate','    Dim materialPacing As Boolean, interpolated As Boolean, steelUse As Double, steelIncrement As Double, proposed As Double\n    Dim fixedRow() As Double, fixedCoordinate'),
        ('tensorSpacing, row, value, bar, barStation)','tensorSpacing, row, value, bar, barStation, steelUse, steelIncrement)'),
        ('        If controlled And steelHalf Then ds = 0.5 * stepSize','''        If controlled And materialPacing Then
            proposed = PostpeakMaterialStep(tensorSpacing, steelUse, steelIncrement)
            If proposed > 0# Then ds = proposed
        End If
        If controlled And steelHalf Then ds = 0.5 * ds'''),
        ('controlled And steelHalf And Not haveHigh)','controlled And steelHalf And Not haveHigh, interpolated)'),
        ('        If bar > 0 Then log =','        If materialPacing And controlled Then log = "pace use=" & steelUse & ",du=" & steelIncrement & " " & log\n        If bar > 0 Then log ='),
        ('                steelHalf = False: skipSteel = False','                If interpolated Then materialPacing = True\n                steelHalf = False: skipSteel = False')]
    for marker,replacement in edits:
        assert controller.count(marker)==1,marker
        controller=controller.replace(marker,replacement)
    return controller+'\n'+(here/'NativeMaterialStep.vba').read_text('utf-8')


def install_projected_call(body, diagnostic, allow_partial=False):
    """Передаёт три последние физические точки и соответствующие множители из одной принятой истории."""
    if diagnostic:
        anchor='        solved = solver.TryGuidedSpatialPoint('
        declarations='''        Dim oldFactor As Double
        If count > 2 Then oldFactor = factors(count - 2)
'''
        old_end='ordinaryCalls, usedGuide, useGuideOnly)'
        new_end='ordinaryCalls, usedGuide, useGuideOnly, history, oldFactor, prevFactor)'
        commit='                solver.AcceptStep: acceptedCount = acceptedCount + 1'
        assert body.count(commit)==1
        body=body.replace(commit,commit+'\n                history.Add fieldOut: count = count + 1: ReDim Preserve factors(1 To count): factors(count) = factor')
    else:
        anchor='        solved = mSolver.TryGuidedSpatialPoint('
        declarations='''        Dim oldFactor As Double
        If fields.Count > 2 Then trace.ReadPoint fields.Count - 2, fraction, oldFactor
'''
        old_end='ordinaryCalls, usedGuide)'
        new_end='ordinaryCalls, usedGuide, False, fields, oldFactor, fa)'
    assert body.count(anchor)==1 and body.count(old_end)==1
    if allow_partial:
        declarations+='        Dim reached As Double\n'
        if diagnostic:
            new_end=new_end[:-1]+', Not (haveHigh Or firstOnly), reached)\n        If solved And reached <> target Then stepSize = reached - coordinateNow: target = reached'
        else:
            new_end=new_end[:-1]+', Not haveHigh, reached)\n        If solved And reached <> target Then ds = reached - value: target = reached'
    return body.replace(anchor,declarations+anchor).replace(old_end,new_end)


def staged(lab):
    import numpy as np
    before=gate/book
    assert sha(before)=='EC378595C04E49A3EA57F2516BE9FA8C07B5FE461D06C7458F0B226FEFC616DF'
    assert not lab.exists()
    lab.mkdir()
    for sub in ('src','tests','Temp','docs/regression','workbook/output','tools/build_workbook'):
        (lab/sub).mkdir(parents=True,exist_ok=True)
    shutil.copyfile(before,lab/book)
    shutil.copyfile(gate/'workbook/output/RC_Section_NDM.xlsm',lab/'workbook/output/RC_Section_NDM.xlsm')
    for f in (gate/'tools/build_workbook').iterdir():
        if f.is_file():shutil.copyfile(f,lab/'tools/build_workbook'/f.name)
    name='CCoupledNewtonSolver'
    raw=(ancestor/'src'/f'{name}.cls').read_text('utf-8-sig')
    testname='modTestSelectableMaterialCore'
    test=(gate/'tests'/f'{testname}.bas').read_text('utf-8-sig')
    decoder,body,read=run_path(str(helpers/'Inspect-TestResolutionVBA.py'))['TestHelpers'](repo)
    canonical=run_path(str(helpers/'Inspect-TestASDSourceMerge.py'))['TestCanonicalVBANumbers']
    with ZipFile(before) as zipfile:components=read(decoder['TestContainer'](zipfile.read('xl/vbaProject.bin')))[1]
    for component,source in ((name,raw),(testname,test)):
        assert canonical(body(source,component)[0])==canonical(body(components[component],component)[0]),component
    anchor='Private mMatrix() As Double, mExternal() As Double, mResidual() As Double'
    assert raw.count(anchor)==1
    raw=raw.replace(anchor,anchor+'\nPrivate mResidualGuideScale As Double, mResidualGuideOrigin() As Double')
    anchor='ICoupledEquationSystem_TryEvaluate = ReadEquationSystem(coordinates, withJacobian, residual, jacobian, False)'
    assert raw.count(anchor)==1
    raw=raw.replace(anchor,anchor+'''
    If ICoupledEquationSystem_TryEvaluate And mResidualGuideScale <> 0# Then
        Dim i As Long
        For i = 1 To UBound(residual): residual(i) = residual(i) - mResidualGuideScale * mResidualGuideOrigin(i): Next i
    End If''')
    snippet=(here/'NativeGuidedBranchSolver.vba').read_text('utf-8')
    includes_arc=int(lab.name[-2:])>=3
    if includes_arc:
        snippet=snippet.replace('usedGuide = True: guide = accepted','usedGuide = True\n    guide = accepted')
        snippet=run_path(str(here/'Test-NativeResidualGuideArc.py'))['install'](snippet)
    revision=int(lab.name[-2:])
    if revision>=4:
        snippet=install_projected_solver(snippet,use_tangent=revision>=5,test_half_step=revision>=7,steel_control=revision>=8,reduced_steel=revision>=9,soft_mode=revision>=11,steel_interpolation=revision>=12,material_pacing=revision>=13,extended_half=revision>=14,early_midpoint=revision==16)
    raw+='\n'+snippet
    (lab/'src'/f'{name}.cls').write_text(raw,encoding='utf-8-sig')
    fn=test[test.index('Public Function TestRunExactArcTask'):test.index('    Dim initial As Variant, revision As Long, started As Double')]
    fn=fn[fn.index('    On Error GoTo Failed'):]
    fn='Public Function TestRunNativeGuided(ByVal folder As String) As String\n'+fn
    fn=fn.replace('    Dim section As CSectionModel','    Dim started As Double, budget As New CCoupledWallBudget\n    started = Timer: budget.Initialize 240#\n    Dim section As CSectionModel')
    fn=fn.replace('    If Not solver.ReplayAcceptedFields','    solver.SetWallBudget budget\n    If Not solver.ReplayAcceptedFields')
    if includes_arc:
        fn=fn.replace('started = Timer: budget.Initialize 240#','started = Timer\n    If Len(Dir$(folder & "\\Input\\ShortProbe.flag")) > 0 Then budget.Initialize 95# Else budget.Initialize 240#')
    fn+= (here/'NativeGuidedBranchProbe.vba').read_text('utf-8').split('    Dim revision As Long',1)[1]
    fn=fn.replace('    requested = task(1) - task(5)\n, log As String','    requested = task(1) - task(5)\n    Dim revision As Long, log As String')
    if int(lab.name[-2:])>=4:
        fn=install_projected_call(fn,True,allow_partial=int(lab.name[-2:])>=6)
    if int(lab.name[-2:])>=7:
        anchor='Not (haveHigh Or firstOnly), reached)'
        assert fn.count(anchor)==1
        fn=fn.replace(anchor,'Not haveHigh And (Not firstOnly Or Len(Dir$(folder & "\\Input\\InteriorStep.flag")) > 0), reached)')
    if int(lab.name[-2:])>=11:
        marker='Or Len(Dir$(folder & "\\Input\\InteriorStep.flag")) > 0), reached)'
        assert fn.count(marker)==1
        fn=fn.replace(marker,marker[:-1]+', False, Len(Dir$(folder & "\\Input\\ModeProbe.flag")) > 0)')
    if int(lab.name[-2:])>=13:
        marker=', False, Len(Dir$(folder & "\\Input\\ModeProbe.flag"))'
        assert fn.count(marker)==1
        fn=fn.replace(marker,', Len(Dir$(folder & "\\Input\\SteelProbe.flag")) > 0, Len(Dir$(folder & "\\Input\\ModeProbe.flag"))')
        marker='            strict = True'
        assert fn.count(marker)==1
        fn=fn.replace(marker,'''            If Len(Dir$(folder & "\\Input\\MeasureResolution.flag")) > 0 Then
                Dim loadUncertainty As Double
                If Not solver.TrialLambdaUncertainty(0.000001, 0#, loadUncertainty) Then Err.Raise 5, , "Не определена чувствительность множителя к невязке."
                log = log & " lambdaUncertainty=" & CStr(loadUncertainty)
            End If
'''+marker)
    if revision>=14:
        marker='Len(Dir$(folder & "\\Input\\ModeProbe.flag")) > 0)'
        assert fn.count(marker)==1
        fn=fn.replace(marker,marker[:-1]+', extendedHalf:=Len(Dir$(folder & "\\Input\\ExtendedHalf.flag")) > 0)')
    assert 'Dim revision As Long, log As String' in fn
    if revision==15:
        fn+='\n'+(here/'NativeGuidedTailReplay.vba').read_text('utf-8')
    (lab/'tests'/f'{testname}.bas').write_text(test+'\n'+fn,encoding='utf-8-sig')
    controller='CCoupledDeformationContinuation'
    control=(gate/'src'/f'{controller}.cls').read_text('utf-8-sig')
    assert canonical(body(control,controller)[0])==canonical(body(components[controller],controller)[0])
    replacements=[
        ('Private mVerifiedPeak As TBranchPoint','Private mGuidedTailMaterialComplete As Boolean, mGuidedTailStarted As Boolean\nPrivate mVerifiedPeak As TBranchPoint'),
        ('mVerifiedPeakAccuracy = 0#: mVerifiedPeakDesignIndex = 0','mGuidedTailMaterialComplete = False: mGuidedTailStarted = False\n    mVerifiedPeakAccuracy = 0#: mVerifiedPeakDesignIndex = 0'),
        ('If keepRight And mSearchAccuracy.StopAfterFirstPeak And mSolver.HasPrincipalBoundaries','If keepRight And mSolver.HasPrincipalBoundaries'),
        ('If UsesCombinedSpatialLoads() Then\n            Dim installed','If UsesCombinedSpatialLoads() Or Not mSearchAccuracy.StopAfterFirstPeak Then\n            Dim installed'),
        ('If mSearchAccuracy.HasRequiredPeakDrop(peak.Lambda, peak.uncertainty, following.Lambda, following.uncertainty) Then','If SpatialVerificationShoulder(peak.Lambda, peak.uncertainty, following.Lambda, following.uncertainty) Then'),
        ('If Not mSearchAccuracy.HasVerifiedPeakDrop(peak.Lambda, accuracy, peak.uncertainty, tail.Lambda, tail.uncertainty) Then Exit Function','If accuracy > mSearchAccuracy.PeakTolerance(peak.Lambda) Then Exit Function\n    If Not SpatialVerificationShoulder(peak.Lambda, peak.uncertainty, tail.Lambda, tail.uncertainty) Then Exit Function'),
        ('VerifySpatialFirstPeak = TryCompleteFirstPeak(fields, tail)','If mSearchAccuracy.StopAfterFirstPeak Then\n        VerifySpatialFirstPeak = TryCompleteFirstPeak(fields, tail)\n    Else\n        mGuidedTailStarted = True\n        mDesignHistoryIndex = design\n        mGuidedTailMaterialComplete = FollowVerifiedSpatialTail(fields, trace)\n        VerifySpatialFirstPeak = mGuidedTailMaterialComplete\n    End If'),
        ('If mFirstPeakDropReached Then Exit Sub','If mFirstPeakDropReached Or mGuidedTailMaterialComplete Then Exit Sub'),
        ('If mSpatialPeakAttempted Then\n                    StopSearch','If mGuidedTailStarted Then\n                    StopSearch "Продолжение после подтверждённого пика не завершено. " & mProbeDetails\n                    Exit Sub\n                End If\n                If mSpatialPeakAttempted Then\n                    StopSearch')]
    for old,new in replacements:
        assert control.count(old)==1,old
        control=control.replace(old,new)
    control+='\n'+(here/'NativeGuidedBranchController.vba').read_text('utf-8')
    if int(lab.name[-2:])>=4:
        control=install_projected_call(control,False,allow_partial=int(lab.name[-2:])>=6)
    if int(lab.name[-2:])>=8:
        control=install_postpeak_steel(control)
    if int(lab.name[-2:])>=11:
        marker='Not haveHigh, reached, controlled)'
        assert control.count(marker)==1
        control=control.replace(marker,'Not haveHigh, reached, controlled, skipSteel And Not haveHigh)')
    if int(lab.name[-2:])>=12:
        marker='reached, controlled, skipSteel And Not haveHigh)'
        assert control.count(marker)==1
        control=control.replace(marker,marker[:-1]+', controlled And steelHalf And Not haveHigh)')
    if int(lab.name[-2:])>=13:
        control=install_material_pacing(control)
    if revision>=14:
        marker='controlled And steelHalf And Not haveHigh, interpolated)'
        assert control.count(marker)==1
        control=control.replace(marker,marker[:-1]+', materialPacing And controlled And steelHalf And Not haveHigh)')
    if revision in (17,18):
        marker='    incoming = mSolver.SpatialFieldDistance(a, b): stepSize = incoming'
        assert control.count(marker)==1
        control=control.replace(marker,marker+'\n    materialPacing = True')
    if revision==15:
        marker='    incoming = mSolver.SpatialFieldDistance(a, b): stepSize = incoming'
        assert control.count(marker)==1
        control=control.replace(marker,marker+'''
    Dim previousCalls As Long
    If modTestSelectableMaterialCore.TestRestoreGuidedTail(mSolver, fields, trace, mOffset, mDirection, mProbeCount, previousCalls) Then
        Dim older() As Double: older = fields(fields.Count - 2)
        a = fields(fields.Count - 1): b = fields(fields.Count)
        trace.ReadPoint fields.Count - 1, fraction, fa: trace.ReadPoint fields.Count, fraction, fb
        distance = mSolver.SpatialFieldDistance(a, b): q = 1#
        If Not mSolver.SpatialIncrementAdvances(older, a, b, actualAdvance, reference) Then Err.Raise 5, , "Последнее архивное приращение изменило направление."
        If previousCalls <= 30 And actualAdvance > 0.8 * distance Then q = 1.35
        stepSize = GeomMin(GeomMax(incoming, 0.25 * mSolver.SpatialFieldDistance(zero, b)), distance * q)
        materialPacing = True
        mPeakVerificationDetails = mPeakVerificationDetails & " | TEST verified native history replay, H=" & fields.Count
    End If''')
    (lab/'src'/f'{controller}.cls').write_text(control,encoding='utf-8-sig')
    parent={'WorkbookSHA256':sha(before)}
    write(lab/'ParentCodeUpdate.json',parent)
    g=(gate/'Guard-IsolatedOffice.ps1').read_text('utf-8-sig')
    g=g[g.index('\n')+1:]
    g='$protected=@{}; foreach($p in @(Get-Process Excel -ErrorAction SilentlyContinue)){$protected[$p.Id]=$p.StartTime.ToUniversalTime().Ticks}\n'+g
    (lab/'Guard-IsolatedOffice.ps1').write_text(g,encoding='utf-8-sig')
    modules=[controller,name,testname]
    if revision==18:
        tangent='CCoupledASDTangent'
        original=(repo/'src/Materials'/f'{tangent}.cls').read_text('utf-8-sig')
        assert canonical(body(original,tangent)[0])==canonical(body(components[tangent],tangent)[0])
        original=original[:original.index("' Собирает полную двойную сумму")]
        marker='Private mElastic(1 To 3, 1 To 3, 1 To 6) As Double'
        assert original.count(marker)==1
        original=original.replace(marker,marker+'\nPrivate mElasticRow(1 To 3, 1 To 6) As Long')
        marker='    mReady = True'
        assert original.count(marker)==1
        original=original.replace(marker,'''    Dim column As Long
    For column = 1 To 6
        For j = 1 To 3
            For i = 1 To 3
                If mElastic(i, j, column) <> 0# Then
                    If mElasticRow(j, column) <> 0 Then Err.Raise 5, "CCoupledASDTangent", "Неверная структура изотропного упругого тензора."
                    mElasticRow(j, column) = i
                End If
            Next i
        Next j
    Next column
'''+marker)
        (lab/'src'/f'{tangent}.cls').write_text(original+(here/'NativeSparseSpectralTangent.vba').read_text('utf-8'),encoding='utf-8-sig')
        modules.append(tangent)
    if int(lab.name[-2:])>=9:
        affine='CAffineControlEquations'
        shutil.copyfile(here/(affine+'.cls'),lab/'src'/(affine+'.cls'))
        modules.append(affine)
    if int(lab.name[-2:])>=6:
        section='CCoupledSectionAnalysis'
        analysis=(repo/'src/Solver'/f'{section}.cls').read_text('utf-8-sig')
        assert canonical(body(analysis,section)[0])==canonical(body(components[section],section)[0])
        anchor='    Dim repeated As CCapacityResult, repeatedTrace As CCoupledLoadTrace, repeatedFields As Collection'
        assert analysis.count(anchor)==1
        analysis=analysis.replace(anchor, '    If Not mCapacityBudget Is Nothing Then\n        If mCapacityBudget.IsExpired Then Exit Function\n    End If\n'+anchor)
        (lab/'src'/f'{section}.cls').write_text(analysis,encoding='utf-8-sig')
        modules.append(section)
    comp=(gate/'Compile-TestASDAutoRuntime.ps1').read_text('utf-8-sig').replace("@('CCoupledDeformationContinuation','CStrengthResult')",'@('+','.join(repr(m) for m in modules)+')')
    (lab/'Compile.ps1').write_text(comp,encoding='utf-8-sig')
    files=list((lab/'src').iterdir())+list((lab/'tests').iterdir())+[lab/'Compile.ps1',lab/'Guard-IsolatedOffice.ps1']
    write(lab/'Preparation.json',{'inputs':{str(f.relative_to(lab)):sha(f) for f in files}})
    src=repo/'docs/reports/Coupled6DAutonomousAfterColdPeak17_2026-12-01.npz'
    header,offset,direction=packets['TestReadPacket'](gate/'NMTQFirstPeak/Native/MainCapacityHistory.bin',b'NDMMAINHIST00003')[:3]
    metric=run_path(str(helpers/'TestNativeSecantGuide.py'))['TestGuideMetric']()
    with np.load(src) as z:
        for label,count in [('H23',23),('H23Guide',23),('H17',17)]:
            path=lab/label/'Input';path.mkdir(parents=True);(path.parent/'Native').mkdir()
            for f in inp.iterdir():
                if f.is_file():shutil.copyfile(f,path/f.name)
            states=z['history_states'][:count]
            vec=[header,offset,direction,[count]]
            for st in states:vec.extend(([1.,st[-1]],st[:60]))
            (path/'SelectedHistory.bin').write_bytes(packets['TestPack'](b'NDMMAINHIST00003',vec))
            a,b=states[-2:];sec=b-a
            length=float(np.sqrt(sec[:56]@metric@sec[:56]));row=np.r_[metric@sec[:56]/length,np.zeros(4)]
            current=sum(float(i) for i in row*b[:60]);prev=sum(float(i) for i in row*a[:60])
            if count==23:
                # Сохраняется лишь поставленная проба и обычный экстраполированный вход, без будущего корня/направляющей.
                row=z['trial007_row'];seed=z['trial007_seed']
                current=sum(float(i) for i in row*b[:60]);prev=sum(float(i) for i in row*a[:60])
                rr=json.loads(src.with_suffix('.json').read_bytes())['physical_trials'][6]
                goal=rr['target']
                (path/'Single.flag').touch()
                if label=='H23Guide':(path/'ForceGuide.flag').touch()
            else:
                seed=b+sec;goal=current+length
            task=[goal,seed[-1],1.,30.,current,prev,goal-current,1.]
            (path/'ExactArcTask.bin').write_bytes(packets['TestPack'](b'NDMEXACTTASK0001',[task,row,seed[:60],b[:60],a[:60]]))
    path=lab/'Cold/Input';path.mkdir(parents=True);(path.parent/'Native').mkdir()
    for f in inp.iterdir():
        if f.name not in ('FirstPeak.flag','LimitStopPolicy.bin'):
            shutil.copyfile(f,path/f.name)
    import struct
    policy=gate/'NMTFull/Input/LimitStopPolicy.bin'
    assert struct.unpack('<i3d',policy.read_bytes())==(3,0.,0.,240.)
    shutil.copyfile(policy,path/policy.name)
    if includes_arc:
        reference=scratch/'NativeGuidedFull1946_20261201_R02'
        evidence=json.loads((reference/'NativeEvidence.json').read_bytes())['runs']['H17']
        trials=[t for t in evidence['trials'] if t['strict'] and t['local'] and t['material']<=1.]
        old=packets['TestReadPacket'](reference/'H17/Input/SelectedHistory.bin',b'NDMMAINHIST00003')
        states=[np.r_[field,lamb[-1]] for lamb,field in zip(old[4::2],old[5::2])]
        for t in trials:
            assert t['prior_new_accepts']==len(states)-17
            info,field,*_=packets['TestReadPacket'](reference/'H17/Native'/t['file'],b'NDMGUIDEPOINT001')
            states.append(np.r_[field,info[0]])
        assert len(states)==30
        path=lab/'H30/Input';path.mkdir(parents=True);(path.parent/'Native').mkdir()
        for f in inp.iterdir():
            if f.is_file():shutil.copyfile(f,path/f.name)
        vec=list(old[:3])+[[len(states)]]
        for st in states:vec.extend(([1.,st[-1]],st[:60]))
        (path/'SelectedHistory.bin').write_bytes(packets['TestPack'](b'NDMMAINHIST00003',vec))
        norm=lambda x:float(np.sqrt(x[:56]@metric@x[:56]))
        a,b=states[-2:];sec=b-a;spacing=norm(sec);row=np.r_[metric@sec[:56]/spacing,np.zeros(4)]
        latest=next(line for line in evidence['Guided.log'].splitlines() if line.startswith('probe='+str(int(Path(trials[-1]['file']).stem[5:]))+' '))
        calls=int(re.search(r',f=(\d+),j=',latest).group(1))
        growth=1.35 if 'defect=' not in latest and calls<=30 and info[5]>.8*info[4] else 1.
        ds=min(max(norm(states[16]-states[15]),.25*norm(b)),spacing*growth)
        seed=b+ds/spacing*sec
        now=float(row@b[:60]);prev=float(row@a[:60]);target=now+ds
        (path/'ExactArcTask.bin').write_bytes(packets['TestPack'](b'NDMEXACTTASK0001',[[target,seed[-1],1.,30.,now,prev,ds,1.],row,seed[:60],b[:60],a[:60]]))
        (path/'Single.flag').touch();(path/'ShortProbe.flag').touch()
        write(path.parent/'Predictor.json',dict(prefix_count=len(states),source=str(reference),last_accepted_file=trials[-1]['file'],
            ordinary_calls=calls,growth=growth,spacing=spacing,requested=ds,target=target,seed_lambda=seed[-1]))
    if int(lab.name[-2:])>=5:
        prepare_cold_interruption(lab,metric)
    if int(lab.name[-2:])>=7:
        prepare_cold_interruption(lab,metric,case_name='H40',count=40,proof='ColdPartialProjection')
        (lab/'H40/Input/InteriorStep.flag').touch()


def prepare_cold_interruption(lab,metric,case_name='H29',count=29,proof='ColdFrozenProjection'):
    """Воспроизводит проекцию остановки из последней пары принятых полей и записанного размера шага."""
    import numpy as np
    folder=lab/case_name
    (folder/'Native').mkdir(parents=True)
    shutil.copytree(lab/'Cold/Input',folder/'Input')
    path=folder/'Input'
    archive=repo/f'docs/reports/Coupled6D{proof}_2026-12-01.zip'
    with ZipFile(archive) as z:
        name=next(s for s in z.namelist() if '/MainCapacityHistory.bin.Accepted.' in s)
        (path/'SelectedHistory.bin').write_bytes(z.read(name))
        log=z.read('Cold/Native/MainCapacity.txt').decode('utf-8-sig')
    ds=float(re.search(rf'от H={count}, lambda=[\d.E+\-]+, шаг=([\d.E+\-]+?)\. Таймер',log)[1])
    hist=packets['TestReadPacket'](path/'SelectedHistory.bin',b'NDMMAINHIST00003')
    assert hist[3][0]==count
    a,b=hist[-3],hist[-1]
    move=b-a
    length=float(np.sqrt(move[:56]@metric@move[:56]))
    row=np.r_[metric@move[:56]/length,np.zeros(4)]
    origin=float(row@b)
    guess=b+ds/length*move
    factor=hist[-2][-1]+ds/length*(hist[-2][-1]-hist[-4][-1])
    (path/'ExactArcTask.bin').write_bytes(packets['TestPack'](b'NDMEXACTTASK0001',[[origin+ds,factor,1.,30.,origin,float(row@a),ds,1.],row,guess,b,a]))
    (path/'Single.flag').touch()
    (path/'ShortProbe.flag').touch()


def run(lab,role,*,test_macro=None):
    assert common['has_reserve'](common['memory']())
    controls={'NMTFull','NMTQFirstPeak','TPositive','NM'}
    baseline=role.removesuffix('Configured')
    reference=scratch/'Check1946ASDBaseDirections_20261201' if baseline in ('TPositive','NM') else gate
    if baseline in controls:
        path=lab/role
        path.mkdir()
        (path/'Native').mkdir()
        shutil.copytree(reference/baseline/'Input',path/'Input')
    if role=='MaterialTangent':
        path=lab/role
        path.mkdir()
        (path/'Native').mkdir()
        data=scratch/'AnalyticASDTangent0220261118/Data'
        for n in ('History.csv','default.csv','ndm_uniaxial.csv'):
            shutil.copyfile(data/n,path/n)
    env=dict(os.environ,TEMP=str(lab/'Temp'),TMP=str(lab/'Temp'),
             PSModulePath=str(Path(os.environ['SystemRoot'])/'System32/WindowsPowerShell/v1.0/Modules'))
    if role=='compile':
        command=['powershell.exe','-NoProfile','-ExecutionPolicy','Bypass','-File',str(lab/'Compile.ps1')]
    else:
        assert json.loads((lab/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))['Compiled']
        capacity_case=role in ('Cold','TailFrom52') or baseline in controls
        macro='modTestSelectableMaterialCore.'+('TestRunASDSpatialMainCapacity' if capacity_case else 'TestRunNativeGuided')
        watchdog={'Cold':270,'TailFrom52':270,'H17':270,'NMTFull':270,'NMTQFirstPeak':150,'H30':118,'H40':118}.get(role,105)
        if role.endswith('Configured'):
            plan=json.loads((reference/'Plan.json').read_text('utf-8-sig'))
            control=next(case for case in plan['cases'] if case['folder']==baseline)
            macro=control['macro']
            watchdog=control['maximum_seconds']
        if role.startswith('H29'):
            watchdog=118
        if role=='MaterialTangent':
            macro='modTestCoupledASDTangent.RunTestCoupledASDTangent'
            watchdog=165
        if test_macro:
            macro=test_macro
        command=['powershell.exe','-NoProfile','-ExecutionPolicy','Bypass','-File',str(lab/'tools/build_workbook/Run-Audit03Watchdog.ps1'),
                 '-SourceWorkbook',str(lab/book),'-ReportPath',role+'/Native/Probe.txt','-Macro',
                 macro,'-MacroArgument1',str(lab/role),'-TimeoutSeconds',str(watchdog)]
    began=time.monotonic()
    with (lab/(role+'.console')).open('wb') as stream:
        proc=subprocess.Popen(command,cwd=lab,env=env,stdout=stream,stderr=subprocess.STDOUT,creationflags=subprocess.CREATE_NO_WINDOW)
        proc.wait()
    write(lab/(role+'-closure.json'),dict(exit_code=proc.returncode,wall_s=time.monotonic()-began))
    if proc.returncode:raise RuntimeError('See '+str(lab/(role+'.console')))


def audit(lab):
    """Пересчитывает четыре группы невязок из нативных полей, добавляет фактический итог холодной ветви."""
    import numpy as np
    data={}
    report=dict(workbook_sha256=sha(lab/book), input_workbook_sha256=sha(gate/book), runs={})
    for role in ('H23','H17','H30','H40',*(p.name for p in sorted(lab.glob('H29*')) if p.is_dir()),'Cold'):
        path=lab/role/'Native'
        if not (lab/(role+'-closure.json')).exists():
            continue
        record=dict(process=json.loads((lab/(role+'-closure.json')).read_bytes()))
        report['runs'][role]=record
        closure=path/'Probe.txt.ProcessClosure.json'
        if closure.exists():
            s=json.loads(closure.read_text('utf-8-sig'))
            record['pid_closure']={k:v for k,v in s.items() if isinstance(v,(bool,str,int)) and not k.endswith('Path')}
        if role=='Cold':
            import struct
            timing=path/'MainTiming.bin'
            if timing.exists():
                count,*values=struct.unpack('<i8d',timing.read_bytes())
                assert count==8
                record['timing']=dict(zip(('macro_s','analysis_s','operator_export_s','SolveCapacity_s','output_s','section_points','concrete_points','degrees'),values))
            capacity=path/'MainCapacity.bin'
            if capacity.exists():
                vectors=packets['TestReadPacket'](capacity,b'NDMMAINCAP000001')
                record['capacity']=dict(zip(('elapsed','has_ultimate','lambda_capacity','has_steel_limit','coupled_limit_lambda','peak_lambda','peak_accuracy','has_lower_bound','lower_bound','Mx_ultimate'),vectors[0]))
                record['lambda_trace']=[v[-1] for v in vectors[2:]]
            record['explicit_inputs']={f.name:sha(f) for f in (path.parent/'Input').iterdir()}
            for f in (path/'MainCapacity.txt',path/'Probe.txt'):
                if f.exists():
                    record[f.name]=f.read_text('utf-8-sig',errors='replace')[-16000:]
            checkpoints=sorted(path.glob('MainCapacityHistory.bin.Progress.*.txt'))
            record['progress_count']=len(checkpoints)
            if checkpoints:
                record['last_progress']=checkpoints[-1].read_text('utf-8-sig',errors='replace')[-12000:]
            snapshots=sorted(path.glob('MainCapacityHistory.bin.Accepted.*.bin'))
            best=None
            for f in snapshots:
                packet=packets['TestReadPacket'](f,b'NDMMAINHIST00003')
                if best is None or packet[3][0]>=best[0]:
                    best=(packet[3][0],f,packet)
            if best:
                count,f,packet=best
                states=np.asarray([np.r_[field,lamb[-1]] for lamb,field in zip(packet[4::2],packet[5::2])])
                data['Cold_longest_accepted_states']=states
                record['longest_accepted']=dict(count=int(count),file=f.name,sha256=sha(f),lambdas=states[:,-1].tolist())
                frozen=data.get('H17_initial_states')
                if frozen is not None and len(states)>=len(frozen):
                    delta=abs(states[:len(frozen)]-frozen)
                    record['cold_H17_against_diagnostic_prefix']=dict(maximum_field_difference=delta[:,:60].max(),maximum_lambda_difference=delta[:,60].max(),
                        identical=bool(np.array_equal(states[:len(frozen)],frozen)))
                    native=report['runs']['H17']['trials']
                    diffs=[]
                    for trial in native:
                        index=len(frozen)+trial['prior_new_accepts']
                        if index<len(states) and trial['local'] and trial['material']<=1.:
                            tag='H17_'+Path(trial['file']).stem+'_state'
                            diffs.append(abs(data[tag]-states[index]))
                    if diffs:
                        d=np.array(diffs)
                        record['cold_vs_restart_new_fields']=dict(count=len(diffs),maximum_field_difference=d[:,:60].max(),maximum_lambda_difference=d[:,60].max())
            continue
        initial=packets['TestReadPacket'](path.parent/'Input/SelectedHistory.bin',b'NDMMAINHIST00003')
        header,offset,direction=initial[:3]
        data[role+'_initial_states']=np.asarray([np.r_[field,lamb[-1]] for lamb,field in zip(initial[4::2],initial[5::2])])
        record.update(input_states_count=int(initial[3][0]),trials=[])
        for f in sorted(path.glob('Field*.bin')):
            info,field,forces,row,res,seed=packets['TestReadPacket'](f,b'NDMGUIDEPOINT001')
            factor,target,ds,spacing,distance,advance,material,steel,critical,kind,revision,count,sec=info
            groups=[max(abs(res[:56])),max(abs(res[56:60]))*30000.,
                    abs(row@field-target)*30000.,max(abs(forces-offset-factor*direction)/(header[3]*np.array([1.,header[4],header[4],header[4],1.,1.])))]
            tag=role+'_'+f.stem
            data[tag+'_state']=np.r_[field,factor]
            for name,arr in [('forces',forces),('projection',row),('residual',res),('seed',seed),('metadata',info)]:
                data[tag+'_'+name]=arr
            record['trials'].append(dict(file=f.name,sha256=sha(f),lambda_value=factor,weak_gauge_projection_force_MPa=groups,
                strict=bool(max(groups)<=1e-6),local=bool(advance>0 and distance<=3*min(advance,ds)),material=material,steel=steel,
                station_point_id=int(critical),kind=int(kind),revision=int(revision),prior_new_accepts=int(count),elapsed=sec))
        for name in ('GuidedSummary.txt','GuidedError.txt','Guided.log'):
            if (path/name).exists():
                record[name]=(path/name).read_text('utf-8-sig' if name.endswith('.txt') else 'cp1251',errors='replace')
    np.savez_compressed(lab/'NativeEvidence.npz',**data)
    report['numpy_sha256']=sha(lab/'NativeEvidence.npz')
    write(lab/'NativeEvidence.json',report)


if __name__=='__main__':
    parser=ArgumentParser()
    parser.add_argument('role',choices=['stage','compile','H23','H23Guide','H17','H30','H29','H40','Cold','audit',
                                        'NMTFull','NMTQFirstPeak','NMTFullConfigured','NMTQFirstPeakConfigured',
                                        'TPositiveConfigured','NMConfigured','MaterialTangent'])
    parser.add_argument('--revision',type=int,default=1)
    args=parser.parse_args()
    lab=scratch/f'NativeGuidedFull1946_20261201_R{args.revision:02}'
    if args.role=='stage':staged(lab)
    elif args.role=='audit':audit(lab)
    else:run(lab,args.role)
