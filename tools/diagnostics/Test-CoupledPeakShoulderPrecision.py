"""Подбирает точность повторной пробы по различимости соседних нагрузок в уже решённом интервале."""
from pathlib import Path
from runpy import run_path
import argparse


here=Path(__file__).resolve().parent
recovery=run_path(str(here/'Test-CoupledHoopRecovery.py'))
driver=recovery['driver']
parent=driver['scratch']/'HoopRecoveryProduct_20261201'
lab=driver['scratch']/'ConcretePeakPrecision_20261201'


def build():
    original=driver['scratch']/'HoopRecoveryPacing_20261201/src/CCoupledDeformationContinuation.cls'
    assert driver['sha'](original)=='27895E18E963740BCBCF11F2597429D613972693AB48D35F48162880764AA447'
    source=original.read_text('utf-8-sig')
    def replace(before,after):
        nonlocal source
        assert source.count(before)==1, before
        source=source.replace(before,after)
    replace('Private mPeakShouldersUnresolved As Boolean', '''Private mPeakShouldersUnresolved As Boolean
Private mShoulderToleranceFactor As Double''')
    start='    mPeakShouldersUnresolved = False: mPeakEndpointBlocked = False'
    replace(start,start+'\n    mShoulderToleranceFactor = 0.1')
    old='precisionRetries = precisionRetries + 1: probeToleranceScale = 0.1 * probeToleranceScale'
    replace(old,'precisionRetries = precisionRetries + 1: probeToleranceScale = mShoulderToleranceFactor * probeToleranceScale')
    anchor='        mPeakShouldersUnresolved = True \' Все четыре пробы'
    replace(anchor,'''        ' Отношение разности нагрузок к сумме неопределённостей задаёт точность следующего решения.
        Dim gapLeft As Double, gapRight As Double, ratio As Double, bestRatio As Double
        For i = 1 To index - 1
            gapLeft = samples(i).Lambda - samples(i - 1).Lambda
            gapRight = samples(i).Lambda - samples(i + 1).Lambda
            If gapLeft > 0# And gapRight > 0# Then
                ratio = 1#
                If samples(i).uncertainty + samples(i - 1).uncertainty > 0# Then ratio = GeomMin(ratio, gapLeft / (samples(i).uncertainty + samples(i - 1).uncertainty))
                If samples(i).uncertainty + samples(i + 1).uncertainty > 0# Then ratio = GeomMin(ratio, gapRight / (samples(i).uncertainty + samples(i + 1).uncertainty))
                bestRatio = GeomMax(bestRatio, ratio)
            End If
        Next i
        If bestRatio > 0# Then mShoulderToleranceFactor = GeomMin(0.1, GeomMax(0.0001, 0.25 * bestRatio))
'''+anchor)
    anchor='    mMeta.SetResult rsNumericalFailure, rcNumericalFailure, rkCapacity, comment, _'
    replace(anchor,'''    If mMaterialProximityReached And mMaterialEventPoint > 0 And Not verifiedPeak And mUnverifiedDips > 0 Then _
        comment = stopCause & " после спада. Предел деформации локализован, максимум нагрузки не подтверждён."
'''+anchor)
    before='    mMaterialEventDetails = mMaterialEventDetails & " | Решение материального интервала:'
    replace(before,'    reason = CoupledPhysicalLimitText(reason, eventState.criticalKind)\n'+before)
    replace('    reason = CoupledPhysicalLimitText(reason, eventState.criticalKind)\n    If eventState.NumericallyLocalized And Len(reason)', '    If eventState.NumericallyLocalized And Len(reason)')
    recovery['build_controller'](lab,parent,source)


def build_replay():
    """Использует предыдущее решение той же цели только как прогноз более точной пробы."""
    original=lab/'src/CCoupledDeformationContinuation.cls'
    source=original.read_text('utf-8-sig')
    def replace(before,after):
        nonlocal source
        assert source.count(before)==1, before
        source=source.replace(before,after)
    replace('        For refinement = 1 To STEP_LIMIT\n            If Not ReplayShoulders', '''        Dim retrySeeds As Collection
        For refinement = 1 To STEP_LIMIT
            If precisionRetries = 0 Then Set retrySeeds = New Collection
            If Not ReplayShoulders''')
    replace('sourceTrace, probeToleranceScale) Then','sourceTrace, probeToleranceScale, retrySeeds) Then')
    replace('        Optional ByVal probeToleranceScale As Double = 1#) As Boolean','''        Optional ByVal probeToleranceScale As Double = 1#, Optional ByVal retrySeeds As Collection = Nothing) As Boolean''')
    replace('    samples(0) = left: previousLambda = left.Lambda','''    Dim hasSeeds As Boolean, nextSeeds As New Collection, seedInfo As Variant, corrected() As Double, oldField() As Double
    Dim oldStep As Double, retryOk As Boolean, previousField() As Double, immutableSeed As Variant
    If Not retrySeeds Is Nothing Then hasSeeds = (retrySeeds.Count = 2 * divisions)
    samples(0) = left: previousLambda = left.Lambda''')
    anchor='            If Not ProbeShoulderWithPrediction(history, left, middle, right, point, previousLambda, keepRight, probeToleranceScale) Then Exit Function'
    replace(anchor,'''            retryOk = False
            If hasSeeds Then
                seedInfo = retrySeeds(index + 1)
                If seedInfo(0) <> point.coordinate Then Err.Raise 5, , "Изменилась координата повторной пробы плеча."
                immutableSeed = seedInfo(2): oldField = immutableSeed: previousField = history(left.historyIndex)
                If index > 0 Then previousField = refined(index)
                oldStep = mSolver.SpatialFieldDistance(previousField, oldField)
                retryOk = probe(point, CDbl(seedInfo(1)), keepYieldControl:=keepRight, initialField:=immutableSeed, _
                        allowHybridRecovery:=mSolver.SupportsHybridRecovery, acceptedLambda:=previousLambda, equilibriumScale:=probeToleranceScale)
                If retryOk Then
                    mSolver.copyTrial corrected, resultants
                    retryOk = (oldStep > 0# And mSolver.SpatialFieldDistance(corrected, oldField) <= 0.25 * oldStep)
                End If
                If Not retryOk Then mSolver.DiscardStep: point.coordinate = CDbl(seedInfo(0))
            End If
            If Not retryOk Then
    '''+anchor+'''
            End If''')
    anchor='                refined.Add field: integrated.Add resultants'
    replace(anchor,anchor+'''
                If Not retrySeeds Is Nothing Then nextSeeds.Add Array(start + (finish - start) * i / divisions, point.Lambda, field)''')
    anchor='    If peakIndex = 0 Then\n        \' Отношение разности нагрузок'
    replace(anchor,'''    If peakIndex = 0 Then
        If Not retrySeeds Is Nothing Then
            Do While retrySeeds.Count > 0: retrySeeds.Remove retrySeeds.Count: Loop
            For Each seedInfo In nextSeeds: retrySeeds.Add seedInfo: Next seedInfo
        End If
        ' Отношение разности нагрузок''')
    recovery['build_controller'](lab.with_name('ConcretePeakReplay_20261201'),lab,source)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--replay',action='store_true')
    if parser.parse_args().replay:
        build_replay()
    else:
        build()
