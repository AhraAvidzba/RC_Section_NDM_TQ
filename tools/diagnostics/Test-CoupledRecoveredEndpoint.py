"""Собирает контроллер локализации материала после повторного роста нагрузки с проверкой промежуточных вершин."""
from pathlib import Path
from runpy import run_path


here = Path(__file__).resolve().parent
builder = run_path(str(here/'Test-CoupledHoopRecovery.py'))
parent = builder['driver']['scratch']/'ConcretePeakReplay_20261201'
lab = parent.with_name('RecoveredMaterialEndpointField_20261201')


def build():
    source = (parent/'src/CCoupledDeformationContinuation.cls').read_text('utf-8-sig')
    anchor = '                        FollowVerifiedSpatialTail = CompleteVerifiedPeak(fields, fields.Count, upper)'
    assert source.count(anchor)==1
    source = source.replace(anchor, '''                        If recoveredAbovePeak And lowLambda >= mBestLambda And lowLambda >= fb And _
                                (mDesignHistoryIndex > 0 Or Abs(lowLambda - 1#) > tolerance) Then
                            If ConfirmRecoveredMaterial(fields, trace, fields.Count, fixedRow, fixedCoordinate + lowStep, lowField, lowLambda, lowUncertainty, lowPoint, lowKind, lowStation) Then
                                FollowVerifiedSpatialTail = True
                                Exit Function
                            End If
                        End If
'''+anchor)
    anchor = '                If nearLimit And recoveredAbovePeak And Not higherDecline And lambda >= mBestLambda And lambda >= fb Then'
    assert source.count(anchor)==1
    source = source.replace(anchor, '''                If nearLimit And recoveredAbovePeak And higherDecline And lambda >= mBestLambda And lambda >= fb Then
                    If mDesignHistoryIndex > 0 Or Abs(lambda - 1#) > estimate Then
                        If ConfirmRecoveredMaterial(fields, trace, fields.Count - 1, row, target, x, lambda, estimate, critical, kind, station) Then
                            FollowVerifiedSpatialTail = True
                            Exit Function
                        End If
                    End If
                End If
'''+anchor)
    source += '''
' Восстанавливает поздние развороты от их исходных историй и уточняет максимальную нагрузку каждого
' на двух разбиениях. Материальная граница может определять несущую при повторном росте выше этих вершин.
Private Function ConfirmRecoveredMaterial(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal prefix As Long, ByRef row() As Double, ByVal target As Double, ByRef seed() As Double, _
        ByVal factor As Double, ByVal uncertainty As Double, ByVal point As Long, ByVal kind As Long, ByVal station As Long) As Boolean
    Dim lower As Double: lower = factor - uncertainty
    If lower <= mVerifiedPeak.Lambda + mVerifiedPeakAccuracy Then Exit Function
    Dim i As Long, a As Double, b As Double, c As Double, fraction As Double
    Dim coarse As Double, fine As Double, errorCoarse As Double, errorFine As Double, bound As Double, turns As Long
    For i = mVerifiedPeak.historyIndex + 1 To prefix - 1
        trace.ReadPoint i - 1, fraction, a: trace.ReadPoint i, fraction, b: trace.ReadPoint i + 1, fraction, c
        If b >= a And b > c Then
            If Not RefinedTurnMaximum(fields, trace, i, 1, coarse, errorCoarse) Then GoTo Restore
            If Not RefinedTurnMaximum(fields, trace, i, 2, fine, errorFine) Then GoTo Restore
            bound = GeomMax(coarse + errorCoarse, fine + errorFine) + Abs(fine - coarse)
            mPeakVerificationDetails = mPeakVerificationDetails & " | Повторный максимум H=" & i & ": " & coarse & " / " & fine & ", верхняя численная оценка " & bound
            If bound >= lower Or Abs(fine - coarse) > mSearchAccuracy.PeakTolerance(fine) Then GoTo Restore
            turns = turns + 1
        End If
    Next i
    If mProbeCount >= mProbeBudget Or mSolver.WallTimeExpired Then GoTo Restore
    If Not mSolver.ReplayAcceptedFields(fields, prefix) Then GoTo Restore
    Dim guess As Variant, solvedFactor As Double, resultants() As Double, actual() As Double, control() As Double
    control = row
    If UBound(control) > UBound(seed) Then GoTo Restore
    ReDim Preserve control(1 To UBound(seed))
    guess = seed: mProbeCount = mProbeCount + 1
    If Not mSolver.TryDeformationStep(mOffset, mDirection, control, target, factor, solvedFactor, _
            0.0000000001, 0.0000000001, 8, initialField:=guess) Then GoTo Restore
    If Not mSolver.SpatialPeakStrictState(mOffset, mDirection, solvedFactor, control, target) Then GoTo Restore
    Dim material As Double, steel As Double, critical As Long, mode As Long, prior() As Double
    mSolver.TestSpatialMaterialUtilization material, steel, critical, mode
    If critical <> point Or mode <> kind Or mSolver.GuidedMaterialStation <> station Then GoTo Restore
    If Not mSearchAccuracy.IsMaterialStrainLocalized(GeomMax(material, steel)) Then GoTo Restore
    If Abs(solvedFactor - factor) > uncertainty Or solvedFactor < mBestLambda - uncertainty Then GoTo Restore
    mSolver.copyTrial actual, resultants: prior = fields(prefix)
    If mSolver.SpatialFieldDistance(actual, seed) > 0.01 * mSolver.SpatialFieldDistance(seed, prior) Then GoTo Restore
    Set mLimitFields = New Collection
    For i = 1 To prefix: mLimitFields.Add fields(i): Next i
    mSolver.AcceptStep: mLimitFields.Add actual
    Set mLimitTrace = trace.CopyPrefix(prefix): mLimitTrace.Add 1#, solvedFactor
    mLimitResultants = resultants
    mMaterialLow = solvedFactor: mMaterialHigh = solvedFactor: mMaterialPoint = point: mMaterialKind = kind
    mMaterialEventPoint = point: mMaterialEventKind = kind: mMaterialProximityReached = True
    mMaterialEventDetails = CoupledPhysicalLimitText(mSolver.GuidedMaterialLabel(point, mMaterialKind) & ", точка " & point & ", станция " & station & ", использование " & GeomMax(material, steel) & ", проверено промежуточных максимумов " & turns, mMaterialKind)
    mMeta.SetResult rsSuccess, rcCheckPassed, rkCapacity, mMaterialEventDetails, details()
    ConfirmRecoveredMaterial = True
    Exit Function
Restore:
    mSolver.DiscardStep
    If Not mSolver.ReplayAcceptedFields(fields, fields.Count) Then Err.Raise 5, "ConfirmRecoveredMaterial", "Не восстановлена исходная ветвь после проверки повторного максимума."
End Function

' Проводит обе стороны одного разворота в монотонной проекции на секущую между крайними полями.
Private Function RefinedTurnMaximum(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal center As Long, _
        ByVal divisions As Long, ByRef maximum As Double, ByRef uncertainty As Double) As Boolean
    If Not mSolver.ReplayAcceptedFields(fields, center - 1) Then Exit Function
    Dim left() As Double, right() As Double, move() As Double, row() As Double, last() As Double
    Dim i As Long, side As Long, substep As Long, coordinate As Double, length As Double, stepSize As Double
    left = fields(center - 1): right = fields(center + 1): move = right
    For i = 1 To UBound(move): move(i) = right(i) - left(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(left, right, move, row, coordinate, length) Then Exit Function
    Dim fraction As Double, start As Double, finish As Double, factor As Double, target As Double
    Dim prediction() As Double, solved() As Double, resultants() As Double, seed As Variant, loadError As Double
    last = left: trace.ReadPoint center - 1, fraction, maximum: uncertainty = 0#
    For side = center To center + 1
        left = fields(side - 1): right = fields(side)
        trace.ReadPoint side - 1, fraction, start: trace.ReadPoint side, fraction, finish
        stepSize = 0#
        For i = 1 To UBound(row): stepSize = stepSize + row(i) * (right(i) - left(i)): Next i
        stepSize = stepSize / divisions
        If stepSize <= 0# Then Exit Function
        For substep = 1 To divisions
            If mProbeCount >= mProbeBudget Or mSolver.WallTimeExpired Then Exit Function
            fraction = substep / divisions: prediction = left: target = 0#
            For i = 1 To UBound(prediction): prediction(i) = left(i) + fraction * (right(i) - left(i)): Next i
            For i = 1 To UBound(row): target = target + row(i) * prediction(i): Next i
            seed = prediction: mProbeCount = mProbeCount + 1
            If Not mSolver.TryDeformationStep(mOffset, mDirection, row, target, start + fraction * (finish - start), factor, _
                    0.0000000001, 0.0000000001, 12, initialField:=seed) Then Exit Function
            If factor <= 0# Or Not mSolver.SpatialPeakStrictState(mOffset, mDirection, factor, row, target) Then Exit Function
            If Not mSolver.TrialLambdaUncertainty(0.000001, 0#, loadError) Then Exit Function
            mSolver.copyTrial solved, resultants
            If mSolver.SpatialFieldDistance(solved, prediction) > stepSize Or mSolver.SpatialFieldDistance(solved, last) > 3# * stepSize Then Exit Function
            maximum = GeomMax(maximum, factor): uncertainty = GeomMax(uncertainty, loadError)
            mSolver.AcceptStep: last = solved
        Next substep
    Next side
    RefinedTurnMaximum = True
End Function
'''
    builder['build_controller'](lab, parent, source)


if __name__ == '__main__':
    build()
