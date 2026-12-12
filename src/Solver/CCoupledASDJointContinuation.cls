VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDJointContinuation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Совместное продолжение после проверенного спада ASD
' ==========================================================================
' Продолжает одну принятую историю в координатах поля и множителя нагрузки.
' Сохраняет равновесия и локализует первое достигнутое ограничение материала.
' Решение о публикации максимума принадлежит расчёту несущей способности.

Private Const MAX_STEPS As Long = 600
Private Const LOCAL_RETRIES As Long = 6
Private Const RESTORATION_RETRIES As Long = 4
Private Const HISTORY_SPAN As Long = 3
Private Const PREDICTOR_FRACTION As Double = 0.0001
Private Const PHYSICAL_ACCURACY_SCALE As Double = 0.05

Private mSolver As CCoupledNewtonSolver, mPath As CCoupledLoadTrace
Private mPolicy As CCoupledSearchAccuracy, mFields As Collection
Private mBase() As Double, mDirection() As Double
Private mAbsolute As Double, mRelative As Double, mMaximum As Double
Private mLastLambda As Double, mLargestLambda As Double, mUse As Double, mEndUncertainty As Double
Private mPoint As Long, mStation As Long, mKind As ECoupledPhysicalLimitKind
Private mReachedMaterial As Boolean, mReturnedToZero As Boolean, mHigherShoulder As Boolean

' Принимает ровно допустимые решённые поля, добавляя их к проверенной истории спада.
Friend Sub Follow(ByVal solver As CCoupledNewtonSolver, ByVal path As CLoadPathVector, ByVal fields As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal policy As CCoupledSearchAccuracy, ByVal elasticWeight As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maximumLambda As Double, ByVal firstPeakUpper As Double)
    If fields Is Nothing Or trace Is Nothing Then Exit Sub
    If fields.Count < 6 Or fields.Count <> trace.Count Or elasticWeight <= 0# Then Exit Sub
    Set mSolver = solver: Set mFields = fields: Set mPath = trace: Set mPolicy = policy
    mAbsolute = absoluteTolerance: mRelative = relativeTolerance: mMaximum = maximumLambda
    path.Components mBase, mDirection
    Dim fraction As Double, factor As Double, i As Long
    For i = 1 To trace.Count
        trace.ReadPoint i, fraction, factor
        If fraction = 1# Then mLargestLambda = GeomMax(mLargestLambda, factor)
    Next i
    If fraction <> 1# Then Exit Sub
    mLastLambda = factor: mUse = solver.GoverningMaterialUse(True)
    Dim preceding() As Double, oldLoad As Double, previousLoad As Double, width As Long, startField() As Double
    startField = fields(1): width = UBound(startField)
    Dim weight As Double, standard As Double, stepLength As Double
    standard = RecentArcLength(weight): stepLength = standard
    If stepLength <= 0# Then Exit Sub
    Dim attempt As Long, stepIndex As Long, anchor() As Double, guide() As Double, candidate() As Double
    Dim guess As Double, guideLoad As Double, loadProjection As Double, target As Double
    Dim plane() As Double, spare() As Double, seed() As Double, forces() As Double, estimatedCenter As Double
    Dim used As Double, steel As Double, ratio As Double, distance As Double, combined As Double
    Dim spacing As Double, advance As Double, cosAngle As Double, best() As Double, bestLength As Double
    Dim bestFactor As Double, solved As Boolean, accepted As Boolean, forward As Boolean, ready As Boolean
    Dim probes As Long, correction As Double, regularSteps As Long, lowestFactor As Double
    Dim physicalCollapse As Boolean, physicalCorrection As Double, physicalGrowth As Long, largerStep As Boolean
    Dim recoveryStage As Long, restoring As Boolean, passes As Long, directionChange As Double
    Dim point As Long, station As Long, kind As ECoupledPhysicalLimitKind, planeReady As Boolean
    On Error GoTo Interrupted
    For stepIndex = 1 To MAX_STEPS
        If solver.WallTimeExpired Then Exit For
RestartStep:
        If stepLength <= 0# Or solver.WallTimeExpired Then Exit For
        anchor = fields(fields.Count): oldLoad = mLastLambda
        preceding = fields(fields.Count - HISTORY_SPAN)
        trace.ReadPoint trace.Count - HISTORY_SPAN, fraction, previousLoad
        guideLoad = oldLoad + oldLoad - previousLoad
        restoring = (recoveryStage = 1 Or recoveryStage = 2)
        ready = False
        If Not restoring Then
            If weight > 0# Then
                If Not solver.PrepareJointMaterialMetric(anchor, preceding, stepLength) Then Exit For
            End If
            ready = solver.PredictJointArcPlane(mBase, mDirection, preceding, anchor, oldLoad, stepLength, _
                PREDICTOR_FRACTION, guide, guideLoad, spare, estimatedCenter, passes, directionChange, _
                loadWeight:=weight, previousFactor:=previousLoad)
        End If
        If Not ready And weight = 0# Then ready = solver.TryPredictSpatialContinuation(mBase, mDirection, preceding, anchor, _
            oldLoad, stepLength, guide, guideLoad, spare, estimatedCenter, atAccepted:=True, orientSteel:=True)
        If Not ready Then
            guide = anchor: guideLoad = oldLoad + oldLoad - previousLoad
            For i = 1 To width: guide(i) = 2# * anchor(i) - preceding(i): Next i
        End If
        bestLength = 0#: accepted = False
        For attempt = 0 To LOCAL_RETRIES
            If restoring And attempt >= RESTORATION_RETRIES Then Exit For
            If attempt = LOCAL_RETRIES Then
                If bestLength = 0# Then Exit For
                guide = best: guideLoad = bestFactor
                stepLength = GeomMin(standard, 0.5 * bestLength)
            End If
            guess = oldLoad
            planeReady = ArcPlane(anchor, guide, oldLoad, guideLoad, weight, stepLength, plane, loadProjection, _
                target, seed, guess, restoring)
            If Not planeReady And (weight <= 0# Or guess >= 0# Or guideLoad >= oldLoad) Then Exit For
            factor = -1#: ratio = -1#: combined = -1#: advance = -1#: cosAngle = -1#: probes = 0
            solved = CorrectTrial(anchor, guide, oldLoad, guideLoad, weight, stepLength, plane, target, loadProjection, _
                seed, guess, planeReady, attempt, recoveryStage, factor, probes)
            If solved Then
                solver.CopyTrial candidate, forces
                ratio = solver.CandidateEquilibriumUse(mAbsolute, mRelative)
                used = solver.GoverningMaterialUse(False, point, kind, steel, station)
                distance = solver.SpatialFieldDistance(anchor, candidate)
                If restoring Then
                    combined = Sqr(distance * distance + (weight * (factor - oldLoad)) ^ 2)
                ElseIf weight > 0# Then
                    combined = Sqr(solver.JointMaterialDistance(anchor, candidate) ^ 2 + (weight * (factor - oldLoad)) ^ 2)
                Else
                    combined = distance
                End If
                forward = solver.SpatialIncrementAdvances(preceding, anchor, candidate, advance, spacing)
                If distance > 0# Then cosAngle = advance / distance
                If weight > 0# And forward And Not restoring Then forward = solver.JointMaterialAdvances(preceding, anchor, candidate, _
                    previousLoad, oldLoad, factor, weight)
                If ratio <= 1# And used <= 1# And steel <= 1# And factor >= 0# And factor <= mMaximum And forward Then
                    accepted = (combined <= 3# * stepLength)
                    If Not accepted And ratio <= 0.1 And (bestLength = 0# Or combined < bestLength) Then
                        best = candidate: bestLength = combined: bestFactor = factor
                    End If
                End If
            End If
            If accepted Then
                mReachedMaterial = CheckMaterialEnd(oldLoad, factor, used)
                solver.AcceptStep: fields.Add candidate: trace.Add 1#, factor
                mLargestLambda = GeomMax(mLargestLambda, factor)
                mLastLambda = factor: mUse = used: mPoint = point: mKind = kind: mStation = station
                If Not mReachedMaterial And factor > firstPeakUpper And factor > oldLoad Then
                    mHigherShoulder = True
                    Exit Sub
                End If
                If restoring Then
                    recoveryStage = recoveryStage + 1
                    standard = RecentArcLength(weight): stepLength = standard: regularSteps = 0
                ElseIf weight = 0# Then
                    If physicalCollapse Then
                        weight = elasticWeight
                        standard = RecentArcLength(weight): stepLength = standard
                    ElseIf attempt >= 2 Then
                        physicalCollapse = True: stepLength = 0.25 * stepLength
                    Else
                        physicalCorrection = solver.SpatialFieldDistance(seed, candidate) / stepLength
                        If attempt = 0 And physicalCorrection <= 0.30 And combined <= 1.5 * stepLength And ratio <= 0.05 Then
                            physicalGrowth = physicalGrowth + 1
                            If physicalGrowth >= 2 Then stepLength = 1.35 * stepLength: physicalGrowth = 0
                        Else
                            physicalGrowth = 0
                        End If
                    End If
                Else
                    correction = Sqr(solver.JointMaterialDistance(seed, candidate) ^ 2 + (weight * (factor - guess)) ^ 2)
                    If lowestFactor <= 0# Or factor < lowestFactor Then lowestFactor = factor
                    largerStep = False
                    If lowestFactor > 0# Then largerStep = factor - lowestFactor >= policy.MaterialTolerance(lowestFactor, lowestFactor)
                    GrowJointStep largerStep, attempt, probes, ratio, combined, cosAngle, correction, stepLength, regularSteps
                End If
                Exit For
            End If
            solver.DiscardStep
            stepLength = 0.5 * stepLength
        Next attempt
        If Not accepted Then
            If weight > 0# And recoveryStage = 0 And Not solver.WallTimeExpired Then
                recoveryStage = 1: solver.UseJointSpectralTangent
                standard = RecentArcLength(weight): stepLength = standard
                GoTo RestartStep
            End If
            If weight = 0# Then
                weight = elasticWeight
                standard = RecentArcLength(weight): stepLength = standard
                GoTo RestartStep
            End If
            Exit For
        End If
        If mReachedMaterial Then Exit For
        If factor = 0# Then mReturnedToZero = True: Exit For
    Next stepIndex
    Exit Sub
Interrupted:
    Dim number As Long, origin As String, description As String
    number = Err.Number: origin = Err.Source: description = Err.Description
    solver.DiscardStep
    If number <> vbObjectError + 1874 Or origin <> "CCoupledWallBudget" Then Err.Raise number, origin, description
End Sub

' Возвращает конечное состояние и данные для проверки максимума всей ветви.
Friend Function ReadEnd(ByRef largestLambda As Double, ByRef lastLambda As Double, ByRef utilization As Double, _
        ByRef uncertainty As Double, ByRef point As Long, ByRef kind As ECoupledPhysicalLimitKind, _
        ByRef station As Long, ByRef returnedToZero As Boolean) As Boolean
    largestLambda = mLargestLambda: lastLambda = mLastLambda: utilization = mUse: uncertainty = mEndUncertainty
    point = mPoint: kind = mKind: station = mStation: returnedToZero = mReturnedToZero
    ReadEnd = mReachedMaterial
End Function

' Показывает, что принято равновесие на восходящем участке выше проверенной верхней оценки первого пика.
Friend Property Get ReachedHigherShoulder() As Boolean
    ReachedHigherShoulder = mHigherShoulder
End Property

' Строит совместную плоскость по ориентации поля и масштабированному приращению нагрузки.
Private Function ArcPlane(ByRef anchor() As Double, ByRef guide() As Double, ByVal anchorFactor As Double, _
        ByVal guideFactor As Double, ByVal weight As Double, ByVal stepLength As Double, ByRef row() As Double, _
        ByRef loadProjection As Double, ByRef target As Double, ByRef seed() As Double, ByRef guess As Double, _
        ByVal physicalOnly As Boolean) As Boolean
    Dim movement() As Double, index As Long, center As Double, fieldLength As Double, total As Double, share As Double
    Dim lambdaMove As Double: lambdaMove = guideFactor - anchorFactor
    ReDim movement(1 To UBound(anchor))
    For index = 1 To UBound(anchor): movement(index) = guide(index) - anchor(index): Next index
    If weight > 0# And Not physicalOnly Then
        If Not mSolver.JointMaterialDirection(anchor, guide, movement, row, center, fieldLength) Then Exit Function
    Else
        If Not mSolver.SelectSpatialDirectionControl(anchor, guide, movement, row, center, fieldLength) Then Exit Function
    End If
    total = Sqr(fieldLength * fieldLength + (weight * lambdaMove) ^ 2)
    share = fieldLength / total
    For index = 1 To UBound(anchor): row(index) = row(index) * share: Next index
    loadProjection = weight * weight * lambdaMove / total
    target = (center - fieldLength) * share + loadProjection * anchorFactor + stepLength ' Отсчёт center находится в точке guide.
    share = stepLength / total
    seed = anchor
    For index = 1 To UBound(anchor): seed(index) = seed(index) + share * movement(index): Next index
    guess = anchorFactor + share * lambdaMove
    ArcPlane = (guess >= 0#)
End Function

' Выбирает корректор текущей фазы. Нулевая переменная часть требует собственной силовой пробы.
Private Function CorrectTrial(ByRef anchor() As Double, ByRef guide() As Double, ByVal oldLoad As Double, _
        ByVal guideLoad As Double, ByVal weight As Double, ByVal stepLength As Double, ByRef plane() As Double, _
        ByVal target As Double, ByVal loadProjection As Double, ByRef seed() As Double, ByVal guess As Double, _
        ByVal planeReady As Boolean, ByVal attempt As Long, ByVal recoveryStage As Long, ByRef factor As Double, _
        ByRef probes As Long) As Boolean
    If Not planeReady Then
        CorrectTrial = mSolver.TryFixedOffsetBoundary(mBase, anchor, guide, oldLoad / (oldLoad - guideLoad), _
            3# * stepLength, mAbsolute, mRelative, 30)
        If CorrectTrial Then factor = 0#
        Exit Function
    End If
    If weight > 0# Then
        Dim corrector As ECoupledJointCorrector
        corrector = cjcPowell
        If recoveryStage = 1 Then corrector = cjcGradientHomotopy
        If recoveryStage = 2 Then corrector = cjcGradientMinimax
        CorrectTrial = mSolver.TryJointArcCorrection(mBase, mDirection, plane, target, loadProjection, seed, guess, _
            oldLoad, stepLength, weight, mAbsolute, mRelative, corrector, factor, probes)
        Exit Function
    End If
    Dim trial As Variant: trial = seed
    Dim strictAbsolute As Double, strictRelative As Double
    strictAbsolute = PHYSICAL_ACCURACY_SCALE * mAbsolute: strictRelative = PHYSICAL_ACCURACY_SCALE * mRelative
    CorrectTrial = mSolver.TryDeformationStep(mBase, mDirection, plane, target, guess, factor, strictAbsolute, strictRelative, 35, _
        initialField:=trial, loadProjection:=loadProjection, allowHybridRecovery:=(attempt = 0), _
        conditionHybridRecovery:=(attempt = 0), assembledPowell:=(attempt = 0))
    If CorrectTrial Then Exit Function
    mSolver.DiscardStep
    CorrectTrial = mSolver.TryGuidedEquilibrium(mBase, mDirection, plane, target, guess, factor, seed, stepLength, _
        strictAbsolute, strictRelative, 25, fullSectionCorrection:=True, scaledTrustRegion:=True, loadProjection:=loadProjection)
    If CorrectTrial Or attempt <> 0 Then Exit Function
    mSolver.DiscardStep
    CorrectTrial = FollowTrialPlane(plane, target, anchor, oldLoad, seed, guess, stepLength, factor, strictAbsolute, strictRelative)
End Function

' Продвигает цель корректора при неизменной предыстории; промежуточные решения не принимаются в материал.
Private Function FollowTrialPlane(ByRef row() As Double, ByVal target As Double, ByRef anchor() As Double, _
        ByVal lambda As Double, ByRef seed() As Double, ByVal guess As Double, ByVal width As Double, _
        ByRef reached As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double) As Boolean
    Dim center As Double, i As Long, fraction As Double, increment As Double, trialAt As Double
    For i = 1 To UBound(row): center = center + row(i) * anchor(i): Next i
    Dim previous() As Double, candidate() As Double, forces() As Double, forecast() As Double, entry As Variant
    Dim earlier As Double, currentLoad As Double, proposed As Double, solved As Boolean
    Dim previousFraction As Double, multiplier As Double, geometry As Double, tries As Long
    candidate = anchor: currentLoad = lambda: increment = 0.25: reached = -1#
    For tries = 1 To 4
        trialAt = GeomMin(1#, fraction + increment)
        forecast = candidate
        If fraction = 0# Then
            For i = 1 To UBound(seed): forecast(i) = anchor(i) + trialAt * (seed(i) - anchor(i)): Next i
            proposed = lambda + trialAt * (guess - lambda)
        Else
            multiplier = (trialAt - fraction) / (fraction - previousFraction)
            For i = 1 To UBound(seed): forecast(i) = candidate(i) + multiplier * (candidate(i) - previous(i)): Next i
            proposed = currentLoad + multiplier * (currentLoad - earlier)
        End If
        geometry = center + trialAt * (target - center)
        entry = forecast
        solved = mSolver.TryDeformationStep(mBase, mDirection, row, geometry, proposed, reached, _
            absoluteTolerance, relativeTolerance, 15, initialField:=entry)
        If Not solved Then
            mSolver.DiscardStep
            solved = mSolver.TryGuidedEquilibrium(mBase, mDirection, row, geometry, proposed, reached, forecast, width, _
                absoluteTolerance, relativeTolerance, 15, fullSectionCorrection:=True, scaledTrustRegion:=True)
        End If
        If solved Then
            previous = candidate: earlier = currentLoad: previousFraction = fraction
            mSolver.CopyTrial candidate, forces
            currentLoad = reached: fraction = trialAt
            If fraction = 1# Then FollowTrialPlane = True: Exit Function
            increment = GeomMin(0.35, 1.4 * increment)
        Else
            increment = 0.5 * increment
        End If
        mSolver.DiscardStep
        If increment < 0.001 Then Exit For
    Next tries
    reached = -1#
End Function

' Привязывает радиус новой фазы к пяти принятым приращениям физического поля и нагрузки.
Private Function RecentArcLength(ByVal weight As Double) As Double
    Dim first As Long: first = mFields.Count - 6
    Dim history() As Double, prior() As Double, radii(1 To 5) As Double
    Dim oldLoad As Double, currentLoad As Double, size As Double, temp As Double, fraction As Double, k As Long, j As Long
    For k = 1 To 5
        history = mFields(first + k): prior = mFields(first + k + 1)
        mPath.ReadPoint first + k, fraction, oldLoad
        mPath.ReadPoint first + k + 1, fraction, currentLoad
        size = mSolver.SpatialFieldDistance(history, prior)
        radii(k) = Sqr(size * size + (weight * (currentLoad - oldLoad)) ^ 2)
    Next k
    For k = 1 To 4
        For j = k + 1 To 5
            If radii(k) > radii(j) Then temp = radii(k): radii(k) = radii(j): radii(j) = temp
        Next j
    Next k
    RecentArcLength = radii(3)
End Function

' Подтверждает близость допустимого поля к материальной границе с оценкой неопределённости нагрузки.
Private Function CheckMaterialEnd(ByVal oldLoad As Double, ByVal factor As Double, ByVal used As Double) As Boolean
    mEndUncertainty = 0#
    If factor <= 0# Or Not mPolicy.IsMaterialStrainLocalized(used) Then Exit Function
    Dim before As Double: before = mSolver.GoverningMaterialUse(True)
    If used <= before Then Exit Function
    Dim uncertainty As Double, remainder As Double
    If Not mSolver.TrialLambdaUncertainty(mAbsolute, 0#, uncertainty, componentwise:=True) Then Exit Function
    remainder = (1# - used) * Abs(factor - oldLoad) / (used - before)
    mEndUncertainty = uncertainty + remainder
    CheckMaterialEnd = (mEndUncertainty <= mPolicy.MaterialTolerance(factor, factor))
End Function

' Увеличивает шаг по фактической поправке, сохраняя особый контроль при возвращении роста нагрузки.
Private Sub GrowJointStep(ByVal recovered As Boolean, ByVal attempt As Long, ByVal probes As Long, ByVal ratio As Double, _
        ByVal combined As Double, ByVal cosAngle As Double, ByVal correction As Double, ByRef stepLength As Double, _
        ByRef regularSteps As Long)
    If recovered Then
        Dim correctionRatio As Double: correctionRatio = correction / stepLength
        If attempt = 0 And ratio <= 0.05 And combined <= 1.5 * stepLength And cosAngle >= 0.95 And correctionRatio <= 0.25 Then
            regularSteps = regularSteps + 1
            If regularSteps >= 2 Then
                stepLength = GeomMin(1.3, Sqr(0.35 / GeomMax(correctionRatio, 0.000001))) * stepLength
                regularSteps = 0
            End If
        Else
            regularSteps = 0
        End If
    ElseIf attempt = 0 And probes <= 14 And combined <= 1.5 * stepLength And correction <= 0.1 * stepLength Then
        regularSteps = regularSteps + 1
        If regularSteps >= 3 Then stepLength = 1.25 * stepLength: regularSteps = 0
    Else
        regularSteps = 0
    End If
End Sub
