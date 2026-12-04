VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDGuidedContinuation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Продолжение после разрыва равновесной ветви. Две независимые истории относятся к одному сечению и пути.
Private Const GUIDE_PARTS As Long = 4
Private Const MAX_GUIDE_STEPS As Long = 125
Private Const MAX_TAIL_STEPS As Long = 125
Private mAccuracy As CCoupledSearchAccuracy, mBudget As CCoupledWallBudget
Private mAbsolute As Double, mRelative As Double, mIterations As Long, mMaxLambda As Double, mBandFloor As Double
Private mFields As Collection, mTrace As CCoupledLoadTrace, mLoad() As Double
Private mLimitLambda As Double, mPeak As Double, mUse As Double, mLimitPoint As Long, mLimitSide As Long
Private mUncertainty As Double, mRemainder As Double, mDesign As Boolean
Private mOffset() As Double, mDirection() As Double

' Принимает исторические поля только до первого достигнутого максимума и заново проверяет их на обоих экземплярах.
Friend Sub Follow(ByVal path As CLoadPathVector, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal guide As CCoupledNewtonSolver, ByVal ordinary As CCoupledNewtonSolver, ByVal policy As CCoupledSearchAccuracy, _
        ByVal budget As CCoupledWallBudget, ByVal maximum As Double, ByVal iterations As Long, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double)
    Set mAccuracy = policy: Set mBudget = budget: Set mFields = New Collection: Set mTrace = New CCoupledLoadTrace
    If fields Is Nothing Or trace Is Nothing Then Exit Sub
    If fields.Count <> trace.Count Or budget.IsExpired Then Exit Sub
    path.Components mOffset, mDirection
    mAbsolute = absoluteTolerance: mRelative = relativeTolerance: mIterations = iterations: mMaxLambda = maximum
    mBandFloor = 1# - policy.MaterialStrainRelativeTolerance
    Dim prefix As Long, i As Long, fraction As Double, factor As Double, anchor As Double, minimum As Double
    For i = 1 To trace.Count
        trace.ReadPoint i, fraction, factor
        If fraction = 1# Then
            If factor > anchor Then anchor = factor: prefix = i: minimum = factor
            minimum = GeomMin(minimum, factor)
        End If
    Next i
    If prefix < 5 Then Exit Sub
    If anchor - minimum <= policy.PeakTolerance(anchor) Then Exit Sub
    Dim arc As CCoupledASDMaterialArc, current() As Double, previous() As Double, before As Double
    Dim measures(1 To 4) As Double, unused() As Double, seed() As Double, actual() As Double
    Dim moves As New Collection
    Set arc = guide.CreateMaterialArc
    For i = 1 To prefix
        trace.ReadPoint i, fraction, factor: seed = fields(i)
        If Not ReplayPoint(guide, seed, fraction, factor) Then Exit Sub
        If i > 1 Then previous = current
        guide.CopyTrial current, actual
        If i > prefix - 4 Then measures(i - prefix + 4) = arc.Measure(current, False, unused)
        guide.AcceptStep
        If i < prefix Then before = factor
    Next i
    BuildGuide guide, arc, mOffset, mDirection, current, previous, factor, before, measures, moves
    If moves.Count = 0 Or budget.IsExpired Then Exit Sub
    Dim older() As Double, oldLoad As Double, lastLoad As Double, currentLoad As Double, priorUse As Double, currentUse As Double
    Dim use As Double, previousFraction As Double
    For i = 1 To prefix
        trace.ReadPoint i, fraction, factor: seed = fields(i)
        If i > 1 And fraction = 1# And previousFraction = 1# And currentLoad < 1# And factor > 1# And Not mDesign Then _
            CheckDesignLoad ordinary, current, seed, currentLoad, factor
        If Not ReplayPoint(ordinary, seed, fraction, factor) Then Exit Sub
        ordinary.CopyTrial seed, actual
        use = ordinary.GoverningMaterialUse(False)
        If fraction = 1# And factor = 1# Then mDesign = True
        If i > 1 Then previous = current: lastLoad = currentLoad: priorUse = currentUse
        current = seed: currentLoad = factor: currentUse = use
        AcceptOrdinary ordinary, current, actual, fraction, factor
        previousFraction = fraction
    Next i
    Dim guideField() As Double, guideLoad As Double, item As Variant, part As Long, j As Long
    Dim projection() As Double, increment() As Double, prediction() As Double, coordinate As Double, spacing As Double
    Dim guess As Double, reached As Double, advance As Double, span As Double, solved As Boolean, localized As Boolean
    guideField = current: guideLoad = currentLoad: ReDim increment(1 To UBound(current))
    For Each item In moves
        For j = 1 To UBound(current): increment(j) = item(j): Next j
        For part = 1 To GUIDE_PARTS
            If budget.IsExpired Then Exit Sub
            localized = False
            If currentUse > priorUse And currentUse + (currentUse - priorUse) >= mBandFloor And currentUse < 1# Then _
                localized = LocateCompression(ordinary, mOffset, mDirection, previous, current, lastLoad, currentLoad, priorUse, currentUse, mPeak, reached)
            If Not localized Then
                prediction = current
                For j = 1 To UBound(current): prediction(j) = current(j) + increment(j) / GUIDE_PARTS: Next j
                If Not ordinary.SelectSpatialDirectionControl(current, prediction, increment, projection, coordinate, spacing) Then Exit Sub
                guess = currentLoad + item(0) / GUIDE_PARTS
                For j = 1 To UBound(current): guideField(j) = guideField(j) + increment(j) / GUIDE_PARTS: Next j
                guideLoad = guideLoad + item(0) / GUIDE_PARTS
                solved = ordinary.TryGuidedEquilibrium(mOffset, mDirection, projection, coordinate, guess, reached, prediction, spacing, mAbsolute, mRelative, mIterations)
                If Not solved Then solved = ordinary.TryGuidedEquilibrium(mOffset, mDirection, projection, coordinate, guideLoad, reached, guideField, spacing, mAbsolute, mRelative, mIterations)
                If Not solved Then
                    advance = 0#
                    For j = 1 To UBound(current): advance = advance + projection(j) * (current(j) - previous(j)): Next j
                    If advance <= 0# Then Exit Sub
                    span = spacing / advance
                    For j = 1 To UBound(current): prediction(j) = current(j) + span * (current(j) - previous(j)): Next j
                    guess = currentLoad + span * (currentLoad - lastLoad)
                    solved = ordinary.TryGuidedEquilibrium(mOffset, mDirection, projection, coordinate, guess, reached, prediction, spacing, mAbsolute, mRelative, mIterations)
                End If
                If Not solved Then Exit Sub
            End If
            If Not AdmissibleContinuationTrial(ordinary, reached, use) Then Exit Sub
            older = previous: oldLoad = lastLoad: previous = current: lastLoad = currentLoad: priorUse = currentUse
            ordinary.CopyTrial current, actual: currentLoad = reached: currentUse = use
            AcceptOrdinary ordinary, current, actual, 1#, reached
            If localized Then mLimitLambda = reached: Exit Sub
        Next part
    Next item
    AdvanceOrdinary ordinary, mOffset, mDirection, older, previous, current, oldLoad, lastLoad, currentLoad, priorUse, currentUse, mPeak
End Sub

' Материальная координата сжатия не должна перескакивать предельное состояние другой активной ветви.
Private Function AdmissibleContinuationTrial(ByVal solver As CCoupledNewtonSolver, ByVal factor As Double, ByRef utilization As Double) As Boolean
    Dim point As Long, kind As ECoupledPhysicalLimitKind, steel As Double
    utilization = solver.GoverningMaterialUse(False, point, kind, steel)
    If factor <= 0# Or factor > mMaxLambda Or utilization > 1# Then Exit Function
    If kind <> cplConcreteCompression And mAccuracy.IsMaterialStrainLocalized(utilization) Then Exit Function
    AdmissibleContinuationTrial = True
End Function

' Проверяет пробу lambda = 1 от той же принятой истории без принятия дополнительного материального шага.
Private Sub CheckDesignLoad(ByVal solver As CCoupledNewtonSolver, ByRef previous() As Double, ByRef current() As Double, _
        ByVal first As Double, ByVal last As Double)
    Dim seed() As Double, i As Long, ratio As Double: seed = previous: ratio = (1# - first) / (last - first)
    For i = 1 To UBound(seed): seed(i) = previous(i) + ratio * (current(i) - previous(i)): Next i
    mDesign = ReplayPoint(solver, seed, 1#, 1#)
End Sub

' Восстанавливает пробу по фактическим шести нагрузкам и допускает только равновесное состояние в пределах материалов.
Private Function ReplayPoint(ByVal solver As CCoupledNewtonSolver, ByRef field() As Double, ByVal fraction As Double, ByVal factor As Double) As Boolean
    If mBudget.IsExpired Then Exit Function
    Dim load(1 To 6) As Double, j As Long, seed As Variant
    For j = 1 To 6: load(j) = fraction * mOffset(j) + factor * mDirection(j): Next j
    If Not solver.TryCheckForceField(load, field, mAbsolute, mRelative) Then
        seed = field
        If Not solver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), _
                mAbsolute, mRelative, mIterations, initialField:=seed) Then Exit Function
    End If
    ReplayPoint = (solver.GoverningMaterialUse(False) <= 1#)
End Function

' Добавляет в выходную историю только состояние основного закона после проверки равновесия и материалов.
Private Sub AcceptOrdinary(ByVal solver As CCoupledNewtonSolver, ByRef field() As Double, ByRef actual() As Double, ByVal fraction As Double, ByVal factor As Double)
    mLoad = actual
    solver.AcceptStep: mFields.Add field: mTrace.Add fraction, factor
    If fraction = 1# Then mPeak = GeomMax(mPeak, factor)
End Sub

' Возвращает поля и нагрузки одного физического решения в том же порядке, что и при материальном интегрировании.
Friend Sub CopyAccepted(ByRef fields As Collection, ByRef trace As CCoupledLoadTrace)
    Set fields = mFields: Set trace = mTrace
End Sub

' Возвращает наибольшую проверенную переменную нагрузку после полного приложения постоянных составляющих.
Friend Property Get BestLambda() As Double
    BestLambda = mPeak
End Property

' Возвращает предельную точку с её фактическими усилиями и численной оценкой погрешности нагрузки.
Friend Function CopyLimit(ByRef factor As Double, ByRef actual() As Double, ByRef design As Boolean, ByRef point As Long, ByRef details As String) As Boolean
    If mLimitLambda <= 0# Then Exit Function
    factor = mLimitLambda: actual = mLoad: design = mDesign: point = mLimitPoint
    details = "Продолжение ASD. Точка бетона " & CStr(mLimitPoint) & ", станция " & CStr(mLimitSide) & _
        ", использование сжатия " & Format$(mUse, "0.000000") & ", оценка погрешности множителя " & _
        CStr(mUncertainty + mRemainder) & ", состояний " & CStr(mFields.Count) & "."
    CopyLimit = True
End Function

' Строит численную направляющую на отдельной истории и передаёт только приращения поля.
Private Sub BuildGuide(ByVal solver As CCoupledNewtonSolver, _
        ByVal arc As CCoupledASDMaterialArc, ByRef offset() As Double, ByRef direction() As Double, _
        ByRef current() As Double, ByRef previous() As Double, ByVal factor As Double, ByVal last As Double, _
        ByRef increments() As Double, ByVal moves As Collection)
    Dim nominal As Double, previousStep As Double, stepSize As Double, growth As Double, ratio As Double, i As Long, j As Long
    Dim minimum As Double, maximum As Double, total As Double
    minimum = increments(1): maximum = minimum
    For j = 1 To 4
        minimum = GeomMin(minimum, increments(j)): maximum = GeomMax(maximum, increments(j)): total = total + increments(j)
    Next j
    nominal = (total - minimum - maximum) / 2#: previousStep = increments(4)
    If GeomMin(nominal, previousStep) <= 0# Then Exit Sub
    Dim width As Long, prediction() As Double, unused() As Double, actual() As Double, field() As Double
    Dim projection() As Double, guess As Double, value As Double, trial As Double, raw As Double, steel As Double, critical As Long, kind As Long
    Dim older() As Double, olderLoad As Double, olderStep As Double
    width = UBound(current): ReDim projection(1 To width)
    solver.EnableGuideIntegration
    Dim anchor As Double, previousUse As Double, declined As Boolean, advancing As Long, packet() As Double
    anchor = factor
    previousUse = solver.GoverningMaterialUse(True)
    For i = 0 To MAX_GUIDE_STEPS - 1
        If mBudget.IsExpired Then Exit For
        growth = GeomMin(16#, 1.35 ^ (i \ 2))
        stepSize = nominal * growth / 2#: ratio = stepSize / previousStep
        guess = factor + ratio * (factor - last): prediction = current
        For j = 1 To width: prediction(j) = current(j) + ratio * (current(j) - previous(j)): Next j
        arc.SetTarget stepSize
        If Not solver.TryGuidedEquilibrium(offset, direction, projection, 0#, guess, trial, prediction, stepSize, mAbsolute, mRelative, mIterations, arc) Then
            If i = 0 Then Exit For
            Dim curveWeight As Double, secant As Double, acceleration As Double
            curveWeight = (stepSize + previousStep) / (previousStep + olderStep)
            secant = (factor - last) / previousStep
            guess = factor + stepSize * (secant + curveWeight * (secant - (last - olderLoad) / olderStep))
            For j = 1 To width
                secant = (current(j) - previous(j)) / previousStep
                acceleration = secant - (previous(j) - older(j)) / olderStep
                prediction(j) = current(j) + stepSize * (secant + curveWeight * acceleration)
            Next j
            If Not solver.TryGuidedEquilibrium(offset, direction, projection, 0#, guess, trial, prediction, stepSize, mAbsolute, mRelative, mIterations, arc) Then Exit For
        End If
        solver.copyTrial field, actual
        value = arc.Measure(field, False, unused)
        solver.ReadSpatialMaterialUtilization raw, steel, critical, kind
        If GeomMax(raw, steel) > 1# Or trial > mMaxLambda Then Exit For ' Невязку управляющего уравнения уже проверил корректор.
        ReDim packet(0 To width): packet(0) = trial - factor
        For j = 1 To width: packet(j) = field(j) - current(j): Next j
        moves.Add packet
        If trial < anchor - mAccuracy.PeakTolerance(anchor) Then declined = True
        If declined And trial > factor And raw > previousUse Then advancing = advancing + 1 Else advancing = 0
        previousUse = raw
        solver.AcceptStep
        older = previous: olderLoad = last: olderStep = previousStep
        previous = current: current = field: last = factor: factor = trial: previousStep = value
        If advancing >= 2 Or mAccuracy.IsMaterialStrainLocalized(GeomMax(raw, steel)) Then Exit For
    Next i
End Sub

' Локализует ограничение именно в определяющей бетонной точке пробного равновесия.
Private Function LocateCompression(ByVal solver As CCoupledNewtonSolver, _
        ByRef baseLoad() As Double, ByRef direction() As Double, ByRef previous() As Double, ByRef current() As Double, _
        ByVal last As Double, ByVal at As Double, ByVal priorUse As Double, ByVal currentUse As Double, _
        ByVal peak As Double, ByRef found As Double, Optional ByRef reachedField As Variant, _
        Optional ByVal reachedLoad As Double, Optional ByVal reachedUse As Double) As Boolean
    Dim point As Long, side As Long, value As Double, bound As Double, target As Variant
    If Not solver.TrySelectASDCompressionControl(point, side, value, bound) Then Exit Function
    Dim ratio As Double, prediction() As Double, seed As Variant, guess As Double, i As Long, pass As Long
    Dim concrete As Double, steel As Double, allowance As Double, uncertainty As Double, remainder As Double
    Dim relative As Double, band As Double: band = mAccuracy.MaterialStrainRelativeTolerance
    Dim trialPoint As Long, trialSide As Long, trialKind As ECoupledPhysicalLimitKind, trialField() As Double, forces() As Double
    Dim targets As Variant, bracket As Boolean, priorLocal As Double, readOnlySeed As Boolean
    bracket = Not IsMissing(reachedField)
    If bracket Then
        concrete = solver.GoverningMaterialUse(False, point, trialKind, steel, side)
        If trialKind <> cplConcreteCompression Or Not mAccuracy.IsMaterialStrainLocalized(concrete) Then Exit Function
        If Not solver.TryReadAcceptedASDCompression(point, side, priorLocal) Then Exit Function
        priorLocal = priorLocal / bound
        If reachedUse <= priorLocal Then Exit Function
        targets = Array(reachedUse, (reachedUse + 1#) / 2#)
    Else
        targets = Array(1# - 0.5 * band, 1# - 0.75 * band, 1# - 0.25 * band)
    End If
    For Each target In targets
        If CDbl(target) > currentUse Then
            If Not bracket Then
                ratio = (CDbl(target) - currentUse) / (currentUse - priorUse)
                prediction = current
                For i = 1 To UBound(current): prediction(i) = current(i) + ratio * (current(i) - previous(i)): Next i
                guess = at + ratio * (at - last): relative = mRelative
            Else
                ratio = (CDbl(target) - priorLocal) / (reachedUse - priorLocal)
                prediction = current: relative = mRelative
                For i = 1 To UBound(current): prediction(i) = current(i) + ratio * (reachedField(i) - current(i)): Next i
                guess = at + ratio * (reachedLoad - at)
            End If
            For pass = 1 To 4
                readOnlySeed = bracket And CDbl(target) = reachedUse And pass = 1
                seed = prediction
                If Not solver.TryASDCompressionDriveStep(baseLoad, direction, point, side, CDbl(target) * bound, guess, found, _
                    mAbsolute, relative, mIterations, initialField:=seed, minimizeMaximum:=True, checkSeed:=readOnlySeed) Then
                    Exit For
                End If
                concrete = solver.GoverningMaterialUse(False, trialPoint, trialKind, steel, trialSide)
                If trialKind <> cplConcreteCompression Then Exit For
                If trialPoint <> point Or trialSide <> side Then
                    solver.copyTrial trialField, forces: prediction = trialField: guess = found
                    point = trialPoint: side = trialSide
                    GoTo NextCompressionPass
                End If
                If concrete <= currentUse Or Not mAccuracy.IsMaterialStrainLocalized(concrete) Or steel > 1# Or found < peak Or found > mMaxLambda Then Exit For
                If Not solver.TrialLambdaUncertainty(mAbsolute, 0#, uncertainty) Then Exit For
                remainder = (1# - concrete) * Abs(found - at) / (concrete - currentUse)
                allowance = mAccuracy.MaterialTolerance(found, found, verifiedDesignLoad:=mDesign)
                If uncertainty + remainder <= allowance Then
                    mLimitPoint = trialPoint: mLimitSide = trialSide: mUse = concrete
                    mUncertainty = uncertainty: mRemainder = remainder
                    LocateCompression = True: Exit Function
                End If
                If readOnlySeed Or uncertainty <= 0# Or allowance <= remainder Then Exit For
                relative = relative * GeomMin(0.8, (allowance - remainder) / uncertainty)
                Dim actual() As Double: solver.copyTrial prediction, actual: guess = found
NextCompressionPass:
            Next pass
        End If
    Next target
End Function


' Продолжает равновесие обычного закона после завершения направляющей.
Private Sub AdvanceOrdinary(ByVal solver As CCoupledNewtonSolver, _
        ByRef baseLoad() As Double, ByRef direction() As Double, ByRef older() As Double, ByRef previous() As Double, _
        ByRef current() As Double, ByVal olderLoad As Double, ByVal previousLoad As Double, ByVal factor As Double, _
        ByVal previousUse As Double, ByVal currentUse As Double, ByVal peak As Double)
    Dim width As Long, i As Long, pass As Long, cuts As Long, count As Long
    Dim projection() As Double, unused() As Double, change() As Double, trial() As Double, response() As Double, forces() As Double
    Dim previousLength As Double, olderLength As Double, trialLength As Double, initialLength As Double, stepSize As Double
    Dim coordinate As Double, discarded As Double, guess As Double, found As Double, rise As Double, ratio As Double, cosine As Double
    Dim secant As Double, speed As Double, curveWeight As Double, loadSpeed As Double, projected As Double
    Dim concrete As Double, steel As Double, point As Long, kind As Long, localized As Boolean, solved As Boolean
    width = UBound(current): ReDim change(1 To width)
    For count = 1 To MAX_TAIL_STEPS
        If mBudget.IsExpired Then Exit For
        For i = 1 To width: change(i) = current(i) - previous(i): Next i
        If Not solver.SelectSpatialDirectionControl(previous, current, change, projection, coordinate, previousLength) Then Exit For
        For i = 1 To width: change(i) = previous(i) - older(i): Next i
        If Not solver.SelectSpatialDirectionControl(older, previous, change, unused, discarded, olderLength) Then Exit For
        If initialLength = 0# Then initialLength = previousLength: stepSize = previousLength
        ratio = stepSize / previousLength: rise = currentUse - previousUse: found = 0#: solved = False: localized = False
        coordinate = coordinate + stepSize
        For pass = 1 To 2
            If solved Then Exit For
            trial = current
            If pass = 1 Then
                For i = 1 To width: trial(i) = current(i) + ratio * (current(i) - previous(i)): Next i
                guess = factor + ratio * (factor - previousLoad)
            Else
                curveWeight = (stepSize + previousLength) / (previousLength + olderLength): projected = 0#
                For i = 1 To width
                    secant = (current(i) - previous(i)) / previousLength
                    change(i) = secant + curveWeight * (secant - (previous(i) - older(i)) / olderLength)
                    projected = projected + projection(i) * change(i)
                Next i
                If projected <= 0# Then Exit For
                speed = (factor - previousLoad) / previousLength
                loadSpeed = speed + curveWeight * (speed - (previousLoad - olderLoad) / olderLength)
                For i = 1 To width: trial(i) = current(i) + stepSize * change(i) / projected: Next i
                guess = factor + stepSize * loadSpeed / projected
            End If
            solved = solver.TryGuidedEquilibrium(baseLoad, direction, projection, coordinate, guess, found, trial, stepSize, mAbsolute, mRelative, mIterations)
            If solved Then
                solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
                solved = GeomMax(concrete, steel) <= 1#
            End If
        Next pass
        If Not solved And rise > 0# And currentUse < mBandFloor And currentUse + ratio * rise >= mBandFloor Then
            localized = LocateCompression(solver, baseLoad, direction, previous, current, previousLoad, factor, _
                    previousUse, currentUse, peak, found)
            solved = localized
        End If
        If solved Then
            solver.copyTrial response, forces: solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
            If Not AdmissibleContinuationTrial(solver, found, concrete) Then Exit For
            If Not localized And mAccuracy.IsMaterialStrainLocalized(concrete) And concrete > currentUse And found >= peak Then
                Dim fromTrial As Variant, originalLoad As Double
                fromTrial = response: originalLoad = found
                localized = LocateCompression(solver, baseLoad, direction, previous, current, previousLoad, factor, _
                        previousUse, currentUse, peak, found, fromTrial, originalLoad, concrete)
                If Not localized Then
                    found = originalLoad
                    If Not solver.TryGuidedEquilibrium(baseLoad, direction, projection, coordinate, originalLoad, found, response, stepSize, mAbsolute, mRelative, mIterations) Then Exit For
                End If
                solver.copyTrial response, forces: solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
                If Not AdmissibleContinuationTrial(solver, found, concrete) Then Exit For
            End If
            For i = 1 To width: change(i) = response(i) - current(i): Next i
            If Not solver.SelectSpatialDirectionControl(current, response, change, unused, discarded, trialLength) Then Exit For
            cosine = 0#: For i = 1 To width: cosine = cosine + projection(i) * change(i): Next i
            cosine = cosine / trialLength
            If Not localized And cosine <= 0# Then Exit For
            AcceptOrdinary solver, response, forces, 1#, found
            If localized Then mLimitLambda = found
            If localized Then Exit For
            older = previous: previous = current: current = response
            olderLoad = previousLoad: previousLoad = factor: factor = found: peak = GeomMax(peak, found)
            previousUse = currentUse: currentUse = concrete: cuts = 0
            stepSize = GeomMin(4# * initialLength, stepSize * GeomMin(1.35, GeomMax(0.65, 1.35 * cosine)))
        Else
            cuts = cuts + 1
            If cuts >= 3 Then Exit For
            stepSize = stepSize / 2#
        End If
    Next count
End Sub
