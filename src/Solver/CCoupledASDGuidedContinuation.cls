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
Private Const COMPRESSION_BRACKET_MARGIN As Double = 0.02 ' Доля численной полосы деформаций, оставляемая до физического предела.
Private Const STEEL_SECANT_STEPS As Long = 3
Private Const STEEL_CONTROL_STEPS As Long = 20
Private Const STEEL_CONTROL_CUTS As Long = 3
Private Const STEEL_COORDINATE_TOLERANCE As Double = 0.00000001
Private mAccuracy As CCoupledSearchAccuracy, mBudget As CCoupledWallBudget
Private mAbsolute As Double, mRelative As Double, mIterations As Long, mMaxLambda As Double, mBandFloor As Double
Private mFields As Collection, mTrace As CCoupledLoadTrace, mLoad() As Double
Private mLimitLambda As Double, mPeak As Double, mUse As Double, mLimitPoint As Long, mLimitSide As Long
Private mUncertainty As Double, mRemainder As Double, mDesign As Boolean
Private mUseIncomingSecant As Boolean
Private mTrackPrior As Boolean, mPeakIndex As Long, mPeakActual() As Double, mVerifiedDesignIndex As Long
Private mCheckedPeakIndex As Long, mCheckedPeakError As Double
Private mPeakIncomingHistory As CCoupledASDHistoryCheckpoint
Private mRefinedPeakHistory As CCoupledASDHistoryCheckpoint
Private mForwardAnalysis As CCoupledSectionAnalysis, mForwardSpec As CMaterialModelSpec
Private mForwardPeak As CCoupledASDGuidedContinuation, mForwardProducer As CCoupledNewtonSolver
Private mForwardLowerBound As Double, mForwardAttemptedUse As Double, mForwardError As Double
Private mSpatialPeakIndex As Long, mSpatialPeakPhase() As Double
Private mOffset() As Double, mDirection() As Double
Private mMaterialAdvanceProbes As Long, mMaterialAdvancePoints As Long
Private mRefinedEntryIndex As Long, mRefinedEntryLambda As Double
Private mUseRefinedEntry As Boolean, mUseWidePrediction As Boolean
Private mUseAxialSlab As Boolean
Private mUseSmallRebound As Boolean ' Продолжение от принятого малого разворота полного поиска.
Private mAxialSlabStart As Long, mAxialSlabLast As Long
Private mAllowSufficientMinimax As Boolean
Private mWidePhaseUsed As Boolean
Private mUseShortenedDecline As Boolean
Private mPrioritizeNearLimitCompression As Boolean
Private mAdaptiveGuideRecovery As Boolean, mGuideReady As Boolean
Private mReturnedToZero As Boolean
Private mMaterialDirectedTurn As Boolean, mCompressionReboundField As Long, mTransverseEntry As Long
Private mTransverseLimit As Boolean
Private mForecastOnRebound As Boolean
Private mForecastCompression As Double, mForecastSteel As Double, mForecastGrowth As Long
Private mForecastMeasured As Boolean, mForecastTried As Boolean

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
Private Function ReplayPoint(ByVal solver As CCoupledNewtonSolver, ByRef field() As Double, ByVal fraction As Double, ByVal factor As Double, _
        Optional ByRef checkedAsGiven As Boolean = False) As Boolean
    checkedAsGiven = False
    If mBudget.IsExpired Then Exit Function
    Dim load(1 To 6) As Double, j As Long, seed As Variant
    For j = 1 To 6: load(j) = fraction * mOffset(j) + factor * mDirection(j): Next j
    checkedAsGiven = solver.TryCheckForceField(load, field, mAbsolute, mRelative)
    If Not checkedAsGiven Then
        seed = field
        If Not solver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), _
                mAbsolute, mRelative, mIterations, initialField:=seed) Then Exit Function
    End If
    ReplayPoint = (solver.GoverningMaterialUse(False) <= 1#)
End Function

' Добавляет в выходную историю только состояние основного закона после проверки равновесия и материалов.
Private Sub AcceptOrdinary(ByVal solver As CCoupledNewtonSolver, ByRef field() As Double, ByRef actual() As Double, ByVal fraction As Double, ByVal factor As Double)
    mLoad = actual

    If mTrackPrior And mUseWidePrediction And fraction = 1# And factor > mPeak And mFields.Count > 0 Then
        If Not mAccuracy.StopAfterFirstPeak Then Set mPeakIncomingHistory = solver.CaptureASDHistory
    End If
    solver.AcceptStep: mFields.Add field: mTrace.Add fraction, factor
    If fraction = 1# And factor > mPeak Then
        mPeak = factor: mPeakIndex = mTrace.Count: mPeakActual = actual
    End If
    If fraction = 1# And factor = 1# Then mDesign = True: mVerifiedDesignIndex = mFields.Count
End Sub

' Возвращает поля и нагрузки одного физического решения в том же порядке, что и при материальном интегрировании.
Friend Sub CopyAccepted(ByRef fields As Collection, ByRef trace As CCoupledLoadTrace)
    Set fields = mFields: Set trace = mTrace
End Sub

' Добавляет подтверждённое окончание стали на той же принятой истории при прежнем максимуме.
Friend Sub StoreCheckedSteelTail(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace)
    Set mFields = fields: Set mTrace = trace
End Sub

' Возвращает наибольшую проверенную переменную нагрузку после полного приложения постоянных составляющих.
Friend Property Get BestLambda() As Double
    BestLambda = mPeak
End Property

' Возвращает предельную точку с её фактическими усилиями и численной оценкой погрешности нагрузки.
Friend Function CopyLimit(ByRef factor As Double, ByRef actual() As Double, ByRef design As Boolean, ByRef point As Long, ByRef details As String) As Boolean
    If mLimitLambda <= 0# Then Exit Function
    factor = mLimitLambda: actual = mLoad: design = mDesign: point = mLimitPoint
    Dim material As String, use As String
    material = "бетона": use = "сжатия"
    If mTransverseLimit Then material = "хомута": use = "деформации хомута"
    details = "Продолжение ASD. Точка " & material & " " & CStr(mLimitPoint) & ", станция " & CStr(mLimitSide) & _
        ", использование " & use & " " & Format$(mUse, "0.000000") & ", оценка погрешности множителя " & _
        CStr(mUncertainty + mRemainder) & ", состояний " & CStr(mFields.Count) & "."
    CopyLimit = True
End Function

' Сохраняет подтверждённую материальную границу отдельно от признания раннего пика.
Friend Function ReadMaterialEnd(ByRef kind As ECoupledPhysicalLimitKind, ByRef use As Double, ByRef errorBound As Double, _
        ByRef station As Long) As Boolean
    If mLimitLambda <= 0# Or mLimitPoint <= 0 Or mUncertainty <= 0# Or mRemainder < 0# Then Exit Function
    kind = cplConcreteCompression
    If mTransverseLimit Then kind = cplSteel
    use = mUse: errorBound = mUncertainty + mRemainder: station = mLimitSide
    ReadMaterialEnd = True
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
        Optional ByVal reachedLoad As Double, Optional ByVal reachedUse As Double, _
        Optional ByVal preferNearTarget As Boolean = False, Optional ByVal directedWidth As Double = 0#, _
        Optional ByVal confirmExistingOnly As Boolean = False) As Boolean
    Dim point As Long, side As Long, value As Double, bound As Double, target As Variant
    If Not confirmExistingOnly Then
        If Not solver.TrySelectASDCompressionControl(point, side, value, bound) Then Exit Function
    End If
    Dim ratio As Double, prediction() As Double, seed As Variant, guess As Double, i As Long, pass As Long
    Dim concrete As Double, steel As Double, allowance As Double, uncertainty As Double, remainder As Double
    Dim relative As Double, band As Double: band = mAccuracy.MaterialStrainRelativeTolerance
    Dim trialPoint As Long, trialSide As Long, trialKind As ECoupledPhysicalLimitKind, trialField() As Double, forces() As Double
    Dim targets As Variant, bracket As Boolean, priorLocal As Double, readOnlySeed As Boolean
    Dim refineSavedField As Boolean, initialField() As Double, initialDistance As Double
    bracket = Not IsMissing(reachedField)
    Dim passLimit As Long: passLimit = 4
    If confirmExistingOnly And Not bracket Then Exit Function
    If bracket Then
        concrete = solver.GoverningMaterialUse(False, point, trialKind, steel, side)
        If trialKind <> cplConcreteCompression Or Not mAccuracy.IsMaterialStrainLocalized(concrete) Then Exit Function
        If confirmExistingOnly Then
            ' Масштаб относится к определяющей точке проверяемого поля.
            If Not solver.ReadTrialCompressionControl(point, side, value) Or value <= 0# Then Exit Function
            bound = value / concrete: passLimit = 1
        End If
        If Not solver.TryReadAcceptedASDCompression(point, side, priorLocal) Then Exit Function
        priorLocal = priorLocal / bound
        If reachedUse <= priorLocal Then Exit Function
        initialField = reachedField
        initialDistance = solver.SpatialFieldDistance(current, initialField)
        If confirmExistingOnly Then
            targets = Array(reachedUse)
        Else
            targets = Array(reachedUse, (reachedUse + 1#) / 2#)
        End If
    ElseIf preferNearTarget Then
        targets = Array(1# - 0.75 * band, 1# - 0.5 * band, 1# - 0.25 * band)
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
            ElseIf confirmExistingOnly Then
                prediction = initialField: guess = reachedLoad: relative = mRelative
            Else
                ratio = (CDbl(target) - priorLocal) / (reachedUse - priorLocal)
                prediction = current: relative = mRelative
                For i = 1 To UBound(current): prediction(i) = current(i) + ratio * (reachedField(i) - current(i)): Next i
                guess = at + ratio * (reachedLoad - at)
            End If
            refineSavedField = False
            For pass = 1 To passLimit
                readOnlySeed = bracket And CDbl(target) = reachedUse And pass = 1
                seed = prediction
                If Not solver.TryASDCompressionDriveStep(baseLoad, direction, point, side, CDbl(target) * bound, guess, found, _
                    mAbsolute, relative, mIterations, initialField:=seed, minimizeMaximum:=Not refineSavedField, checkSeed:=readOnlySeed) Then
                    Exit For
                End If
                concrete = solver.GoverningMaterialUse(False, trialPoint, trialKind, steel, trialSide)
                If trialKind <> cplConcreteCompression Then Exit For
                If trialPoint <> point Or trialSide <> side Then
                    solver.copyTrial trialField, forces: prediction = trialField: guess = found
                    point = trialPoint: side = trialSide
                    GoTo NextCompressionPass
                End If
                If concrete <= currentUse Or Not mAccuracy.IsMaterialStrainLocalized(concrete) Or steel > 1# Or (found < peak And Not mTrackPrior) Or found > mMaxLambda Then Exit For
                If refineSavedField Then
                    solver.CopyTrial trialField, forces
                    If solver.SpatialFieldDistance(initialField, trialField) > 0.5 * initialDistance Then Exit For
                End If
                If directedWidth > 0# Then
                    Dim distance As Double, utilization As Double
                    solver.CopyTrial trialField, forces
                    If found < peak Then Exit For
                    If Not CheckedDirectedAdvance(solver, previous, current, trialField, found, distance, utilization) Then Exit For
                    If distance > 3# * directedWidth Or utilization <= currentUse Then Exit For
                End If
                If Not solver.TrialLambdaUncertainty(mAbsolute, 0#, uncertainty, _
                        componentwise:=(readOnlySeed And mTrackPrior And mAccuracy.UsesDirectShearContinuation)) Then Exit For
                remainder = (1# - concrete) * Abs(found - at) / (concrete - currentUse)
                allowance = mAccuracy.MaterialTolerance(found, found, verifiedDesignLoad:=mDesign)
                If uncertainty + remainder <= allowance Then
                    mLimitPoint = trialPoint: mLimitSide = trialSide: mUse = concrete
                    mUncertainty = uncertainty: mRemainder = remainder
                    LocateCompression = True: Exit Function
                End If
                If uncertainty <= 0# Or allowance <= remainder Then Exit For
                If readOnlySeed Then
                    If initialDistance <= 0# Then Exit For
                    refineSavedField = True
                    relative = relative * GeomMin(0.5, 0.5 * (allowance - remainder) / uncertainty)
                Else
                    relative = relative * GeomMin(0.8, (allowance - remainder) / uncertainty)
                End If
                Dim actual() As Double: solver.copyTrial prediction, actual: guess = found
NextCompressionPass:
            Next pass
        End If
    Next target
End Function


' Уточняет первое превышение сжатия на той же материальной истории и в фактически определяющей точке.
' Закритическое равновесие служит только для интерполяции прогноза. Уточнённая проба снова проходит все проверки.
Private Function LocateCrossedCompression(ByVal solver As CCoupledNewtonSolver, ByRef baseLoad() As Double, _
        ByRef direction() As Double, ByRef previous() As Double, ByRef current() As Double, ByVal at As Double, _
        ByVal currentUse As Double, ByRef found As Double) As Boolean
    Dim point As Long, side As Long, kind As ECoupledPhysicalLimitKind, steel As Double, use As Double
    use = solver.GoverningMaterialUse(False, point, kind, steel, side)
    If kind <> cplConcreteCompression Or use <= 1# Or steel > 1# Or found <= 0# Or found > mMaxLambda Then Exit Function
    Dim over() As Double, forces() As Double, rawEnd As Double, rawStart As Double, historic As Double, bound As Double
    If Not solver.ReadTrialCompressionControl(point, side, rawEnd) Then Exit Function
    If Not solver.ReadAcceptedCompressionControl(point, side, rawStart) Then Exit Function
    If Not solver.TryReadAcceptedASDCompression(point, side, historic) Then Exit Function
    bound = rawEnd / use ' При новом превышении использование определяется текущей мерой именно этой точки.
    If rawStart >= bound Or rawEnd <= bound Or historic >= bound Then Exit Function
    solver.CopyTrial over, forces
    Dim radius As Double, relative As Double, target As Double, fraction As Double
    Dim guess As Double, prediction() As Double, seed As Variant, degree As Long, pass As Long, useBefore As Double
    Dim estimate As Double, allowance As Double, remainder As Double, progress As Double, spacing As Double
    Dim trialPoint As Long, trialSide As Long, trial() As Double, corrected As Double
    radius = solver.SpatialFieldDistance(current, over)
    target = bound * (1# - COMPRESSION_BRACKET_MARGIN * mAccuracy.MaterialStrainRelativeTolerance)
    useBefore = GeomMax(currentUse, historic / bound) ' Накопленное сжатие ограничивает оценку оставшегося прироста.
    If target <= useBefore * bound Or radius <= 0# Then Exit Function
    fraction = (target - rawStart) / (rawEnd - rawStart)
    guess = at + fraction * (found - at): relative = mRelative
    prediction = current
    For degree = 1 To UBound(over): prediction(degree) = current(degree) + fraction * (over(degree) - current(degree)): Next degree
    For pass = 1 To 4
        If mBudget.IsExpired Then Exit For
        solver.DiscardStep: seed = prediction
        If solver.TryASDCompressionDriveStep(baseLoad, direction, point, side, target, guess, corrected, _
                mAbsolute, relative, mIterations, initialField:=seed, minimizeMaximum:=(pass <= 2), correctionRadius:=radius) Then
            use = solver.GoverningMaterialUse(False, trialPoint, kind, steel, trialSide)
            solver.CopyTrial trial, forces
            If kind = cplConcreteCompression And trialPoint = point And trialSide = side And steel <= 1# And _
                    use > useBefore And mAccuracy.IsMaterialStrainLocalized(use) And corrected > 0# And corrected <= mMaxLambda Then
                If solver.SpatialFieldDistance(current, trial) <= radius And _
                        solver.SpatialIncrementAdvances(previous, current, trial, progress, spacing) Then
                    allowance = mAccuracy.MaterialTolerance(corrected, corrected, verifiedDesignLoad:=mDesign)
                    remainder = (1# - use) * Abs(corrected - at) / (use - useBefore)
                    If solver.TrialLambdaUncertainty(mAbsolute, 0#, estimate, componentwise:=True) Then
                        If estimate + remainder <= allowance Then
                            mLimitPoint = trialPoint: mLimitSide = trialSide: mUse = use
                            mUncertainty = estimate: mRemainder = remainder
                            found = corrected: LocateCrossedCompression = True: Exit Function
                        End If
                    End If
                    guess = corrected: prediction = trial
                End If
            End If
        End If
        relative = relative * 0.1 ' Уточнение одного равновесия ограничено общим бюджетом продолжения.
    Next pass
    solver.DiscardStep
End Function


' Продолжает равновесие обычного закона после завершения направляющей.
Private Sub AdvanceOrdinary(ByVal solver As CCoupledNewtonSolver, _
        ByRef baseLoad() As Double, ByRef direction() As Double, ByRef older() As Double, ByRef previous() As Double, _
        ByRef current() As Double, ByVal olderLoad As Double, ByVal previousLoad As Double, ByVal factor As Double, _
        ByVal previousUse As Double, ByVal currentUse As Double, ByVal peak As Double, _
        Optional ByVal guideEntryStep As Double = 0#)
    Dim width As Long, i As Long, pass As Long, cuts As Long, count As Long
    Dim projection() As Double, unused() As Double, change() As Double, trial() As Double, response() As Double, forces() As Double
    Dim previousLength As Double, olderLength As Double, trialLength As Double, initialLength As Double, stepSize As Double
    Dim coordinate As Double, discarded As Double, guess As Double, found As Double, rise As Double, ratio As Double, cosine As Double
    Dim secant As Double, speed As Double, curveWeight As Double, loadSpeed As Double, projected As Double
    Dim concrete As Double, steel As Double, point As Long, kind As Long, localized As Boolean, solved As Boolean
    Dim materialAdvance As Boolean, guardBand As Double, triedLocal As Boolean, mixedRecovery As Boolean
    Dim wide() As Double, wideProjection() As Double, wideCoordinate As Double, wideLength As Double
    Dim wideFraction As Double, wideLoad As Double, fromWide As Boolean, wideRatio As Double
    Dim recent(1 To 4) As Double, leftField() As Double, rightField() As Double, onward As Double, immediate As Double
    Dim refined As Boolean, olderReference As Double
    width = UBound(current): ReDim change(1 To width)
    refined = mUseRefinedEntry
    guardBand = mAccuracy.MaterialStrainRelativeTolerance
    mixedRecovery = solver.UsesMixedASDRecovery(baseLoad, direction)
    Dim preferCompression As Boolean, smoothAtCeiling As Long
    Dim nearCompression As Boolean, prioritizeCompression As Boolean
    Dim useTerminalSecant As Boolean, remainingUse As Double
    Dim rescaledOnRise As Boolean, slopeCosine As Double, refreshedLength As Double
    Dim shortenedTerminal As Boolean, descendingSpan As Double, recoveryChord As Double
    Dim directShear As Boolean: directShear = mAccuracy.UsesDirectShearContinuation
    Dim previousHadCuts As Boolean
    Dim reliablePredictions As Long, stepScaleUpdated As Boolean

    Dim reducedIncrement As Double, lastReducedProbe As Long
    Dim dispatch As Long, deferReduced As Boolean
    Dim useImmediateSecant As Boolean, tangentModeTried As Boolean
    Dim distributedTried As Boolean, beforeDistributed As Long
    Dim continued As Boolean

    Dim testedChord As Boolean, chordUse() As Double, chordSpacing As Double, share As Double
    Dim lastLongSecantIndex As Long

    For count = 1 To MAX_TAIL_STEPS
        If mBudget.IsExpired Then Exit For
        If TryForwardConcretePeak(solver, factor, currentUse, previousUse) Then Exit For
        For i = 1 To width: change(i) = current(i) - previous(i): Next i
        If Not solver.SelectSpatialDirectionControl(previous, current, change, projection, coordinate, previousLength) Then Exit For
        If mAdaptiveGuideRecovery And Not solver.BuildsCapacityGuide And cuts = 0 Then
            If TryFinishAtPathOrigin(solver, baseLoad, previous, current, olderLoad, previousLoad, factor, previousLength) Then Exit For
        End If
        For i = 1 To width: change(i) = previous(i) - older(i): Next i
        If Not solver.SelectSpatialDirectionControl(older, previous, change, unused, discarded, olderLength) Then Exit For
        fromWide = False
        useTerminalSecant = mAccuracy.UserPeakRegrowth And mTrackPrior And mUseWidePrediction And _
            currentUse < mBandFloor And mBandFloor - currentUse <= guardBand And currentUse > previousUse
        If mUseWidePrediction And mFields.Count >= 4 And Not useImmediateSecant And Not useTerminalSecant Then
            mTrace.ReadPoint mFields.Count - 3, wideFraction, wideLoad
            If wideFraction = 1# Then
                wide = mFields(mFields.Count - 3)
                For i = 1 To width: change(i) = current(i) - wide(i): Next i
                fromWide = solver.SelectSpatialDirectionControl(wide, current, change, wideProjection, wideCoordinate, wideLength)
                If fromWide Then projection = wideProjection: coordinate = wideCoordinate
            End If
        End If
        If Not refined And fromWide And mTrackPrior And mFields.Count >= 5 Then
            If factor >= mPeak And factor > previousLoad And previousLoad > olderLoad Then
                leftField = mFields(mFields.Count - 3)
                olderReference = solver.SpatialFieldDistance(leftField, older)
                ' Обе принятые длины уменьшились хотя бы как при двух последовательных половинных шагах.
                If previousLength <= 0.5 * olderLength And olderLength <= 0.5 * olderReference Then
                    refined = True: initialLength = 0#: cuts = 0: count = 1 ' Новый корректор использует прежнее ограничение времени.
                    mRefinedEntryIndex = mFields.Count: mRefinedEntryLambda = factor
                End If
            End If
        End If
        If initialLength = 0# Then
            initialLength = previousLength
            If mTrackPrior And Not mUseIncomingSecant Then initialLength = previousLength / GUIDE_PARTS
            If fromWide And mFields.Count >= 5 Then
                For i = 1 To 4
                    leftField = mFields(mFields.Count - 5 + i): rightField = mFields(mFields.Count - 4 + i)
                    recent(i) = solver.SpatialFieldDistance(leftField, rightField)
                Next i
                initialLength = 0.55 * (recent(1) + recent(2) + recent(3) + recent(4) - _
                    GeomMin(GeomMin(recent(1), recent(2)), GeomMin(recent(3), recent(4))) - _
                    GeomMax(GeomMax(recent(1), recent(2)), GeomMax(recent(3), recent(4))))
            End If
            stepSize = initialLength
        End If
        If mAdaptiveGuideRecovery Then
            ' После поворота восходящей ветви возвращаем масштаб последних принятых приращений.
            If factor <= previousLoad Then rescaledOnRise = False
            If fromWide And cuts = 0 And Not rescaledOnRise And mFields.Count >= 5 And factor >= peak Then
                If factor > previousLoad And previousLoad > olderLoad And currentUse > previousUse Then
                    slopeCosine = 0#
                    For i = 1 To width: slopeCosine = slopeCosine + unused(i) * (current(i) - previous(i)): Next i
                    slopeCosine = slopeCosine / previousLength
                    If slopeCosine > 0# And slopeCosine * slopeCosine < 0.5 Then
                        For i = 1 To 4
                            leftField = mFields(mFields.Count - 5 + i): rightField = mFields(mFields.Count - 4 + i)
                            recent(i) = solver.SpatialFieldDistance(leftField, rightField)
                        Next i
                        refreshedLength = 0.55 * (recent(1) + recent(2) + recent(3) + recent(4) - _
                            GeomMin(GeomMin(recent(1), recent(2)), GeomMin(recent(3), recent(4))) - _
                            GeomMax(GeomMax(recent(1), recent(2)), GeomMax(recent(3), recent(4))))
                        If refreshedLength > stepSize Then
                            initialLength = refreshedLength: stepSize = refreshedLength
                            rescaledOnRise = True: smoothAtCeiling = 0

                        End If
                    End If
                End If
            End If
            ' Вблизи прогнозируемого материального ограничения сначала проверяем часть опорной хорды.
            If cuts = 0 And fromWide And Not shortenedTerminal And factor >= peak And currentUse < mBandFloor Then
                If currentUse > previousUse And 2# * currentUse - previousUse >= mBandFloor And _
                        factor > previousLoad And previousLoad > olderLoad And mBandFloor - currentUse > guardBand Then
                    stepSize = stepSize / GUIDE_PARTS: shortenedTerminal = True
                End If
            End If
        End If
        If directShear And previousHadCuts And cuts = 0 And mTrackPrior And Not solver.BuildsCapacityGuide And _
                previousLength <= 0.5 * olderLength And factor > previousLoad And currentUse > previousUse Then
            stepSize = 0.5 * stepSize: cuts = 1
        End If
        If count = 1 And guideEntryStep > 0# Then
            stepSize = guideEntryStep: initialLength = stepSize
        End If
        ' Новый прогноз выбирается по ближайшему достижению локализуемой деформации на принятой секущей.
        If directShear And Not mWidePhaseUsed And Not mUseWidePrediction And mTrackPrior And Not solver.BuildsCapacityGuide And _
                Not mAccuracy.StopAfterFirstPeak And cuts = 0 And mFields.Count >= 5 And _
                factor > previousLoad And previousLoad > olderLoad And currentUse > previousUse And currentUse < mBandFloor And _
                mBandFloor - currentUse <= 4.5 * (currentUse - previousUse) * (stepSize / previousLength) Then
            mWidePhaseUsed = True: mUseWidePrediction = True: mUseRefinedEntry = False: mUseShortenedDecline = False
            AdvanceOrdinary solver, baseLoad, direction, older, previous, current, olderLoad, previousLoad, factor, _
                previousUse, currentUse, peak, stepSize
            Exit Sub
        End If
        If useTerminalSecant And cuts = 0 Then
            remainingUse = 1# - 0.5 * guardBand - currentUse
            stepSize = GeomMin(stepSize, previousLength * remainingUse / (currentUse - previousUse))
        End If
        ratio = stepSize / previousLength: rise = currentUse - previousUse: found = 0#: solved = False: localized = False
        materialAdvance = False
        coordinate = coordinate + stepSize
        triedLocal = False
        ' При прогнозируемом входе в интервал локализации сначала проверяем ближайшую цель по сжатию.
        If mixedRecovery And Not useTerminalSecant And cuts = 0 And rise > 0# And currentUse < mBandFloor And mBandFloor - currentUse <= guardBand And _
                currentUse + ratio * rise >= mBandFloor Then
            triedLocal = True
            localized = LocateCompression(solver, baseLoad, direction, previous, current, previousLoad, factor, _
                        previousUse, currentUse, peak, found, preferNearTarget:=True)
            solved = localized
            If Not solved Then solver.DiscardStep
        End If
        nearCompression = (mBandFloor - currentUse <= 8# * guardBand)
        prioritizeCompression = (mPrioritizeNearLimitCompression And mTrackPrior And Not solver.BuildsCapacityGuide And _
            cuts = 0 And nearCompression And factor > previousLoad And previousLoad > olderLoad)
        If Not solved And rise > 0# And currentUse < mBandFloor And Not mBudget.IsExpired Then
            If preferCompression Or prioritizeCompression Then
                materialAdvance = TryIntermediateCompression(solver, baseLoad, direction, previous, current, previousLoad, factor, _
                    currentUse, guardBand, found, response)
                solved = materialAdvance
            End If
        End If
        deferReduced = directShear And factor < previousLoad And previousLoad < olderLoad And _
            olderLoad - factor <= mAccuracy.PeakTolerance(factor)
        For dispatch = 0 To 2
            If solved Then Exit For
            pass = dispatch
            If deferReduced And dispatch < 2 Then pass = 1 - dispatch
            If pass = 0 Then
                If directShear And Not solved And mTrackPrior And Not solver.BuildsCapacityGuide And cuts = 0 And _
                        currentUse < mBandFloor And rise > 0# And lastReducedProbe <> mFields.Count Then
                    If reducedIncrement > 0# Or (factor >= peak And previousUse > 0# And mBandFloor - currentUse <= 4.5 * rise) Then
                        lastReducedProbe = mFields.Count
                        solver.UseReducedCompressionCorrector True
                        materialAdvance = TryReducedCompressionContinuation(solver, baseLoad, direction, previous, current, previousLoad, factor, _
                            currentUse, reducedIncrement, found, response)
                        solver.UseReducedCompressionCorrector False
                        solved = materialAdvance
                        If Not solved Then reducedIncrement = 0#
                    End If
                End If
            Else
                trial = current
                If pass = 1 Then
                    If fromWide Then
                        wideRatio = stepSize / wideLength
                        For i = 1 To width: trial(i) = current(i) + wideRatio * (current(i) - wide(i)): Next i
                        guess = factor + wideRatio * (factor - wideLoad)
                    Else
                        For i = 1 To width: trial(i) = current(i) + ratio * (current(i) - previous(i)): Next i
                        guess = factor + ratio * (factor - previousLoad)
                    End If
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
                Dim usedMidpoint As Boolean, originalPrediction() As Double, originalGuess As Double
                usedMidpoint = False
                If pass = 1 And directShear And mTrackPrior And Not fromWide And cuts = 0 And _
                        Not mAccuracy.StopAfterFirstPeak And Not solver.BuildsCapacityGuide And _
                        factor >= peak And factor > previousLoad And previousLoad > olderLoad And _
                        stepSize >= 2# * initialLength And currentUse < mBandFloor And _
                        mBudget.MaximumSeconds - mBudget.ElapsedSeconds >= 7# Then
                    originalGuess = guess: originalPrediction = trial

                    usedMidpoint = solver.TryPrepareMidpointPrediction(baseLoad, direction, previous, current, projection, _
                        coordinate, stepSize, factor, guess, trial, mAbsolute, mRelative)

                End If

                ' У адаптивной опорной траектории свой порядок выбора и сокращения поправок.
                Dim forecastWide As Boolean
                forecastWide = mUseWidePrediction And cuts = 0 And mTrackPrior And _
                    Not mAccuracy.StopAfterFirstPeak And Not mAdaptiveGuideRecovery
                solved = solver.TryGuidedEquilibrium(baseLoad, direction, projection, coordinate, guess, found, trial, _
                    stepSize, mAbsolute, mRelative, mIterations, refinedControl:=refined, reuseMinimaxBasis:=directShear, _
                    forecastWideProbe:=forecastWide)

                If usedMidpoint And Not solved And Not mBudget.IsExpired Then
                    trial = originalPrediction: guess = originalGuess
                    solved = solver.TryGuidedEquilibrium(baseLoad, direction, projection, coordinate, guess, found, trial, _
                        stepSize, mAbsolute, mRelative, mIterations, refinedControl:=refined, reuseMinimaxBasis:=directShear)
                End If
                If Not solved And pass = 2 And cuts > 0 And directShear And mTrackPrior And Not fromWide And _
                        Not solver.BuildsCapacityGuide And Not mAccuracy.StopAfterFirstPeak And _
                        factor > previousLoad And previousLoad > olderLoad And lastLongSecantIndex <> mFields.Count And Not mBudget.IsExpired Then
                    lastLongSecantIndex = mFields.Count
                    solved = TryLongerSecant(solver, baseLoad, direction, projection, coordinate, stepSize, current, factor, refined, guess, found, trial)
                End If
                If solved Then
                    solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
                    solved = GeomMax(concrete, steel) <= 1#
                    If Not solved And concrete > 1# And steel <= 1# Then
                        localized = LocateCrossedCompression(solver, baseLoad, direction, previous, current, factor, currentUse, found)
                        solved = localized
                    End If
                End If
            End If
        Next dispatch
        If Not solved And Not prioritizeCompression And cuts = 0 And rise > 0# And currentUse < mBandFloor And _
                (mUseShortenedDecline Or nearCompression) And Not mBudget.IsExpired Then
            materialAdvance = TryIntermediateCompression(solver, baseLoad, direction, previous, current, previousLoad, factor, _
                currentUse, guardBand, found, response)
        End If
        If materialAdvance Then
            ' Обновляет цель проекции по фактическому направлению решения для последующих проверок ветви.
            coordinate = coordinate - stepSize: stepSize = 0#
            For i = 1 To width: stepSize = stepSize + projection(i) * (response(i) - current(i)): Next i
            coordinate = coordinate + stepSize
            solved = True
        End If
        If Not solved And Not triedLocal And rise > 0# And currentUse < mBandFloor And currentUse + ratio * rise >= mBandFloor Then
            localized = LocateCompression(solver, baseLoad, direction, previous, current, previousLoad, factor, _
                    previousUse, currentUse, peak, found)
            solved = localized
        End If
        If directShear And solved And fromWide And Not localized And mTrackPrior And Not mAccuracy.StopAfterFirstPeak Then
            solver.copyTrial response, forces
            If Not solver.SpatialIncrementAdvances(previous, current, response, onward, immediate) Then
                useImmediateSecant = True
                solver.DiscardStep: solved = False
            End If
        End If
        If solved Then
            solver.copyTrial response, forces: solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
            If Not localized And (Not directShear Or Not materialAdvance) Then
                continued = CheckMaterialTurn(solver, baseLoad, direction, previous, current, previousLoad, factor, _
                        projection, coordinate, previousLength, stepSize, found, response, forces, concrete, steel, point, kind)
                If Not continued Then Exit For
            End If
            If Not localized Then
                continued = CheckPeakAfterDecline(solver, older, previous, current, previousLoad, factor, peak, _
                        currentUse, projection, coordinate, stepSize, response, forces, found, concrete, steel, point, kind, exactMaterialRestore:=(directShear And (materialAdvance Or (mTrackPrior And Not mAccuracy.StopAfterFirstPeak))))
                If Not continued Then Exit For
            End If
            If Not AdmissibleContinuationTrial(solver, found, concrete) Then Exit For
            If Not localized And mAccuracy.IsMaterialStrainLocalized(concrete) And concrete > currentUse And (found >= peak Or mTrackPrior) Then
                Dim fromTrial As Variant, originalLoad As Double
                fromTrial = response: originalLoad = found
                localized = LocateCompression(solver, baseLoad, direction, previous, current, previousLoad, factor, _
                        previousUse, currentUse, peak, found, fromTrial, originalLoad, concrete)
                If Not localized Then
                    found = originalLoad
                    If Not solver.TryGuidedEquilibrium(baseLoad, direction, projection, coordinate, originalLoad, found, response, stepSize, mAbsolute, mRelative, mIterations, checkSeed:=True) Then Exit For
                End If
                solver.copyTrial response, forces: solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
                If Not AdmissibleContinuationTrial(solver, found, concrete) Then Exit For
            End If
            For i = 1 To width: change(i) = response(i) - current(i): Next i
            If Not solver.SelectSpatialDirectionControl(current, response, change, unused, discarded, trialLength) Then Exit For
            cosine = 0#: For i = 1 To width: cosine = cosine + projection(i) * change(i): Next i
            cosine = cosine / trialLength
            If Not localized Then
                If cosine <= 0# Then Exit For
                If fromWide Then
                    If Not solver.SpatialIncrementAdvances(previous, current, response, onward, immediate) Then Exit For
                End If
            End If
            If directShear And Not testedChord And Not localized And Not materialAdvance And mTrackPrior And _
                    Not solver.BuildsCapacityGuide And factor >= peak And previousLength <= 0.5 * olderLength And _
                    factor > previousLoad And previousLoad > olderLoad And rise > 0# And trialLength >= 0.9 * previousLength And _
                    found - factor >= 2# * (factor - previousLoad) And mBudget.MaximumSeconds - mBudget.ElapsedSeconds > 30# Then
                testedChord = True
                If FollowSubdividedChord(solver, baseLoad, direction, current, factor, response, found, chordUse, chordSpacing) Then
                    older = mFields(mFields.Count - 2): previous = mFields(mFields.Count - 1): current = mFields(mFields.Count)
                    mTrace.ReadPoint mFields.Count - 2, share, olderLoad
                    mTrace.ReadPoint mFields.Count - 1, share, previousLoad
                    mTrace.ReadPoint mFields.Count, share, factor
                    previousUse = chordUse(UBound(chordUse) - 1): currentUse = chordUse(UBound(chordUse))
                    cuts = 0: stepSize = chordSpacing: peak = GeomMax(peak, mPeak)
                    GoTo ContinueChord
                End If
                If mBudget.IsExpired Then Exit For
            End If
            AcceptOrdinary solver, response, forces, 1#, found
            If mForecastOnRebound And Not localized Then
                If CompressionForecastReady(solver, olderLoad, previousLoad, factor, found, peak) Then
                    Dim beforeForecast As Long: beforeForecast = mFields.Count
                    ContinueByCompressionForecast solver, current, response, factor, found, currentUse, concrete
                    If HasForwardPeak Or mFields.Count > beforeForecast Or mLimitLambda > 0# Or mBudget.IsExpired Then Exit Sub
                End If
            End If
            useImmediateSecant = False
            If materialAdvance Then mMaterialAdvancePoints = mMaterialAdvancePoints + 1
            preferCompression = mUseShortenedDecline And materialAdvance
            If localized Then mLimitLambda = found
            If localized Then Exit For
            If mMaterialDirectedTurn Then
                Dim previousSteel As Double, previousCompression As Double, turnMeasured As Boolean
                If Not mUseWidePrediction Then
                    If CompressionRebound(solver, previousLoad, factor, found, previousCompression, previousSteel, turnMeasured) Then
                        mCompressionReboundField = mFields.Count
                        UseRecoveredGrowthPrediction False
                        AdvanceOrdinary solver, baseLoad, direction, previous, current, response, previousLoad, factor, found, _
                            currentUse, concrete, mPeak
                        Exit Sub
                    End If
                End If
                If TransverseControlsDecline(solver, found) Then
                    mTransverseEntry = mFields.Count
                    ContinueByTransverseStrain solver
                    Exit For
                End If
            End If
            If mAdaptiveGuideRecovery And solver.BuildsCapacityGuide Then
                If GuideRecoveryResolved(solver, factor, found, peak, trialLength, descendingSpan, recoveryChord) Then
                    mGuideReady = True
                    Exit For
                End If
            End If
            older = previous: previous = current: current = response
            olderLoad = previousLoad: previousLoad = factor: factor = found: peak = GeomMax(peak, found)
            previousHadCuts = (cuts > 0)
            previousUse = currentUse: currentUse = concrete: cuts = 0
            If (mUseShortenedDecline Or (mAdaptiveGuideRecovery And Not solver.BuildsCapacityGuide)) And Not materialAdvance Then
                ' При малых поправках у верхней границы увеличиваем длину следующего прогноза.
                If stepSize >= 3.9 * initialLength And cosine >= 0.98 And solver.SpatialFieldDistance(trial, response) <= 0.25 * stepSize Then
                    smoothAtCeiling = smoothAtCeiling + 1
                Else
                    smoothAtCeiling = 0
                End If
                If smoothAtCeiling >= 3 Then
                    initialLength = 1.5 * initialLength: smoothAtCeiling = 0
                End If
            End If
            ' После поворота устойчивые секущие разрешают обновить масштаб геометрических шагов.
            If directShear And mTrackPrior And Not stepScaleUpdated And Not mAccuracy.StopAfterFirstPeak And Not solver.BuildsCapacityGuide Then
                If Not previousHadCuts And Not materialAdvance And Not fromWide And pass = 1 And _
                        stepSize >= 3.9 * initialLength And cosine >= 0.98 And factor > previousLoad And previousLoad > olderLoad Then
                    If Abs(factor - guess) <= 0.1 * (factor - previousLoad) And solver.SpatialFieldDistance(trial, response) <= 0.25 * stepSize Then
                        reliablePredictions = reliablePredictions + 1
                    Else
                        reliablePredictions = 0
                    End If
                Else
                    reliablePredictions = 0
                End If
                If reliablePredictions >= 5 And mTrace.HasRecoveredTurn(mAccuracy) Then

                    initialLength = trialLength: stepScaleUpdated = True
                End If
            End If
            stepSize = GeomMin(4# * initialLength, stepSize * GeomMin(1.35, GeomMax(0.65, 1.35 * cosine)))
        Else
            preferCompression = False: smoothAtCeiling = 0
            reliablePredictions = 0
            cuts = cuts + 1
            If cuts = 2 And directShear And mTrackPrior And Not mAccuracy.StopAfterFirstPeak And _
                    Not solver.BuildsCapacityGuide And Not mBudget.IsExpired Then
                If mTrace.HasRecoveredTurn(mAccuracy, currentOnly:=False) Then
                    Dim beforeDirected As Long: beforeDirected = mFields.Count
                    RecoverWithDirectedSteel solver, baseLoad, direction, previous, current, previousLoad, factor, currentUse
                    If mFields.Count > beforeDirected Or mBudget.IsExpired Then Exit For
                End If
            End If
            If cuts >= 3 Then
                ' При сорванном уточнённом росте ищем соседнюю плоскость один раз от принятой истории.
                If tangentModeTried Or Not mUseRefinedEntry Or Not mTrackPrior Or mAccuracy.StopAfterFirstPeak Or _
                        solver.BuildsCapacityGuide Or mBudget.IsExpired Then Exit For
                If factor < peak Or factor <= previousLoad Or currentUse <= previousUse Then Exit For
                If Not mTrace.HasRecoveredTurn(mAccuracy) Then Exit For
                ' Смена меры сжатия требует отказа пространственного продолжения при сокращении шага.
                If Not distributedTried Then
                    If RisingCompressionSupportsHandoff(solver, older, previous, current, previousLoad, factor, currentUse) Then
                        distributedTried = True: beforeDistributed = mFields.Count
                        ContinueByDistributedCompression solver, baseLoad, direction, older, previous, current, _
                            olderLoad, previousLoad, factor, previousUse, currentUse
                        If HasForwardPeak Or mLimitLambda > 0# Or mBudget.IsExpired Then Exit For
                        If mFields.Count > beforeDistributed Then
                            peak = mPeak: stepSize = GeomMin(initialLength, solver.SpatialFieldDistance(previous, current))
                            cuts = 0: useImmediateSecant = True: previousHadCuts = True
                            GoTo ContinueChord
                        End If
                    End If
                End If
                tangentModeTried = True
                If Not solver.TryRecoverTangentMode(baseLoad, direction, previous, previousLoad, factor, mMaxLambda, _
                        mAbsolute, mRelative, response, forces, found) Then Exit For
                solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
                If Not AdmissibleContinuationTrial(solver, found, concrete) Then Exit For
                Call AcceptOrdinary(solver, response, forces, 1#, found)
                older = previous: previous = current: current = response
                olderLoad = previousLoad: previousLoad = factor: factor = found: peak = GeomMax(peak, found)
                previousUse = currentUse: currentUse = concrete: cuts = 0
                useImmediateSecant = True: previousHadCuts = True
                trialLength = solver.SpatialFieldDistance(previous, current)
                stepSize = GeomMin(initialLength, trialLength)
                If TryFinalizeDirectedCompression(solver, baseLoad, direction, previous, current, previousLoad, factor, trialLength) Then Exit For
            Else
                stepSize = stepSize / 2#
            End If
        End If
ContinueChord:
    Next count
End Sub

' При возобновлении роста сравнивает расход остающегося запаса сжатия и стали в принятом приращении.
Private Function CompressionRebound(ByVal solver As CCoupledNewtonSolver, ByVal lastLoad As Double, _
        ByVal currentLoad As Double, ByVal nextLoad As Double, _
        ByRef previousCompression As Double, ByRef previousSteel As Double, ByRef measured As Boolean) As Boolean
    Dim compression As Double, steel As Double
    If Not AcceptedTurnUse(solver, compression, steel) Then measured = False: Exit Function
    If measured And nextLoad > currentLoad And currentLoad > lastLoad And compression > previousCompression Then
        If (compression - previousCompression) * (1# - previousSteel) > _
                GeomMax(0#, steel - previousSteel) * (1# - previousCompression) Then
            CompressionRebound = mTrace.HasRecoveredTurn(mAccuracy)
        End If
    End If
    previousCompression = compression: previousSteel = steel: measured = True
End Function

' Управление по деформации хомута допустимо после различимого спада, если хомут определяет использование.
Private Function TransverseControlsDecline(ByVal solver As CCoupledNewtonSolver, ByVal factor As Double) As Boolean
    If mPeak <= 0# Or mFields.Count <= STEEL_SECANT_STEPS Then Exit Function
    If mPeak - factor <= mAccuracy.PeakTolerance(mPeak) Then Exit Function
    Dim point As Long, side As Long, kind As ECoupledPhysicalLimitKind, utilization As Double
    utilization = solver.GoverningMaterialUse(True, criticalKind:=kind)
    If kind <> cplSteel Or utilization >= 1# Then Exit Function
    TransverseControlsDecline = (solver.AcceptedSteelControl(True, point, side) = utilization And point > 0)
End Function

' Продолжает ту же историю к деформации хомута, каждый раз заново проверяя определяющее ограничение.
Private Sub ContinueByTransverseStrain(ByVal solver As CCoupledNewtonSolver)
    Dim anchor() As Double, past() As Double, strainRow() As Double, field() As Double, forces() As Double
    Dim side As Long, point As Long, count As Long, cut As Long, i As Long, older As Long
    Dim utilization As Double, axial As Double, limit As Double, width As Double, growth As Double, increment As Double
    Dim oldLoad As Double, factor As Double, fraction As Double, reached As Double, errorBound As Double
    Dim critical As Long, station As Long, steel As Double, accepted As Boolean, localized As Boolean
    Dim target As Double: target = 1# - 0.05 * mAccuracy.MaterialStrainRelativeTolerance
    For count = 1 To STEEL_CONTROL_STEPS
        If mBudget.IsExpired Then Exit Sub
        utilization = solver.AcceptedSteelControl(True, point, side)
        If point <= 0 Or utilization <= 0# Or utilization >= target Then Exit Sub
        If solver.GoverningMaterialUse(True) > utilization Then Exit Sub
        solver.ReadAcceptedSteelProjection point, side, strainRow, axial, limit
        If limit = 0# Then Exit Sub
        If Abs(axial / limit - utilization) > STEEL_COORDINATE_TOLERANCE Then Exit Sub
        older = mFields.Count - STEEL_SECANT_STEPS
        anchor = mFields(mFields.Count): past = mFields(older)
        mTrace.ReadPoint mTrace.Count, fraction, factor
        If fraction <> 1# Then Exit Sub
        mTrace.ReadPoint older, fraction, oldLoad
        If fraction <> 1# Then Exit Sub
        width = solver.SpatialFieldDistance(past, anchor): growth = 0#
        For i = 1 To UBound(strainRow)
            growth = growth + strainRow(i) * (anchor(i) - past(i)) / limit
        Next i
        If growth <= 0# Or width <= 0# Then Exit Sub
        increment = GeomMin(target - utilization, GeomMax(0.4 * growth, 0.1 * (target - utilization)))
        For cut = 0 To STEEL_CONTROL_CUTS
            If mBudget.IsExpired Then Exit Sub
            accepted = CorrectTransverseStrain(solver, anchor, past, strainRow, width, limit, growth, utilization, _
                increment, factor, oldLoad, point, side, reached, field, forces, localized, errorBound, critical, station, steel)
            If accepted Then Exit For
            solver.DiscardStep
            increment = 0.5 * increment
        Next cut
        If Not accepted Then Exit Sub
        AcceptOrdinary solver, field, forces, 1#, reached
        If localized Then
            mTransverseLimit = True: mLimitLambda = reached: mUse = steel: mLimitPoint = critical: mLimitSide = station
            mUncertainty = errorBound: mRemainder = 0#
            Exit Sub
        End If
    Next count
End Sub

' Пробует заданную деформацию по секущей. На границе проверяет напряжённое состояние и остаток до предела.
Private Function CorrectTransverseStrain(ByVal solver As CCoupledNewtonSolver, ByRef anchor() As Double, _
        ByRef past() As Double, ByRef strainRow() As Double, ByVal width As Double, ByVal limit As Double, _
        ByVal growth As Double, ByVal utilization As Double, ByVal increment As Double, ByVal factor As Double, _
        ByVal oldLoad As Double, ByVal point As Long, ByVal side As Long, ByRef reached As Double, _
        ByRef field() As Double, ByRef forces() As Double, ByRef localized As Boolean, ByRef errorBound As Double, _
        ByRef critical As Long, ByRef station As Long, ByRef steel As Double) As Boolean
    Dim share As Double, guess As Double, rowScale As Double, coordinate As Double, radius As Double, i As Long
    Dim control() As Double, seed() As Double, governing As Double, kind As ECoupledPhysicalLimitKind
    localized = False: errorBound = 0#
    If increment <= 0# Then Exit Function
    share = increment / growth: guess = factor + share * (factor - oldLoad)
    If guess <= 0# Then Exit Function
    rowScale = width / (growth * limit): control = strainRow: seed = anchor
    For i = 1 To UBound(anchor)
        seed(i) = anchor(i) + share * (anchor(i) - past(i))
        control(i) = control(i) * rowScale: coordinate = coordinate + control(i) * seed(i)
    Next i
    radius = width * GeomMax(1#, 5# * share)
    If Not solver.TryGuidedEquilibrium(mOffset, mDirection, control, coordinate, guess, reached, seed, radius, _
            mAbsolute, mRelative, mIterations, fullSectionCorrection:=True, scaledTrustRegion:=True) Then Exit Function
    solver.CopyTrial field, forces
    governing = solver.GoverningMaterialUse(False, critical, kind, steel, station)
    If Not TransverseStepAdvances(solver, past, anchor, field, radius, reached, steel, utilization, governing) Then Exit Function
    If Not mAccuracy.IsMaterialStrainLocalized(governing) Then CorrectTransverseStrain = True: Exit Function
    ' На смене точки резкое приращение делится, пока выбранная проекция не совпадёт с определяющей.
    If kind <> cplSteel Or governing <> steel Or critical <> point Then Exit Function
    If Abs(steel - utilization - increment) > STEEL_COORDINATE_TOLERANCE Then Exit Function
    If Not SameTransverseStation(solver, point, side, station, utilization) Then Exit Function
    localized = CheckTransverseEnd(solver, factor, reached, utilization, steel, errorBound)
    If Not localized Then
        solver.DiscardStep: seed = field
        Dim refinedLoad As Double, refinedSteel As Double
        If Not solver.TryGuidedEquilibrium(mOffset, mDirection, control, coordinate, reached, refinedLoad, seed, radius, _
                0.1 * mAbsolute, 0.1 * mRelative, mIterations, fullSectionCorrection:=True, scaledTrustRegion:=True) Then Exit Function
        solver.CopyTrial field, forces
        governing = solver.GoverningMaterialUse(False, critical, kind, refinedSteel, station)
        If kind <> cplSteel Or governing <> refinedSteel Or critical <> point Then Exit Function
        If Abs(refinedSteel - steel) > STEEL_COORDINATE_TOLERANCE Then Exit Function
        If Not SameTransverseStation(solver, point, side, station, utilization) Then Exit Function
        If Not TransverseStepAdvances(solver, past, anchor, field, radius, refinedLoad, refinedSteel, utilization, governing) Then Exit Function
        localized = CheckTransverseEnd(solver, factor, refinedLoad, utilization, refinedSteel, errorBound)
        If Not localized Then Exit Function
        reached = refinedLoad: steel = refinedSteel
    End If
    CorrectTransverseStrain = solver.TryRestoreGuidedEquilibrium(mOffset, mDirection, control, coordinate, reached, field, mAbsolute, mRelative)
    localized = CorrectTransverseStrain
End Function

' При равном определяющем использовании допускает другую станцию того же участка по совпадению обеих границ интервала.
Private Function SameTransverseStation(ByVal solver As CCoupledNewtonSolver, ByVal point As Long, ByVal selected As Long, _
        ByVal actual As Long, ByVal previousUse As Double) As Boolean
    If selected = actual Then SameTransverseStation = True: Exit Function
    Dim strain As Double, limit As Double, stress As Double
    solver.ReadAcceptedSteelAt point, actual, strain, limit, stress
    If limit = 0# Then Exit Function
    SameTransverseStation = (Abs(strain / limit - previousUse) <= STEEL_COORDINATE_TOLERANCE)
End Function

Private Function TransverseStepAdvances(ByVal solver As CCoupledNewtonSolver, ByRef past() As Double, ByRef anchor() As Double, _
        ByRef field() As Double, ByVal radius As Double, ByVal factor As Double, ByVal steel As Double, _
        ByVal previousUse As Double, ByVal governing As Double) As Boolean
    If factor <= 0# Or factor > mMaxLambda Or steel <= previousUse Or governing > 1# Then Exit Function
    Dim forward As Double, width As Double
    If Not solver.SpatialIncrementAdvances(past, anchor, field, forward, width) Then Exit Function
    TransverseStepAdvances = (solver.SpatialFieldDistance(anchor, field) <= 3# * radius)
End Function

Private Function CheckTransverseEnd(ByVal solver As CCoupledNewtonSolver, ByVal factor As Double, ByVal reached As Double, _
        ByVal previousUse As Double, ByVal steel As Double, ByRef errorBound As Double) As Boolean
    Dim uncertainty As Double
    If Not mAccuracy.IsMaterialStrainLocalized(steel) Or steel <= previousUse Then Exit Function
    If Not solver.TrialLambdaUncertainty(mAbsolute, 0#, uncertainty, componentwise:=True) Then Exit Function
    errorBound = uncertainty + (1# - steel) * Abs(reached - factor) / (steel - previousUse)
    CheckTransverseEnd = (errorBound <= mAccuracy.MaterialTolerance(reached, reached))
End Function

' При последовательном спаде проверяет нулевую переменную нагрузку в пределах предыдущего пространственного шага.
Private Function TryFinishAtPathOrigin(ByVal solver As CCoupledNewtonSolver, ByRef baseLoad() As Double, _
        ByRef previous() As Double, ByRef current() As Double, ByVal olderLoad As Double, _
        ByVal previousLoad As Double, ByVal factor As Double, ByVal previousLength As Double) As Boolean
    If factor <= 0# Or previousLoad - factor < factor Or olderLoad <= previousLoad Then Exit Function
    Dim field() As Double, forces() As Double, utilization As Double
    If Not solver.TryFixedOffsetBoundary(baseLoad, current, previous, -factor / (previousLoad - factor), previousLength, _
            mAbsolute, mRelative, mIterations) Then Exit Function
    utilization = solver.GoverningMaterialUse(False)
    If utilization > 1# Or mAccuracy.IsMaterialStrainLocalized(utilization) Then solver.DiscardStep: Exit Function
    solver.CopyTrial field, forces
    AcceptOrdinary solver, field, forces, 1#, 0#
    mReturnedToZero = True: TryFinishAtPathOrigin = True
End Function

' Отмечает граничное равновесие при полностью приложенной постоянной части нагрузки.
Friend Property Get ReturnedToZero() As Boolean
    ReturnedToZero = mReturnedToZero
End Property

' Пробует промежуточную цель сжатия, когда близкая к пределу пространственная дуга не даёт допустимого шага.
' Геометрический ход и пределы материалов проверяются от той же принятой истории. Материальная цель сама не завершает поиск.
Private Function TryIntermediateCompression(ByVal solver As CCoupledNewtonSolver, ByRef baseLoad() As Double, _
        ByRef direction() As Double, ByRef previous() As Double, ByRef current() As Double, ByVal last As Double, _
        ByVal at As Double, ByVal previousUse As Double, ByVal band As Double, ByRef found As Double, ByRef response() As Double) As Boolean
    Dim point As Long, side As Long, measure As Double, limit As Double, kind As ECoupledPhysicalLimitKind
    Dim nominal As Double, target As Double, radius As Double, guess As Double, progress As Double, spacing As Double
    Dim prediction() As Double, actual() As Double, seed As Variant, degree As Long, use As Double, steel As Double
    use = solver.GoverningMaterialUse(True, criticalKind:=kind)
    If kind <> cplConcreteCompression Then Exit Function
    If Not solver.TrySelectASDCompressionControl(point, side, measure, limit) Then Exit Function
    nominal = band * limit
    target = GeomMin(measure + nominal, limit * (1# - 0.5 * band))
    If target <= measure Then Exit Function
    prediction = current
    For degree = 1 To UBound(prediction): prediction(degree) = current(degree) + 0.25 * (current(degree) - previous(degree)): Next degree
    guess = at + 0.25 * (at - last): seed = prediction
    radius = 8# * Sqr(solver.PhysicalDegreeCount) * (target - measure)
    solver.DiscardStep
    mMaterialAdvanceProbes = mMaterialAdvanceProbes + 1
    If solver.TryASDCompressionDriveStep(baseLoad, direction, point, side, target, guess, found, _
            mAbsolute, mRelative, mIterations, initialField:=seed, minimizeMaximum:=True, correctionRadius:=radius) Then
        solver.ReadSpatialMaterialUtilization use, steel, point, kind
        If use > previousUse And GeomMax(use, steel) <= 1# And found > 0# And found <= mMaxLambda Then
            solver.CopyTrial response, actual
            If solver.SpatialIncrementAdvances(previous, current, response, progress, spacing) Then
                TryIntermediateCompression = True: Exit Function
            End If
        End If
    End If
    solver.DiscardStep
End Function

' Число проб и принятых состояний по промежуточной мере сжатия для протокола сходимости.
Friend Property Get MaterialAdvanceDetails() As String
    If mMaterialAdvanceProbes > 0 Then
        Dim caption As String: caption = "проб по мере сжатия после отказа дуги: "
        If mPrioritizeNearLimitCompression Then caption = "проб по мере сжатия: "
        MaterialAdvanceDetails = caption & CStr(mMaterialAdvanceProbes) & "; принято полей: " & CStr(mMaterialAdvancePoints)
    End If
    If mRefinedEntryIndex > 0 Then MaterialAdvanceDetails = MaterialAdvanceDetails & " Проба уточнённой касательной после поля " & _
        CStr(mRefinedEntryIndex) & ", lambda " & CStr(mRefinedEntryLambda) & "."
    If mAxialSlabStart > 0 Then MaterialAdvanceDetails = MaterialAdvanceDetails & " Продольная поправка от поля " & _
        CStr(mAxialSlabStart) & " до поля " & CStr(mAxialSlabLast) & "."
End Property
' Восстанавливает принятые материальные состояния и продолжает от последних секущих в метрике сечения.
Friend Sub FollowSpatialTurn(ByVal solver As CCoupledNewtonSolver, ByRef offset() As Double, ByRef direction() As Double, _
        ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal policy As CCoupledSearchAccuracy, _
        ByVal budget As CCoupledWallBudget, ByVal maximum As Double, ByVal iterations As Long, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal screenTurn As Boolean, ByRef deferred As Boolean, _
        Optional ByVal reduceFirstStep As Boolean = False, Optional ByVal verifyInitialLoad As Boolean = False, _
        Optional ByVal keepAcceptedFields As Boolean = False)
    Set mBudget = budget: Set mAccuracy = policy
    Set mFields = New Collection: Set mTrace = New CCoupledLoadTrace
    mOffset = offset: mDirection = direction: mMaxLambda = maximum: mIterations = iterations
    mAbsolute = absoluteTolerance: mRelative = relativeTolerance: mBandFloor = 1# - policy.MaterialStrainRelativeTolerance
    mTrackPrior = True: mUseIncomingSecant = Not reduceFirstStep
    solver.UseSufficientMinimaxCorrection mAllowSufficientMinimax
    Dim firstConcrete As Double, lastConcrete As Double, firstSteel As Double, lastSteel As Double
    Dim hasFirst As Boolean, hasLast As Boolean
    If fields.Count < 3 Or fields.Count <> trace.Count Then Exit Sub
    Dim i As Long, fraction As Double, factor As Double, field() As Double, older() As Double, previous() As Double
    Dim current() As Double, forces() As Double, use As Double, priorUse As Double, oldLoad As Double, priorLoad As Double, at As Double
    Dim previousFraction As Double, checkedAsGiven As Boolean
    For i = 1 To fields.Count
        trace.ReadPoint i, fraction, factor: field = fields(i)
        If verifyInitialLoad And Not mDesign And previousFraction = 1# And fraction = 1# And at < 1# And factor > 1# Then
            CheckDesignLoad solver, current, field, at, factor
            If mDesign Then mVerifiedDesignIndex = i
        End If
        If Not ReplayPoint(solver, field, fraction, factor, checkedAsGiven) Then Exit Sub
        If keepAcceptedFields And Not checkedAsGiven Then solver.DiscardStep: Exit Sub
        If i > 2 Then older = previous: oldLoad = priorLoad
        If i > 1 Then previous = current: priorLoad = at: priorUse = use
        solver.CopyTrial current, forces: at = factor: use = solver.GoverningMaterialUse(False)
        AcceptOrdinary solver, current, forces, fraction, factor
        previousFraction = fraction
        If screenTurn Then
            If i = fields.Count - 2 Then hasFirst = AcceptedTurnUse(solver, firstConcrete, firstSteel)
            If i = fields.Count Then hasLast = AcceptedTurnUse(solver, lastConcrete, lastSteel)
        End If
    Next i
    If screenTurn Then
        deferred = True
        If Not hasFirst Or Not hasLast Then Exit Sub
        If lastConcrete >= 1# Or lastSteel >= 1# Then Exit Sub
        If lastConcrete <= firstConcrete Then Exit Sub
        ' Сравнение темпов расходования оставшегося запаса за два принятых приращения после минимума.
        If (lastConcrete - firstConcrete) * (1# - lastSteel) <= _
                (lastSteel - firstSteel) * (1# - lastConcrete) Then Exit Sub
        deferred = False
    End If
    If mUseAxialSlab And Not mAccuracy.StopAfterFirstPeak Then
        ContinueByAxialSlab solver, older, previous, current, oldLoad, priorLoad, at, priorUse, use
        If HasForwardPeak Or mLimitLambda > 0# Or mBudget.IsExpired Then Exit Sub
    End If
    If mUseSmallRebound Then
        Dim startCount As Long: startCount = mFields.Count
        ContinueByDistributedCompression solver, mOffset, mDirection, older, previous, current, oldLoad, priorLoad, at, priorUse, use
        If HasForwardPeak Or mLimitLambda > 0# Or mBudget.IsExpired Then Exit Sub
        If mFields.Count > startCount Then ContinueByOutgoingTangent solver
        Exit Sub
    End If
    If mForecastOnRebound Then solver.UseQuadratureGuideCorrector ordinaryTurn:=True
    Dim peakAtTurn As Double: peakAtTurn = mPeak
    AdvanceOrdinary solver, mOffset, mDirection, older, previous, current, oldLoad, priorLoad, at, priorUse, use, mPeak
    If mForecastOnRebound Then ResumeCompressionForecast solver, peakAtTurn
End Sub

' Уточняет окрестность вершины и полностью пересчитывает последующую ветвь с принятой на каждом шаге историей.
Friend Sub RefinePriorPeak(ByRef offset() As Double, ByRef direction() As Double, ByVal history As Collection, ByVal original As CCoupledLoadTrace, _
        ByVal reference As CCoupledNewtonSolver, ByVal ordinary As CCoupledNewtonSolver, ByVal policy As CCoupledSearchAccuracy, _
        ByVal budget As CCoupledWallBudget, ByVal maximum As Double, ByVal iterations As Long, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByRef peakError As Double, ByRef detail As String, ByVal subdivisions As Long, _
        Optional ByVal otherPeak As Double = 0#, Optional ByVal otherError As Double = 0#, _
        Optional ByVal common As Collection = Nothing, Optional ByVal useCompressionPeak As Boolean = False, _
        Optional ByVal useSavedPeakPlanes As Boolean = False)
    Dim eventIndex As Long
    Set mBudget = budget: Set mAccuracy = policy: Set mFields = New Collection: Set mTrace = New CCoupledLoadTrace
    mTrackPrior = True: mBandFloor = 1# - policy.MaterialStrainRelativeTolerance
    mMaxLambda = maximum: mIterations = iterations: mAbsolute = absoluteTolerance: mRelative = relativeTolerance
    mOffset = offset: mDirection = direction: reference.SetWallBudget budget: ordinary.SetWallBudget budget
    Dim top As Double, fraction As Double, factor As Double, peak As Long, i As Long, j As Long
    For i = 1 To original.Count
        original.ReadPoint i, fraction, factor
        If fraction = 1# And factor > top Then top = factor: peak = i
    Next i
    If peak < 3 Then detail = "Нет входящего плеча у максимума.": Exit Sub
    Dim terminalInput As Boolean: terminalInput = (peak = original.Count)
    Dim shoulder As Long: shoulder = peak + 1
    If terminalInput Then shoulder = peak
    Dim field() As Double, actual() As Double, current() As Double, center(0 To 2) As Double
    Dim point As Long, side As Long, limit As Double, currentFactor As Double
    Dim reuse As Boolean, witness As Variant, acceptedPrefix As CCoupledASDHistoryCheckpoint
    If Not common Is Nothing Then
        If common.Count >= 3 Then
            Dim sharedFields As Collection, sharedTrace As CCoupledLoadTrace
            Set sharedFields = common(1): Set sharedTrace = common(2)
            If (sharedFields Is history) And (sharedTrace Is original) Then
                witness = common(3)
                reuse = (witness(0) = peak)
                If common.Count = 4 Then Set acceptedPrefix = common(4)
            End If
        End If
    End If
    If reuse Then
        If mBudget.IsExpired Then detail = "Время повторной проверки истекло.": Exit Sub
        If Not ordinary.TryRestoreASDHistory(acceptedPrefix, history, peak - 1) Then
            If Not ordinary.ReplayAcceptedFields(history, peak - 1) Then
                detail = "Не восстановлен проверенный префикс."
                Exit Sub
            End If
        End If
        For i = 1 To peak - 1
            original.ReadPoint i, fraction, factor
            field = history(i): mFields.Add field: mTrace.Add fraction, factor
        Next i
        current = field: currentFactor = factor: mLoad = witness(9)
        mPeak = witness(10): mPeakIndex = witness(11)
        If mPeakIndex > 0 Then mPeakActual = witness(12)
        point = witness(1): side = witness(2): limit = witness(3)
        center(0) = witness(4): center(1) = witness(5): center(2) = witness(6)
        mVerifiedDesignIndex = witness(7): mDesign = witness(8)

    Else
        Dim exactPrefix As Boolean: exactPrefix = True
        Dim checkedAsGiven As Boolean
        For i = 1 To peak - 1
            original.ReadPoint i, fraction, factor: field = history(i)
            If i > 1 And fraction = 1# And currentFactor < 1# And factor > 1# And Not mDesign Then
                Dim previousFraction As Double, previousFactor As Double
                original.ReadPoint i - 1, previousFraction, previousFactor
                If previousFraction = 1# Then
                    CheckDesignLoad ordinary, current, field, previousFactor, factor
                    If mDesign Then mVerifiedDesignIndex = i
                End If
            End If
            If Not ReplayPoint(ordinary, field, fraction, factor, checkedAsGiven) Then
                detail = "История левого плеча не воспроизведена."
                Exit Sub
            End If
            exactPrefix = exactPrefix And checkedAsGiven
            ordinary.CopyTrial current, actual: currentFactor = factor
            AcceptOrdinary ordinary, current, actual, fraction, factor
        Next i
        If exactPrefix Then
            If Not reference.ReplayAcceptedFields(history, peak - 1) Then
                detail = "Материал проверенного префикса не воспроизведён."
                Exit Sub
            End If

        Else
            For i = 1 To peak - 1
                original.ReadPoint i, fraction, factor: field = history(i)
                If Not ReplayPoint(reference, field, fraction, factor) Then
                    detail = "Исходная история не воспроизведена."
                    Exit Sub
                End If
                reference.AcceptStep
            Next i
        End If
        For i = peak To shoulder
            original.ReadPoint i, fraction, factor: field = history(i)
            If Not ReplayPoint(reference, field, fraction, factor) Then
                detail = "Исходное плечо не воспроизведено."
                Exit Sub
            End If
            reference.AcceptStep
            If i = peak Then
                If terminalInput Then
                    Dim terminalUse As Double, terminalKind As ECoupledPhysicalLimitKind
                    terminalUse = reference.GoverningMaterialUse(True, criticalKind:=terminalKind)
                    If terminalKind <> cplConcreteCompression Or Not mAccuracy.IsMaterialStrainLocalized(terminalUse) Then
                        detail = "Последнее поле не подтверждает материальную границу сжатия."
                        Exit Sub
                    End If
                End If
                If Not reference.TrySelectASDCompressionControl(point, side, center(1), limit) Then
                    detail = "Отсутствует активное сжатие."
                    Exit Sub
                End If
                If Not ordinary.TryReadAcceptedASDCompression(point, side, center(0)) Then
                    detail = "Не прочитано сжатие на левом плече."
                    Exit Sub
                End If
            ElseIf Not reference.TryReadAcceptedASDCompression(point, side, center(2)) Then
                detail = "Не прочитано сжатие на правом плече."
                Exit Sub
            End If
        Next i

        If exactPrefix And Not common Is Nothing Then
            If common.Count = 0 Then
                Dim savedPeakActual As Variant
                If mPeakIndex > 0 Then savedPeakActual = mPeakActual
                common.Add history: common.Add original
                common.Add Array(peak, point, side, limit, center(0), center(1), center(2), mVerifiedDesignIndex, mDesign, mLoad, _
                                 mPeak, mPeakIndex, savedPeakActual)
                Set acceptedPrefix = ordinary.CaptureASDHistory
                If Not acceptedPrefix Is Nothing Then common.Add acceptedPrefix
            End If
        End If
    End If
    Dim initial() As Double, finish() As Double, change() As Double, prediction() As Double, goal() As Double, projection() As Double, seed As Variant
    Dim leftLoad As Double, rightLoad As Double, guess As Double, reached As Double, coordinate As Double, spacing As Double
    Dim target As Double, measure As Double, progress As Double, relative As Double, absolute As Double, before As Double, use As Double
    Dim part As Long, pieces As Long, measured As Boolean, solved As Boolean, trialPoint As Long, trialSide As Long, steel As Double, kind As ECoupledPhysicalLimitKind
    Dim lastLoad As Double, uncertainty As Double, previous() As Double
    Dim incoming As Double, forward As Double, ratio As Double, guideWidth As Double
    Dim useSavedPlanes As Boolean
    ' Близкий к материальному окончанию максимум уточняется на плоскостях принятой траектории.
    useSavedPlanes = useSavedPeakPlanes Or terminalInput Or (center(1) <= center(0) And Not useCompressionPeak)
    For i = peak To history.Count
        eventIndex = i: initial = history(i - 1): finish = history(i)
        original.ReadPoint i - 1, fraction, leftLoad: original.ReadPoint i, fraction, rightLoad
        If fraction <> 1# Then detail = "Неполная постоянная часть после вершины.": Exit Sub
        change = finish: For j = 1 To UBound(change): change(j) = finish(j) - initial(j): Next j
        pieces = 1: If i <= peak + 1 Then pieces = subdivisions
        If Not ordinary.SelectSpatialDirectionControl(initial, finish, change, projection, coordinate, guideWidth) Then detail = "Вырожденное направление.": Exit Sub
        spacing = guideWidth / pieces
        Dim phaseTarget As Double: phaseTarget = coordinate
        For part = 1 To pieces
            progress = part / pieces: before = ordinary.GoverningMaterialUse(True): measured = False
            goal = current: prediction = current
            For j = 1 To UBound(current)
                If pieces > 1 Then goal(j) = initial(j) + progress * change(j) Else goal(j) = current(j) + change(j)
            Next j
            guess = currentFactor + rightLoad - leftLoad
            absolute = mAbsolute: relative = mRelative
            If pieces > 1 Then
                absolute = mAbsolute / 2#: relative = mRelative / 2#: guess = leftLoad + progress * (rightLoad - leftLoad)
                target = center(i - peak) + progress * (center(i - peak + 1) - center(i - peak))
                If Not ordinary.TryReadAcceptedASDCompression(point, side, measure) Then detail = "Не прочитано принятое сжатие.": Exit Sub
                measured = (Not useSavedPlanes And center(i - peak + 1) > center(i - peak) And target > measure)
            End If
            If measured Then
                seed = goal
                solved = ordinary.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, guess, reached, absolute, relative, mIterations, initialField:=seed, minimizeMaximum:=True)
                If Not solved And lastLoad > 0# Then
                    incoming = 0#: forward = 0#
                    For j = 1 To UBound(current)
                        incoming = incoming + projection(j) * (current(j) - previous(j))
                        forward = forward + projection(j) * (goal(j) - current(j))
                    Next j
                    If incoming > 0# And forward > 0# Then
                        ratio = forward / incoming
                        For j = 1 To UBound(current): prediction(j) = current(j) + ratio * (current(j) - previous(j)): Next j
                        seed = prediction: guess = currentFactor + ratio * (currentFactor - lastLoad)
                        solved = ordinary.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, guess, reached, absolute, relative, mIterations, initialField:=seed, minimizeMaximum:=True)
                    End If
                End If
            Else
                If useSavedPlanes Then
                    coordinate = phaseTarget - (1# - progress) * guideWidth
                    For j = 1 To UBound(goal): goal(j) = initial(j) + progress * change(j): Next j
                    guess = leftLoad + progress * (rightLoad - leftLoad)
                    solved = TryRefineSavedPlane(ordinary, projection, coordinate, previous, current, goal, _
                        lastLoad, currentFactor, guess, spacing, reached, pieces > 1)
                Else
                    coordinate = 0#
                    For j = 1 To UBound(current): coordinate = coordinate + projection(j) * goal(j): Next j
                    solved = ordinary.TryGuidedEquilibrium(mOffset, mDirection, projection, coordinate, guess, reached, goal, spacing, absolute, relative, mIterations)
                    If Not solved And pieces = 1 Then solved = ordinary.TryGuidedEquilibrium(mOffset, mDirection, projection, coordinate, rightLoad, reached, finish, spacing, absolute, relative, mIterations)
                End If
            End If
            If Not solved Then
                detail = "Нет равновесия при уточнении, часть " & CStr(part) & "."
                If useSavedPlanes Then detail = "Нет равновесия при уточнении поля " & CStr(i) & ", часть " & CStr(part) & "."
                Exit Sub
            End If
            If Not AdmissibleContinuationTrial(ordinary, reached, use) Then
                ordinary.CopyTrial prediction, actual
                If use > 1# And reached > 0# And reached <= mMaxLambda Then
                    If LocateCrossing(ordinary, previous, current, lastLoad, currentFactor, before, prediction, reached, use) Then
                        ordinary.CopyTrial prediction, actual
                        AcceptOrdinary ordinary, prediction, actual, 1#, reached
                        mLimitLambda = reached: detail = "Материальное окончание при локализации пересечения.": Exit Sub
                    End If
                End If
                detail = "Не локализовано первое ограничение материала.": Exit Sub
            End If
            ordinary.CopyTrial prediction, actual
            If reached > mPeak Then
                peakError = -1#
                If measured And useCompressionPeak And i = peak And part = pieces Then
                    Dim incomingField() As Double: incomingField = history(peak - 2)
                    If Not RefineCompressionPeak(ordinary, point, side, incomingField, absolute, relative, _
                            otherPeak, otherError, reached, peakError, use) Then
                        detail = "Не подтверждена чувствительность вершины при заданном сжатии."
                        Exit Sub
                    End If
                    ordinary.CopyTrial prediction, actual
                ElseIf measured Then
                    If i = peak And part = pieces Then
                        Dim phaseBefore() As Double, phaseAfter() As Double, phaseError As Double
                        phaseBefore = history(peak - 2): phaseAfter = history(peak - 1)
                        Dim lastEstimate As Variant
                        lastEstimate = Empty
                        Dim hasPhase As Boolean
                        hasPhase = ordinary.TryPeakSecantUncertainty(phaseBefore, phaseAfter, mAbsolute, phaseError, lastEstimate, componentwise:=True)
                        If IsEmpty(lastEstimate) Then
                            If Not ordinary.TrialLambdaUncertainty(mAbsolute, 0#, uncertainty, componentwise:=True) Then detail = "Не оценена чувствительность в вершине.": Exit Sub
                        ElseIf lastEstimate < 0# Then
                            detail = "Не оценена чувствительность в вершине.": Exit Sub
                        Else
                            uncertainty = lastEstimate
                        End If
                        If hasPhase Then

                            uncertainty = phaseError
                        End If
                        Dim controlAllowance As Double, adjusted As Double, adjustedError As Double
                        Dim originalPeak As Double, correctedPeak As Boolean
                        originalPeak = reached: correctedPeak = False
                        controlAllowance = 0.5 * mAccuracy.PeakTolerance(originalPeak)
                        If otherPeak > 0# Then
                            controlAllowance = mAccuracy.PeakTolerance(GeomMin(otherPeak, originalPeak)) - otherError - Abs(otherPeak - originalPeak)
                        End If
                        If controlAllowance > 0# And uncertainty > controlAllowance Then
                            If ordinary.TryRefineASDPrincipalPeak(mOffset, mDirection, previous, current, prediction, currentFactor, _
                                    originalPeak, controlAllowance, mAbsolute, mRelative, mIterations, adjusted, adjustedError) Then
                                If ordinary.TryPeakSecantUncertainty(phaseBefore, phaseAfter, mAbsolute, phaseError, componentwise:=True) Then
                                    If phaseError + Abs(adjusted - originalPeak) <= controlAllowance Then
                                        If AdmissibleContinuationTrial(ordinary, adjusted, use) Then

                                            reached = adjusted: uncertainty = phaseError: correctedPeak = True
                                            ordinary.CopyTrial prediction, actual
                                        End If
                                    End If
                                End If
                            End If
                            If Not correctedPeak Then
                                seed = prediction
                                If Not ordinary.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, originalPeak, reached, _
                                        absolute, relative, mIterations, initialField:=seed, checkSeed:=True) Then
                                    detail = "Исходное поле пика не воспроизвелось."
                                    Exit Sub
                                End If

                            End If
                        End If
                    ElseIf Not ordinary.TrialLambdaUncertainty(mAbsolute, 0#, uncertainty, componentwise:=True) Then
                        detail = "Не оценена чувствительность в вершине.": Exit Sub
                    ElseIf i > peak And lastLoad > 0# Then
                        Dim directionEstimate As Double
                        If TryShiftedPeakPhase(ordinary, previous, current, prediction, uncertainty, directionEstimate) Then
                            uncertainty = directionEstimate
                            mSpatialPeakIndex = mFields.Count + 1
                        End If
                    End If
                    peakError = uncertainty
                    Dim allowance As Double
                    If otherPeak > 0# Then allowance = mAccuracy.PeakTolerance(GeomMin(reached, otherPeak)) - Abs(reached - otherPeak) - otherError
                    If otherPeak > 0# And uncertainty > allowance And i = peak And part = pieces Then
                        If allowance <= 0# Then detail = "Расхождение независимых проходов исчерпало допуск.": Exit Sub
                        Dim originPeak() As Double, originalFactor As Double, correction() As Double
                        Dim weakNorm As Double, nextNorm As Double, checking() As Double, stepFraction As Double
                        Dim trialField() As Double, trialFactor As Double, trialError As Double, radius As Double
                        originPeak = prediction: originalFactor = reached
                        radius = ordinary.SpatialFieldDistance(current, originPeak)
                        solved = False
                        If ordinary.PeakResidualDirection(point, side, target, correction, weakNorm) Then
                            stepFraction = 1#
                            Do While stepFraction >= 1# / 512#
                                trialField = originPeak
                                For j = 1 To UBound(trialField)
                                    trialField(j) = originPeak(j) + stepFraction * correction(j)
                                Next j
                                trialFactor = originalFactor + stepFraction * correction(UBound(correction))
                                If ordinary.SpatialFieldDistance(originPeak, trialField) < radius And trialFactor > currentFactor Then
                                    seed = trialField
                                    If ordinary.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, trialFactor, reached, _
                                            absolute, relative, mIterations, initialField:=seed, checkSeed:=True) Then
                                        nextNorm = 0#
                                        If ordinary.PeakResidualDirection(point, side, target, checking, nextNorm) Then
                                            If nextNorm < weakNorm And ordinary.TrialLambdaUncertainty(mAbsolute, 0#, trialError, componentwise:=True) Then
                                                If trialError + Abs(otherPeak - reached) + otherError <= mAccuracy.PeakTolerance(GeomMin(reached, otherPeak)) Then
                                                    If AdmissibleContinuationTrial(ordinary, reached, use) Then
                                                        peakError = trialError: solved = True: Exit Do
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                                stepFraction = 0.5 * stepFraction
                            Loop
                        End If
                        If Not solved Then
                            seed = originPeak
                            If Not ordinary.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, originalFactor, reached, _
                                    absolute, relative, mIterations, initialField:=seed, checkSeed:=True) Then detail = "Исходная вершина не воспроизвелась.": Exit Sub
                            peakError = uncertainty
                        End If
                        If Not AdmissibleContinuationTrial(ordinary, reached, use) Then detail = "Уточнённая вершина выходит за ограничения материала.": Exit Sub
                        ordinary.CopyTrial prediction, actual
                    End If
                ElseIf useSavedPlanes Then
                    If Not ordinary.TrialLambdaUncertainty(mAbsolute, 0#, uncertainty, componentwise:=True) Then
                        detail = "Не оценена чувствительность пика при пространственной мере."
                        Exit Sub
                    End If
                    peakError = uncertainty
                End If
            End If
            If mAccuracy.IsMaterialStrainLocalized(use) And use > before Then
                Dim accepted As Variant: accepted = prediction
                If LocateCompression(ordinary, mOffset, mDirection, previous, current, lastLoad, currentFactor, 0#, before, 0#, reached, accepted, reached, use) Then
                    ordinary.CopyTrial prediction, actual
                    AcceptOrdinary ordinary, prediction, actual, 1#, reached: mLimitLambda = reached: detail = "Материальное окончание.": Exit Sub
                End If
                detail = "Точность нагрузки на границе материала не подтверждена.": Exit Sub
            End If
            previous = current: lastLoad = currentFactor: current = prediction: currentFactor = reached
            AcceptOrdinary ordinary, current, actual, 1#, reached
        Next part
    Next i
    If useSavedPeakPlanes Then
        If CompleteMaterialFromSavedPlanes(ordinary, previous, current, lastLoad, currentFactor, before) Then
            detail = "Материальное окончание на пространственном продолжении."
            Exit Sub
        End If
    End If
    detail = "Достигнут конец направляющей до подтверждения деформации."
End Sub

' Сопоставляет две вершины по одной выбранной мере сжатия и сохраняет действующий допуск нагрузки.
Private Function RefineCompressionPeak(ByVal solver As CCoupledNewtonSolver, ByVal point As Long, ByVal side As Long, _
        ByRef incoming() As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal otherPeak As Double, ByVal otherError As Double, ByRef factor As Double, ByRef uncertainty As Double, _
        ByRef utilization As Double) As Boolean
    If Not solver.CompressionPeakUncertainty(mAbsolute, uncertainty) Then Exit Function
    If otherPeak > 0# Then
        Dim allowance As Double
        allowance = mAccuracy.PeakTolerance(GeomMin(factor, otherPeak)) - Abs(factor - otherPeak) - otherError
        If allowance > 0# And allowance < uncertainty Then
            If Not solver.TryPolishASDCompressionPeak(mOffset, mDirection, point, side, incoming, mMaxLambda, _
                    absoluteTolerance, relativeTolerance, mIterations, factor) Then Exit Function
            If Not solver.CompressionPeakUncertainty(mAbsolute, uncertainty) Then Exit Function
        End If
    End If
    RefineCompressionPeak = AdmissibleContinuationTrial(solver, factor, utilization)
End Function

' Уточняет смену допустимости от одной принятой истории. Промежуточные пробы не фиксируются в материале.
Private Function LocateCrossing(ByVal solver As CCoupledNewtonSolver, ByRef previous() As Double, ByRef current() As Double, _
        ByVal last As Double, ByVal at As Double, ByVal before As Double, ByRef endpoint() As Double, ByRef factor As Double, ByVal upperUse As Double) As Boolean
    If before >= 1# Or upperUse <= 1# Then Exit Function
    Dim movement() As Double, projection() As Double, coord As Double, width As Double, i As Long
    movement = endpoint
    For i = 1 To UBound(current): movement(i) = endpoint(i) - current(i): Next i
    If Not solver.SelectSpatialDirectionControl(current, endpoint, movement, projection, coord, width) Then Exit Function
    Dim lo As Double, hi As Double, lowUse As Double, highUse As Double, aim As Double, part As Double
    Dim originalLoad As Double, guess As Double, reached As Double, field() As Double, actual() As Double, witness As Variant
    Dim use As Double, steel As Double, point As Long, kind As ECoupledPhysicalLimitKind, trial As Long
    lowUse = before: hi = 1#: highUse = upperUse: originalLoad = factor
    aim = 1# - 0.5 * mAccuracy.MaterialStrainRelativeTolerance
    For trial = 1 To mIterations
        If mBudget.IsExpired Or highUse <= lowUse Then Exit Function
        part = lo + (hi - lo) * GeomMax(0.1, GeomMin(0.9, (aim - lowUse) / (highUse - lowUse)))
        field = current
        For i = 1 To UBound(current): field(i) = current(i) + part * movement(i): Next i
        guess = at + part * (originalLoad - at)
        If Not solver.TryGuidedEquilibrium(mOffset, mDirection, projection, coord - (1# - part) * width, guess, reached, field, part * width, mAbsolute, mRelative, mIterations) Then Exit Function
        use = solver.GoverningMaterialUse(False, point, kind, steel)
        If reached <= 0# Or reached > mMaxLambda Then Exit Function
        If mAccuracy.IsMaterialStrainLocalized(use) And use > before Then
            If kind <> cplConcreteCompression Then Exit Function
            solver.CopyTrial field, actual: witness = field
            If LocateCompression(solver, mOffset, mDirection, previous, current, last, at, 0#, before, mPeak, factor, witness, reached, use) Then
                LocateCrossing = True: Exit Function
            End If
        End If
        If use > aim Then hi = part: highUse = use Else lo = part: lowUse = use
    Next trial
End Function

' Индекс правой границы участка, на котором отдельно решено исходное сочетание.
Friend Property Get VerifiedDesignIndex() As Long
    VerifiedDesignIndex = mVerifiedDesignIndex
End Property

' Возвращает фактические усилия и префикс состояния пика исключительно на материально завершённой ветви с двумя плечами.
Friend Function CopyPriorPeak(ByRef prefix As Collection, ByRef trace As CCoupledLoadTrace, ByRef actual() As Double) As Boolean
    If mLimitLambda <= 0# Or mPeakIndex <= 1 Or mPeakIndex >= mFields.Count Then Exit Function
    Dim i As Long, fraction As Double, left As Double, right As Double
    mTrace.ReadPoint mPeakIndex - 1, fraction, left
    If fraction <> 1# Or left >= mPeak Then Exit Function
    mTrace.ReadPoint mPeakIndex + 1, fraction, right
    If fraction <> 1# Or right >= mPeak Then Exit Function
    If mSpatialPeakIndex = mPeakIndex Then
        Dim peakField() As Double, rightField() As Double, advance As Double, j As Long
        peakField = mFields(mPeakIndex): rightField = mFields(mPeakIndex + 1)
        For j = 1 To UBound(mSpatialPeakPhase)
            advance = advance + mSpatialPeakPhase(j) * (rightField(j) - peakField(j))
        Next j
        If advance <= 0# Then Exit Function
    End If
    Set prefix = New Collection
    For i = 1 To mPeakIndex: prefix.Add mFields(i): Next i
    Set trace = mTrace.CopyPrefix(mPeakIndex): actual = mPeakActual: CopyPriorPeak = True
End Function

' Возвращает принятый материал перед собственным максимумом для независимого уточнения.
Friend Property Get PeakIncomingHistory() As CCoupledASDHistoryCheckpoint
    Set PeakIncomingHistory = mPeakIncomingHistory
End Property

' Восстанавливает подтверждённое принятое состояние вершины для подробных полей Results.
Friend Function RestoreRefinedPeak(ByVal solver As CCoupledNewtonSolver, ByVal prefix As Collection) As Boolean
    If mLimitLambda <= 0# Or prefix Is Nothing Then Exit Function
    RestoreRefinedPeak = solver.TryRestoreASDHistory(mRefinedPeakHistory, prefix, prefix.Count)
End Function

' Передаёт фабрику расчётных экземпляров на время продолжения принятой ветви.
Friend Sub SetForwardPeakContext(ByVal analysis As CCoupledSectionAnalysis, ByVal spec As CMaterialModelSpec, _
        Optional ByVal lowerBound As Double = 0#)
    Set mForwardAnalysis = analysis: Set mForwardSpec = spec: mForwardLowerBound = lowerBound
End Sub

' Сообщает о завершении ветви после проверенного пика и материального ограничения.
Friend Property Get HasForwardPeak() As Boolean
    HasForwardPeak = Not mForwardPeak Is Nothing
End Property

' Возвращает уточнённую ветвь и независимый решатель с принятой историей.
Friend Function CopyForwardPeak(ByRef branch As CCoupledASDGuidedContinuation, _
        ByRef producer As CCoupledNewtonSolver, ByRef errorBound As Double) As Boolean
    If mForwardPeak Is Nothing Then Exit Function
    Set branch = mForwardPeak: Set producer = mForwardProducer: errorBound = mForwardError
    CopyForwardPeak = True
End Function

' Начинает отдельную проверку вершины при малом остатке деформации сжатия.
Private Function TryForwardConcretePeak(ByVal solver As CCoupledNewtonSolver, ByVal factor As Double, _
        ByVal use As Double, ByVal priorUse As Double) As Boolean
    Const REMAINING_STEPS As Long = 10
    If HasForwardPeak Then TryForwardConcretePeak = True: Exit Function
    If mForwardAnalysis Is Nothing Or mPeakIncomingHistory Is Nothing Then Exit Function
    If mBudget.IsExpired Or factor <> mPeak Or mPeakIndex <> mFields.Count Then Exit Function
    If use <= priorUse Or use - mForwardAttemptedUse < mAccuracy.MaterialStrainRelativeTolerance Then Exit Function
    If 1# - use > REMAINING_STEPS * (use - priorUse) Then Exit Function
    Dim kind As ECoupledPhysicalLimitKind
    If solver.GoverningMaterialUse(True, criticalKind:=kind) <> use Or kind <> cplConcreteCompression Then Exit Function
    mForwardAttemptedUse = use
    TryForwardConcretePeak = mForwardAnalysis.TryConfirmForwardConcretePeak(mForwardSpec, Me, mOffset, mDirection, _
        mFields, mTrace, solver, mAccuracy, mMaxLambda, mIterations, GeomMax(factor, mForwardLowerBound), _
        mForwardPeak, mForwardProducer, mForwardError)
End Function

' Снимает принятую историю исходной вершины и проверяет правое плечо на отдельном решателе.
Friend Function ReadForwardDeclineWitness(ByVal original As CCoupledNewtonSolver, ByRef field() As Double) As Boolean
    If mForwardAnalysis Is Nothing Or mBudget.IsExpired Then Exit Function
    Dim checkpoint As CCoupledASDHistoryCheckpoint: Set checkpoint = original.CaptureASDHistory
    If checkpoint Is Nothing Then Exit Function
    ReadForwardDeclineWitness = mForwardAnalysis.ProbeConcreteForwardDecline(mForwardSpec, mOffset, mDirection, _
        mFields, mTrace, checkpoint, mAccuracy, mMaxLambda, mIterations, field)
End Function

' Уточняет спектральный переход и заново подтверждает нисходящую ветвь до ограничения сжатия.
Friend Function RefineInteriorPeak(ByVal solver As CCoupledNewtonSolver, ByRef offset() As Double, ByRef direction() As Double, _
        ByVal history As Collection, ByVal trace As CCoupledLoadTrace, ByVal source As CCoupledASDGuidedContinuation, _
        ByVal policy As CCoupledSearchAccuracy, ByVal budget As CCoupledWallBudget, ByVal maximum As Double, _
        ByVal iterations As Long, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal peakIndex As Long, ByVal priorMaximum As Double, ByRef errorBound As Double, _
        Optional ByRef checkedRightField As Variant, Optional ByVal unrefined As CCoupledNewtonSolver = Nothing) As Boolean
    If history Is Nothing Or trace Is Nothing Or source Is Nothing Then Exit Function
    If peakIndex < 5 Or history.Count <> trace.Count Or budget.IsExpired Then Exit Function
    Dim continueForward As Boolean: continueForward = (IsArray(checkedRightField) Or Not unrefined Is Nothing)
    If continueForward Then
        If peakIndex <> history.Count Then Exit Function
    Else
        If peakIndex >= history.Count Then Exit Function
    End If
    Dim checkpoint As CCoupledASDHistoryCheckpoint: Set checkpoint = source.PeakIncomingHistory
    If checkpoint Is Nothing Then Exit Function
    Set mBudget = budget: Set mAccuracy = policy: Set mFields = New Collection: Set mTrace = New CCoupledLoadTrace
    mTrackPrior = True: mBandFloor = 1# - policy.MaterialStrainRelativeTolerance
    mMaxLambda = maximum: mIterations = iterations: mAbsolute = absoluteTolerance: mRelative = relativeTolerance
    mOffset = offset: mDirection = direction: solver.SetWallBudget budget
    If Not PrepareInteriorPeakPrefix(solver, history, trace, peakIndex, source.VerifiedDesignIndex, checkpoint) Then Exit Function

    Dim fraction As Double, oldLoad As Double, top As Double, replacement As Double
    Dim older() As Double, prior() As Double, existing() As Double, field() As Double, actual() As Double
    Dim matrix() As Double, residual() As Double, peakError As Double, originalError As Double, secantError As Double
    trace.ReadPoint peakIndex - 1, fraction, oldLoad
    If fraction <> 1# Then Exit Function
    trace.ReadPoint peakIndex, fraction, top
    If fraction <> 1# Then Exit Function
    older = history(peakIndex - 2): prior = history(peakIndex - 1): existing = history(peakIndex)
    If Not solver.TryRefineASDInteriorPeak(mOffset, mDirection, older, prior, existing, oldLoad, top, _
            0.9 * policy.PeakTolerance(top), mAbsolute, mRelative, mIterations, replacement, peakError, originalError) Then Exit Function
    If originalError <= 0# Or peakError <= 0# Or replacement <= mPeak Or replacement > mMaxLambda Then Exit Function
    Dim allowance As Double, previousUse As Double, uncertainty As Double, missedMaximum As Double
    allowance = policy.PeakTolerance(GeomMin(replacement, top))
    uncertainty = Abs(replacement - top) + originalError
    missedMaximum = GeomMax(0#, priorMaximum - replacement)
    If Not unrefined Is Nothing Then
        errorBound = uncertainty + peakError
        If errorBound + missedMaximum > allowance Then Exit Function ' Правая секущая может только увеличить итоговую оценку.
        If Not source.ReadForwardDeclineWitness(unrefined, existing) Then Exit Function
    ElseIf IsArray(checkedRightField) Then
        existing = checkedRightField
    Else
        existing = history(peakIndex + 1)
    End If
    If Not solver.CapturePeakEquations(matrix, residual) Then Exit Function
    If Not solver.TryEstimatePeakAtSecant(matrix, residual, prior, existing, mAbsolute, secantError) Then Exit Function
    errorBound = uncertainty + GeomMax(secantError, peakError)
    If errorBound + missedMaximum > allowance Then Exit Function
    solver.CopyTrial field, actual
    previousUse = solver.GoverningMaterialUse(False)
    AcceptOrdinary solver, field, actual, 1#, replacement
    Set mRefinedPeakHistory = solver.CaptureASDHistory

    If continueForward Then
        RefineInteriorPeak = ContinueFromRefinedPeak(solver, prior, field, oldLoad, replacement, previousUse, _
            priorMaximum, matrix, residual, uncertainty, peakError, allowance, errorBound)
    Else
        RefineInteriorPeak = ContinueInteriorPeakToLimit(solver, history, trace, peakIndex, replacement, previousUse, prior, _
            matrix, residual, peakError, uncertainty, allowance, priorMaximum, errorBound)
    End If
End Function

' Строит следующее равновесие по выходящей касательной и мере сжатия, используя только принятые поля.
Private Function ContinueFromRefinedPeak(ByVal solver As CCoupledNewtonSolver, ByRef prior() As Double, _
        ByRef current() As Double, ByVal last As Double, ByVal peak As Double, ByVal previousUse As Double, _
        ByVal priorMaximum As Double, ByRef matrix() As Double, ByRef residual() As Double, _
        ByVal uncertainty As Double, ByVal peakError As Double, ByVal allowance As Double, _
        ByRef errorBound As Double) As Boolean
    Dim currentLoad As Double: currentLoad = peak
    Dim point As Long, side As Long, governingPoint As Long, governingSide As Long, kind As ECoupledPhysicalLimitKind
    Dim found As Double, use As Double, steel As Double, field() As Double, actual() As Double, stepIndex As Long
    Dim secantError As Double, endUncertainty As Double, remainder As Double, terminal As Boolean
    Dim peakLeft() As Double: peakLeft = prior
    solver.UseJointSpectralTangent
    For stepIndex = 1 To MAX_TAIL_STEPS
        If mBudget.IsExpired Then Exit Function
        If Not TryForwardCompressionStep(solver, prior, current, last, currentLoad, previousUse, _
                field, found, point, side) Then Exit Function
        If found >= peak Then Exit Function
        solver.CopyTrial field, actual
        use = solver.GoverningMaterialUse(False, governingPoint, kind, steel, governingSide)
        If stepIndex = 1 Then
            If Not solver.TryEstimatePeakAtSecant(matrix, residual, peakLeft, field, mAbsolute, secantError) Then Exit Function
            errorBound = GeomMax(errorBound, uncertainty + GeomMax(secantError, peakError))
            If errorBound + GeomMax(0#, priorMaximum - peak) > allowance Then Exit Function
        End If
        terminal = False
        If mAccuracy.IsMaterialStrainLocalized(use) And kind = cplConcreteCompression And _
                point = governingPoint And side = governingSide Then
            remainder = Abs(found - currentLoad) * (1# - use) / (use - previousUse)
            terminal = solver.TrialLambdaUncertainty(mAbsolute, 0#, endUncertainty, componentwise:=True)
            terminal = terminal And endUncertainty + remainder <= mAccuracy.MaterialTolerance(found, found, verifiedDesignLoad:=mDesign)
        End If
        AcceptOrdinary solver, field, actual, 1#, found
        If terminal Then
            mLimitLambda = found: mLimitPoint = governingPoint: mLimitSide = governingSide: mUse = use
            mUncertainty = endUncertainty: mRemainder = remainder
            ContinueFromRefinedPeak = True
            Exit Function
        End If
        prior = current: current = field: last = currentLoad: currentLoad = found: previousUse = use
    Next stepIndex
End Function

' Проверяет один шаг от неуточнённой вершины без изменения продолжаемой ветви.
Friend Function ProbeForwardDecline(ByVal solver As CCoupledNewtonSolver, ByRef offset() As Double, _
        ByRef direction() As Double, ByVal history As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal checkpoint As CCoupledASDHistoryCheckpoint, ByVal policy As CCoupledSearchAccuracy, _
        ByVal budget As CCoupledWallBudget, ByVal maximum As Double, ByVal iterations As Long, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByRef rightField() As Double) As Boolean
    If history.Count < 5 Or budget.IsExpired Then Exit Function
    Set mFields = history: Set mTrace = trace: Set mAccuracy = policy: Set mBudget = budget
    mOffset = offset: mDirection = direction
    mMaxLambda = maximum: mIterations = iterations: mAbsolute = absoluteTolerance: mRelative = relativeTolerance
    solver.SetWallBudget budget
    Dim index As Long: index = history.Count
    If Not solver.TryRestoreASDHistory(checkpoint, history, index) Then Exit Function
    Dim fraction As Double, last As Double, at As Double, use As Double, prior() As Double, current() As Double
    Dim point As Long, side As Long, reached As Double
    trace.ReadPoint index - 1, fraction, last
    If fraction <> 1# Then Exit Function
    trace.ReadPoint index, fraction, at
    If fraction <> 1# Or last >= at Then Exit Function
    prior = history(index - 1): current = history(index)
    use = solver.GoverningMaterialUse(True)
    solver.UseJointSpectralTangent
    If Not TryForwardCompressionStep(solver, prior, current, last, at, use, rightField, reached, point, side, _
            checkDecline:=True) Then Exit Function
    solver.DiscardStep
    ProbeForwardDecline = (reached < at)
End Function

' Проверяет равновесную поправку на прогнозе выходящей касательной в пределах локального радиуса.
Private Function TryForwardCompressionStep(ByVal solver As CCoupledNewtonSolver, ByRef prior() As Double, _
        ByRef current() As Double, ByVal last As Double, ByVal currentLoad As Double, ByVal previousUse As Double, _
        ByRef field() As Double, ByRef found As Double, ByRef point As Long, _
        ByRef side As Long, Optional ByVal checkDecline As Boolean = False) As Boolean
    Dim historic As Double, limit As Double, slope As Double, width As Double, baseWidth As Double
    Dim target As Double, guess As Double, use As Double, steel As Double, distance As Double
    Dim motion() As Double, plane() As Double, prediction() As Double, actual() As Double, seed As Variant
    Dim cut As Long, degree As Long, solved As Boolean, accepted As Boolean
    Dim declineBelow As Double, stoppedAtSufficientDecline As Boolean
    If Not solver.TrySelectASDCompressionControl(point, side, historic, limit) Then Exit Function
    baseWidth = 2# * GeomMax(RecentAxialStep(solver), RecentFourSpatialSteps(solver))
    If baseWidth <= 0# Then Exit Function
    If Not solver.SelectOutgoingTangentControl(mOffset, mDirection, prior, current, last, currentLoad, motion, plane, slope) Then Exit Function
    For cut = 0 To 4
        If mBudget.IsExpired Then Exit Function
        width = baseWidth / (2# ^ cut)
        prediction = current
        For degree = 1 To UBound(prediction): prediction(degree) = current(degree) + width * motion(degree): Next degree
        If Not solver.TryReadFieldCompression(point, side, prediction, target) Then Exit Function
        target = GeomMin(target, (1# - 0.02 * mAccuracy.MaterialStrainRelativeTolerance) * limit)
        guess = currentLoad + width * slope
        If target > historic And guess > 0# And guess <= mMaxLambda Then
            seed = prediction: declineBelow = 0#
            If checkDecline Then declineBelow = currentLoad
SolveCompressionTrial:
            solved = solver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, guess, found, _
                mAbsolute, mRelative, GeomMin(mIterations, 22), initialField:=seed, minimizeMaximum:=True, _
                steelOrientation:=0, correctionRadius:=width, sufficientDeclineBelow:=declineBelow, _
                stoppedAtSufficientDecline:=stoppedAtSufficientDecline)
            If solved Then
                solver.CopyTrial field, actual
                use = solver.GoverningMaterialUse(False, steel:=steel)
                accepted = CheckedDirectedAdvance(solver, prior, current, field, found, distance, use)
                accepted = accepted And use > previousUse And steel <= 1# And distance <= 2# * width
            End If
            If accepted Then TryForwardCompressionStep = True: Exit Function
            If stoppedAtSufficientDecline And Not mBudget.IsExpired Then
                ' При отказе по материалу или направлению восстанавливает полный поиск на прежнем шаге.
                solver.DiscardStep: declineBelow = 0#
                GoTo SolveCompressionTrial
            End If
        End If
        solver.DiscardStep
    Next cut
End Function

' Копирует точный префикс нагрузки и при необходимости отдельно проверяет исходное сочетание.
Private Function PrepareInteriorPeakPrefix(ByVal solver As CCoupledNewtonSolver, ByVal history As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal peakIndex As Long, ByVal designIndex As Long, _
        ByVal checkpoint As CCoupledASDHistoryCheckpoint) As Boolean
    If designIndex > 0 And designIndex < peakIndex Then mDesign = True: mVerifiedDesignIndex = designIndex
    Dim i As Long, fraction As Double, factor As Double, leftFraction As Double, leftFactor As Double
    Dim leftField() As Double, rightField() As Double
    For i = 1 To peakIndex - 1
        trace.ReadPoint i, fraction, factor
        If Not mDesign And fraction = 1# Then
            If factor = 1# Then
                mDesign = True: mVerifiedDesignIndex = i
            ElseIf i > 1 And leftFraction = 1# And leftFactor < 1# And factor > 1# Then
                If Not solver.ReplayAcceptedFields(history, i - 1) Then Exit Function
                leftField = history(i - 1): rightField = history(i)
                CheckDesignLoad solver, leftField, rightField, leftFactor, factor
                If mDesign Then mVerifiedDesignIndex = i
                solver.DiscardStep
            End If
        End If
        mFields.Add history(i): mTrace.Add fraction, factor
        If fraction = 1# And factor > mPeak Then mPeak = factor: mPeakIndex = i
        leftFraction = fraction: leftFactor = factor
    Next i
    PrepareInteriorPeakPrefix = solver.TryRestoreASDHistory(checkpoint, history, peakIndex - 1)
End Function

' Решает правое плечо в окрестности ранее принятой ветви и проверяет физическое окончание.
Private Function ContinueInteriorPeakToLimit(ByVal solver As CCoupledNewtonSolver, ByVal history As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal peakIndex As Long, ByVal replacement As Double, ByVal previousUse As Double, _
        ByRef prior() As Double, ByRef matrix() As Double, ByRef residual() As Double, ByVal peakError As Double, _
        ByVal uncertainty As Double, ByVal allowance As Double, ByVal priorMaximum As Double, ByRef errorBound As Double) As Boolean
    Dim archived() As Double, older() As Double, field() As Double, actual() As Double, seed As Variant
    Dim oldUse As Double, limit As Double, target As Double, fraction As Double, factor As Double
    Dim point As Long, side As Long, governingPoint As Long, governingSide As Long, kind As ECoupledPhysicalLimitKind
    Dim materialUse As Double, steel As Double, distance As Double, found As Double, previousLoad As Double, secantError As Double
    Dim i As Long, stage As Long, success As Boolean
    previousLoad = replacement
    For i = peakIndex + 1 To history.Count
        If mBudget.IsExpired Then Exit Function
        If Not solver.TrySelectASDCompressionControl(point, side, oldUse, limit) Then Exit Function
        archived = history(i): older = history(i - 1)
        distance = solver.SpatialFieldDistance(older, archived)
        If Not solver.TryReadFieldCompression(point, side, archived, target) Then Exit Function
        If target <= oldUse Then Exit Function
        target = GeomMin(target, 0.9998 * limit)
        trace.ReadPoint i, fraction, factor
        If fraction <> 1# Then Exit Function
        seed = archived
        For stage = 1 To 3
            success = solver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, factor, found, _
                mAbsolute, mRelative, GeomMin(mIterations, 22), initialField:=seed, _
                minimizeMaximum:=(stage = 2), steelOrientation:=0, checkSeed:=(stage = 1), correctionRadius:=distance)
            If success Then
                solver.CopyTrial field, actual
                materialUse = solver.GoverningMaterialUse(False, governingPoint, kind, steel, governingSide)
                success = materialUse > previousUse And materialUse <= 1# And steel <= 1# And found > 0# And _
                    found <= mMaxLambda And solver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1#
                If success Then success = (solver.SpatialFieldDistance(archived, field) <= distance)
            End If
            If success Then Exit For
            solver.DiscardStep
        Next stage
        If Not success Or found >= replacement Then Exit Function
        If i = peakIndex + 1 Then
            If Not solver.TryEstimatePeakAtSecant(matrix, residual, prior, field, mAbsolute, secantError) Then Exit Function
            errorBound = GeomMax(errorBound, uncertainty + GeomMax(secantError, peakError))
            If errorBound + GeomMax(0#, priorMaximum - replacement) > allowance Then Exit Function
        End If
        Dim terminal As Boolean, endUncertainty As Double, remainder As Double
        terminal = False
        If mAccuracy.IsMaterialStrainLocalized(materialUse) And kind = cplConcreteCompression And _
                point = governingPoint And side = governingSide Then
            remainder = Abs(found - previousLoad) * (1# - materialUse) / (materialUse - previousUse)
            terminal = solver.TrialLambdaUncertainty(mAbsolute, 0#, endUncertainty, componentwise:=True)
            terminal = terminal And (endUncertainty + remainder <= mAccuracy.MaterialTolerance(found, found, verifiedDesignLoad:=mDesign))
        End If
        AcceptOrdinary solver, field, actual, 1#, found
        If terminal Then
            mLimitLambda = found: mLimitPoint = governingPoint: mLimitSide = governingSide: mUse = materialUse
            mUncertainty = endUncertainty: mRemainder = remainder
            ContinueInteriorPeakToLimit = True
            Exit Function
        End If
        previousUse = materialUse: previousLoad = found
    Next i
End Function

' Погрешность вершины на конечной границе состоит из силовой неопределённости и остатка до физического ограничения.
Friend Function TerminalPeakError(ByRef errorBound As Double, ByRef point As Long, ByRef side As Long) As Boolean
    If mLimitLambda <= 0# Or mLimitLambda <> mPeak Or mPeakIndex <> mFields.Count Then Exit Function
    If mLimitPoint <= 0 Or mUncertainty <= 0# Or mRemainder < 0# Then Exit Function
    errorBound = mUncertainty + mRemainder: point = mLimitPoint: side = mLimitSide
    TerminalPeakError = True
End Function

' Возвращает максимальное равновесие на материальной границе с подтверждённой остаточной неопределённостью.
Friend Function CopyTerminalMaximum(ByRef prefix As Collection, ByRef trace As CCoupledLoadTrace, ByRef actual() As Double, _
        ByRef errorBound As Double, ByRef point As Long, ByRef side As Long) As Boolean
    If Not TerminalPeakError(errorBound, point, side) Then Exit Function
    Set prefix = mFields: Set trace = mTrace: actual = mPeakActual
    CopyTerminalMaximum = True
End Function

Friend Function HasTerminalWitness(ByVal point As Long, ByVal side As Long) As Boolean
    HasTerminalWitness = (mLimitLambda > 0# And mLimitPoint = point And mLimitSide = side)
End Function


' Сопоставляет наблюдения на одном принятом материальном состоянии во всех трёх станциях.
Private Function AcceptedTurnUse(ByVal solver As CCoupledNewtonSolver, ByRef compression As Double, ByRef steel As Double) As Boolean
    Dim point As Long, station As Long, value As Double, limit As Double, governing As Double
    If Not solver.TrySelectASDCompressionControl(point, station, value, limit) Then Exit Function
    If limit <= 0# Then Exit Function
    compression = value / limit
    governing = solver.GoverningMaterialUse(True, steel:=steel)
    AcceptedTurnUse = (governing < 1# And compression >= 0# And steel >= 0#)
End Function


' Перед принятием спада проверяет более близкую ветвь на исходной материальной истории.
Private Function CheckMaterialTurn(ByVal solver As CCoupledNewtonSolver, ByRef baseLoad() As Double, _
        ByRef direction() As Double, ByRef previous() As Double, ByRef current() As Double, _
        ByVal previousLoad As Double, ByVal factor As Double, ByRef projection() As Double, _
        ByRef coordinate As Double, ByVal previousLength As Double, ByRef stepSize As Double, _
        ByRef found As Double, ByRef response() As Double, ByRef forces() As Double, _
        ByRef concrete As Double, ByRef steel As Double, ByRef point As Long, ByRef kind As Long) As Boolean
    CheckMaterialTurn = True
    If mBudget.IsExpired Or factor <= previousLoad Or factor - found <= factor - previousLoad Then Exit Function
    If Not solver.CompressionTrialCrossesPrincipal() Then Exit Function
    Dim spacing As Double: spacing = 0.25 * previousLength
    If spacing >= stepSize Then Exit Function
    Dim seed() As Double, corrected() As Double, actual() As Double, degree As Long, guess As Double
    Dim candidate As Double, displacement As Double, use As Double, bar As Double, witness As Long, mechanism As Long
    seed = current
    For degree = 1 To UBound(seed)
        seed(degree) = current(degree) + 0.25 * (current(degree) - previous(degree))
    Next degree
    guess = factor + 0.25 * (factor - previousLoad)
    solver.DiscardStep
    If solver.TryGuidedEquilibrium(baseLoad, direction, projection, coordinate - stepSize + spacing, _
            guess, candidate, seed, spacing, mAbsolute, 0.1 * mRelative, mIterations) Then
        solver.CopyTrial corrected, actual
        solver.ReadSpatialMaterialUtilization use, bar, witness, mechanism
        displacement = solver.SpatialFieldDistance(seed, corrected)
        If candidate > factor And candidate <= mMaxLambda And GeomMax(use, bar) <= 1# And displacement <= spacing Then
            coordinate = coordinate - stepSize + spacing
            found = candidate: response = corrected: forces = actual: stepSize = spacing
            concrete = use: steel = bar: point = witness: kind = mechanism

            Exit Function
        End If
    End If
    solver.DiscardStep
    Dim original As Double: original = found
    If mAccuracy.UsesDirectShearContinuation And mTrackPrior And Not mAccuracy.StopAfterFirstPeak Then
        CheckMaterialTurn = solver.TryRestoreGuidedEquilibrium(baseLoad, direction, projection, coordinate, original, response, mAbsolute, mRelative)
        If CheckMaterialTurn Then found = original
    Else
        CheckMaterialTurn = solver.TryGuidedEquilibrium(baseLoad, direction, projection, coordinate, original, found, _
                response, stepSize, mAbsolute, mRelative, mIterations, checkSeed:=True)
    End If
    If CheckMaterialTurn Then
        solver.CopyTrial response, forces
        solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
    End If

End Function


' -------------------- ДЛЯ ТЕСТОВ --------------------



' Уточняет предыдущий максимум после наблюдённого спада и заново решает следующее поле.
' Принятый префикс заменяется только после совместного подтверждения вершины и правого плеча.
Private Function CheckPeakAfterDecline(ByVal solver As CCoupledNewtonSolver, ByRef older() As Double, _
        ByRef previous() As Double, ByRef current() As Double, ByVal last As Double, ByRef at As Double, _
        ByRef peak As Double, ByRef currentUse As Double, ByRef projection() As Double, ByVal coordinate As Double, _
        ByVal spacing As Double, ByRef response() As Double, ByRef forces() As Double, ByRef found As Double, _
        ByRef concrete As Double, ByRef steel As Double, ByRef point As Long, ByRef kind As Long, _
        Optional ByVal exactMaterialRestore As Boolean = False) As Boolean
    CheckPeakAfterDecline = True
    If mBudget.IsExpired Or at < mPeak Or at <= last Or at - found <= at - last Or mFields.Count < 3 Then Exit Function
    If mAccuracy.UsesDirectShearContinuation And mTrackPrior And Not mAccuracy.StopAfterFirstPeak And Not mAccuracy.IsMaterialStrainLocalized(currentUse) And _
            Not mAccuracy.IsMaterialStrainLocalized(concrete) Then
        Exit Function
    End If
    Dim original As Double, candidate As Double, uncertainty As Double, corrected() As Double, peakActual() As Double
    If exactMaterialRestore And at - found <= mAccuracy.PeakTolerance(at) And Not mAccuracy.IsMaterialStrainLocalized(currentUse) Then
        Exit Function
    End If
    original = found
    Dim count As Long: count = mFields.Count
    If Not solver.ReplayAcceptedFields(mFields, count - 1) Then GoTo Restore
    If Not solver.TryRefineASDPrincipalPeak(mOffset, mDirection, older, previous, current, last, at, _
            0.5 * mAccuracy.PeakTolerance(at), mAbsolute, mRelative, mIterations, candidate, uncertainty) Then GoTo Restore
    If candidate > mMaxLambda Or candidate <= original Then GoTo Restore
    Dim correctedUse As Double, peakSteel As Double, peakPoint As Long, peakKind As Long
    solver.ReadSpatialMaterialUtilization correctedUse, peakSteel, peakPoint, peakKind
    solver.CopyTrial corrected, peakActual
    solver.AcceptStep
    If Not solver.TryGuidedEquilibrium(mOffset, mDirection, projection, coordinate, original, found, response, _
            spacing, mAbsolute, mRelative, mIterations) Then GoTo Restore
    If found >= candidate Then GoTo Restore
    If Not AdmissibleContinuationTrial(solver, found, concrete) Then GoTo Restore
    Dim rightField() As Double, rightActual() As Double, advance As Double, reference As Double
    solver.CopyTrial rightField, rightActual
    If Not solver.SpatialIncrementAdvances(previous, corrected, rightField, advance, reference) Then GoTo Restore
    If solver.SpatialFieldDistance(response, rightField) > spacing Then GoTo Restore

    Dim fraction As Double, load As Double, i As Long
    For i = 1 To count - 1
        mTrace.ReadPoint i, fraction, load
        If fraction = 1# And load > candidate Then GoTo Restore
    Next i
    mFields.Remove count: mFields.Add corrected
    Set mTrace = mTrace.CopyPrefix(count - 1): mTrace.Add 1#, candidate
    mPeak = candidate: mPeakIndex = count: mPeakActual = peakActual
    mCheckedPeakIndex = count: mCheckedPeakError = uncertainty

    at = candidate: current = corrected: peak = GeomMax(mPeak, candidate): currentUse = correctedUse
    response = rightField: forces = rightActual
    solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
    Exit Function
Restore:
    CheckPeakAfterDecline = False
    If Not solver.ReplayAcceptedFields(mFields, count) Then Exit Function
    If exactMaterialRestore Then
        If Not solver.TryRestoreGuidedEquilibrium(mOffset, mDirection, projection, coordinate, original, response, mAbsolute, mRelative) Then Exit Function
        found = original
    Else
        If Not solver.TryGuidedEquilibrium(mOffset, mDirection, projection, coordinate, original, found, response, _
                spacing, mAbsolute, mRelative, mIterations, checkSeed:=True) Then Exit Function
    End If
    solver.CopyTrial response, forces
    solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
    CheckPeakAfterDecline = True

End Function


' Ошибка измерена на входящей секущей исправленной вершины.
' Годится только та же целиком принятая ветвь до материального предела с обоими плечами.
Friend Function TryReadCheckedPeak(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByRef errorBound As Double, ByRef factor As Double) As Boolean
    If Not (fields Is mFields) Or Not (trace Is mTrace) Then Exit Function
    If mCheckedPeakIndex <> mPeakIndex Or mCheckedPeakError <= 0# Then Exit Function
    Dim prefix As Collection, peakTrace As CCoupledLoadTrace, actual() As Double
    If Not CopyPriorPeak(prefix, peakTrace, actual) Then Exit Function
    errorBound = mCheckedPeakError: factor = mPeak
    TryReadCheckedPeak = True
End Function


' Разрешает промежуточную меру материала и рост геометрического шага после сокращения на спаде.
Friend Sub UseShortenedDeclineControl()
    mUseShortenedDecline = True
End Sub

' При возобновившемся росте нагрузки у предела позволяет проверить цель сжатия перед пространственной дугой.
Friend Sub UseNearLimitCompressionPriority()
    mPrioritizeNearLimitCompression = True
End Sub

' Разрешает перейти от распределённого сжатия к выходящей касательной после малого разворота.
Friend Sub UseSmallReboundControl()
    mUseSmallRebound = True
End Sub

' Допускает смену секущей или материальной координаты по принятым состояниям после пика.
Friend Sub UseMaterialDirectedTurn()
    UseNearLimitCompressionPriority
    mMaterialDirectedTurn = True
End Sub

Friend Property Get MaterialTurnDetails() As String
    If mCompressionReboundField > 0 Then _
        MaterialTurnDetails = " Повторный рост нагрузки со сжатием на поле " & CStr(mCompressionReboundField) & "."
    If mTransverseEntry > 0 Then _
        MaterialTurnDetails = MaterialTurnDetails & " Управление по деформации хомута от поля " & CStr(mTransverseEntry) & "."
End Property

' Разрешает прогноз по сжатию при ослаблении роста нагрузки после разворота.
Friend Sub UseCompressionForecastOnRebound()
    UseMaterialDirectedTurn
    mForecastOnRebound = True
End Sub

' Применяет более длинную секущую после подтверждённого восстановления нагрузки.
Friend Sub UseRecoveredGrowthPrediction(ByVal refinedEntry As Boolean, Optional ByVal allowSufficientMinimax As Boolean = False, _
        Optional ByVal axialSlab As Boolean = False)
    mUseWidePrediction = True: mUseRefinedEntry = refinedEntry
    mAllowSufficientMinimax = allowSufficientMinimax: mUseAxialSlab = axialSlab
End Sub


' Меняет только уравнение для оценки чувствительности. Невязки и принятое поле сохраняются.
Private Function TryShiftedPeakPhase(ByVal solver As CCoupledNewtonSolver, ByRef previous() As Double, _
        ByRef current() As Double, ByRef trial() As Double, ByVal originalError As Double, ByRef estimate As Double) As Boolean
    Dim movement() As Double, phase() As Double, width As Double, coordinate As Double, advance As Double, i As Long
    movement = current
    For i = 1 To UBound(movement): movement(i) = current(i) - previous(i): Next i
    If Not solver.SelectSpatialDirectionControl(previous, current, movement, phase, coordinate, width) Then Exit Function
    For i = 1 To UBound(phase): advance = advance + phase(i) * (trial(i) - current(i)): Next i
    If advance <= 0# Then Exit Function
    If Not solver.TryPeakSecantUncertainty(previous, current, mAbsolute, estimate, componentwise:=True) Then Exit Function
    If estimate >= originalError Then Exit Function
    mSpatialPeakPhase = phase
    TryShiftedPeakPhase = True
End Function

' Корректирует поле в плоскости исходной траектории, учитывая принятую в этом разбиении историю.
Private Function TryRefineSavedPlane(ByVal solver As CCoupledNewtonSolver, ByRef phase() As Double, _
        ByVal coordinate As Double, ByRef previous() As Double, ByRef current() As Double, _
        ByRef original() As Double, ByVal last As Double, ByVal at As Double, ByVal originalLoad As Double, _
        ByVal width As Double, ByRef found As Double, ByVal nearPeak As Boolean) As Boolean
    Dim i As Long, mode As Long, start As Double, advance As Double, incoming As Double, amplitude As Double
    Dim seed() As Double, trial() As Double, actual() As Double, solved As Boolean
    start = 0#: incoming = 0#
    For i = 1 To UBound(current)
        start = start + phase(i) * current(i)
        If last > 0# Then incoming = incoming + phase(i) * (current(i) - previous(i))
    Next i
    advance = coordinate - start
    If advance <= 0# Then Exit Function
    Dim guess As Double
    If last > 0# Then
        seed = current
        Dim centeredLoad As Double, centered() As Double, prediction() As Double, predictedLoad As Double
        Dim recent As Double: recent = solver.SpatialFieldDistance(previous, current)
        solved = solver.TryGuidedEquilibrium(mOffset, mDirection, phase, start, at, centeredLoad, seed, width, _
            mAbsolute, mRelative, GeomMin(mIterations, 12), checkSeed:=True, refinedControl:=True)
        If Not solved Then
            solved = solver.TryGuidedEquilibrium(mOffset, mDirection, phase, start, at, centeredLoad, seed, width, _
                mAbsolute, mRelative, GeomMin(mIterations, 12), fullSectionCorrection:=True)
        End If
        If solved Then
            solver.CopyTrial centered, actual
            If solver.SpatialFieldDistance(current, centered) <= recent And solver.GoverningMaterialUse(False) <= 1# Then
                If solver.TryLinearGuidedPredictor(coordinate, centeredLoad, prediction, predictedLoad) Then
                    If solver.SpatialFieldDistance(centered, prediction) <= 3# * GeomMax(width, advance) Then
                        solved = solver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, predictedLoad, found, prediction, width, _
                            mAbsolute, mRelative, GeomMin(mIterations, 12), checkSeed:=True, refinedControl:=True)
                        If solved Then
                            solver.CopyTrial trial, actual
                            If solver.SpatialFieldDistance(current, trial) <= 2# * GeomMax(width, advance) Then
                                TryRefineSavedPlane = True
                                Exit Function
                            End If
                        End If
                    End If
                End If
            End If
        End If
    End If
    For mode = 1 To 4
        If mBudget.IsExpired Then Exit Function
        seed = original: guess = originalLoad
        If mode >= 3 And incoming > 0.1 * width Then
            amplitude = GeomMin(3#, advance / incoming)
            For i = 1 To UBound(seed): seed(i) = current(i) + amplitude * (current(i) - previous(i)): Next i
            guess = at + amplitude * (at - last)
        End If
        solved = solver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, found, seed, width, _
            mAbsolute, mRelative, GeomMin(mIterations, 12), checkSeed:=True, refinedControl:=True, fullSectionCorrection:=(mode Mod 2 = 0))
        If solved Then
            solver.CopyTrial trial, actual
            If solver.SpatialFieldDistance(current, trial) <= 2# * GeomMax(width, advance) Then
                TryRefineSavedPlane = True
                Exit Function
            End If
        End If
    Next mode
End Function

' Удаляет внутренние поля близкого к хорде монотонного участка, сохраняя исходную нагрузку и вершины.
Friend Sub ShortenQuadratureGuide(ByVal solver As CCoupledNewtonSolver, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal accuracy As Double, ByRef retained As Collection, ByRef resultTrace As CCoupledLoadTrace)
    Set retained = New Collection: Set resultTrace = New CCoupledLoadTrace
    Dim left As Long, right As Long, finish As Long, level As Double, firstLoad As Double
    left = 1: retained.Add fields(left): trace.ReadPoint left, level, firstLoad: resultTrace.Add level, firstLoad
    Do While left < fields.Count
        trace.ReadPoint left, level, firstLoad: finish = left + 1
        If level = 1# And firstLoad > 0# Then
            For right = left + 2 To GeomMin(fields.Count, left + GUIDE_PARTS)
                If Not GuideIntervalFits(solver, fields, trace, left, right, firstLoad, accuracy) Then Exit For
                finish = right
            Next right
        End If
        left = finish: retained.Add fields(left): trace.ReadPoint left, level, firstLoad: resultTrace.Add level, firstLoad
    Loop
End Sub

' Проверяет промежуточные поля относительно хорды в той же тензорной метрике, что используется корректором.
Private Function GuideIntervalFits(ByVal solver As CCoupledNewtonSolver, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal left As Long, ByVal right As Long, ByVal firstLoad As Double, ByVal accuracy As Double) As Boolean
    Dim fraction As Double, factor As Double, middleLoad As Double, priorLoad As Double, signValue As Double
    trace.ReadPoint right, fraction, factor
    If fraction <> 1# Or (GeomMin(factor, firstLoad) < 1# And GeomMax(factor, firstLoad) >= 1#) Then Exit Function
    Dim leftField() As Double, rightField() As Double, middleField() As Double, square As Double, a As Double, b As Double
    leftField = fields(left): rightField = fields(right): square = solver.SpatialFieldDistance(leftField, rightField) ^ 2
    If square <= 0# Then Exit Function
    Dim phase As Double, lastPhase As Double, i As Long
    priorLoad = firstLoad: signValue = Sgn(factor - firstLoad)
    For i = left + 1 To right - 1
        trace.ReadPoint i, fraction, middleLoad
        If fraction <> 1# Or signValue * (middleLoad - priorLoad) < 0# Or signValue * (factor - middleLoad) < 0# Or _
                (signValue = 0# And middleLoad <> firstLoad) Then Exit Function
        middleField = fields(i)
        a = solver.SpatialFieldDistance(leftField, middleField) ^ 2: b = solver.SpatialFieldDistance(rightField, middleField) ^ 2
        phase = (a + square - b) / (2# * square)
        If phase <= lastPhase Or phase >= 1# Or a - phase * phase * square > 0.0025 * square Then Exit Function ' Хорда допускает поперечное отклонение поля до 5% своей длины.
        If Abs(middleLoad - (firstLoad + phase * (factor - firstLoad))) > 0.1 * accuracy * GeomMax(1#, Abs(middleLoad)) Then Exit Function
        lastPhase = phase: priorLoad = middleLoad
    Next i
    GuideIntervalFits = True
End Function

' Использует только приращения опорной траектории. Каждая точка принимается после решения на целевой квадратуре.
Friend Sub FollowQuadratureGuide(ByVal solver As CCoupledNewtonSolver, ByVal path As CLoadPathVector, _
        ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal policy As CCoupledSearchAccuracy, _
        ByVal budget As CCoupledWallBudget, ByVal maximum As Double, ByVal iterations As Long, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double)
    Set mBudget = budget: Set mAccuracy = policy: Set mFields = New Collection: Set mTrace = New CCoupledLoadTrace
    mMaxLambda = maximum: mIterations = iterations: mAbsolute = absoluteTolerance: mRelative = relativeTolerance
    mBandFloor = 1# - policy.MaterialStrainRelativeTolerance
    path.Components mOffset, mDirection
    Dim i As Long, j As Long, fraction As Double, referenceFactor As Double, oldFraction As Double, oldReference As Double
    Dim guide() As Double, guidePrevious() As Double, anchor() As Double, previous() As Double, motion() As Double, actual() As Double, delta() As Double
    Dim factor As Double, reached As Double, use As Double, span As Double, share As Double, progressed As Double, guess As Double
    Dim stepAccepted As Boolean
    Dim priorAcceptedSpan As Double, acceptedSpan As Double, priorAcceptedUse As Double
    Dim firstShare As Double, initialCuts As Long
    firstShare = 1#
    Dim load(1 To 6) As Double, seed As Variant
    Dim protectedShare As Double, deferredShare As Double
    Dim shouldForecast As Boolean, unrestricted As Boolean, wasDeferred As Boolean
    Dim descendingSteps As Long, usedOnDescent As Boolean, descentEntry As Boolean, localPeak As Double
    Dim againstGuide As Boolean
    For i = 1 To fields.Count
        If budget.IsExpired Then Exit Sub
        trace.ReadPoint i, fraction, referenceFactor: guide = fields(i)
        If i < 3 Or fraction <> 1# Or oldFraction <> 1# Or referenceFactor = 0# Then
            For j = 1 To 6: load(j) = fraction * mOffset(j) + referenceFactor * mDirection(j): Next j
            seed = guide
            If Not solver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), mAbsolute, mRelative, mIterations, initialField:=seed) Then Exit Sub
            If solver.GoverningMaterialUse(False) > 1# Then Exit Sub
            If mFields.Count > 0 Then previous = anchor
            solver.CopyTrial anchor, actual
            descendingSteps = 0: usedOnDescent = False
            factor = referenceFactor: AcceptOrdinary solver, anchor, actual, fraction, factor
        Else
            delta = guide: motion = anchor
            For j = 1 To UBound(guide): delta(j) = guide(j) - guidePrevious(j): motion(j) = anchor(j) + delta(j): Next j
            span = solver.SpatialFieldDistance(anchor, motion)
            If span <= 0# Then Exit Sub
            progressed = 0#: share = firstShare
            firstShare = 1#: initialCuts = 0
            protectedShare = 0.125
            If share < 1# Then protectedShare = GeomMax(protectedShare, share)
            deferredShare = 0#: unrestricted = False
            localPeak = BestLambda
            descentEntry = False: againstGuide = False
            If mAdaptiveGuideRecovery And descendingSteps >= 2 And Not usedOnDescent And localPeak > 0# Then
                descentEntry = (localPeak - factor > mAccuracy.PeakTolerance(localPeak))
                If descentEntry Then usedOnDescent = True
            End If
            Do While progressed < 1# - 0.000000000001
                If share < GeomMin(1# / 64#, 1# - progressed) Then
                    If deferredShare <= 0# Or unrestricted Then Exit Do
                    share = deferredShare: unrestricted = True: deferredShare = 0#
                End If
                If budget.IsExpired Then Exit Sub
                share = GeomMin(share, 1# - progressed): guess = GeomMax(0#, factor + share * (referenceFactor - oldReference))
                stepAccepted = False
                wasDeferred = False
                shouldForecast = descentEntry And (progressed = 0# Or againstGuide) And Not unrestricted And _
                    share > protectedShare
                If Not budget.IsExpired Then
                    stepAccepted = TryQuadratureGuideStep(solver, anchor, previous, delta, share, span, guess, motion, actual, reached, use, _
                        shouldForecast, wasDeferred)
                    If wasDeferred And Not stepAccepted Then deferredShare = GeomMax(deferredShare, share)
                End If
                If stepAccepted Then
                    acceptedSpan = solver.SpatialFieldDistance(anchor, motion)
                    againstGuide = (reached - factor) * (referenceFactor - oldReference) < 0#
                    If reached < factor Then
                        descendingSteps = descendingSteps + 1
                    Else
                        descendingSteps = 0: usedOnDescent = False
                    End If
                    previous = anchor: anchor = motion: factor = reached
                    AcceptOrdinary solver, anchor, actual, 1#, reached

                    If mAdaptiveGuideRecovery And progressed = 0# And initialCuts >= 2 Then firstShare = share
                    deferredShare = 0#: unrestricted = False
                    progressed = progressed + share: share = 2# * share
                    If mAdaptiveGuideRecovery Then
                        If use >= 0.7 Then Exit Sub
                        ' При выходе на более длинный ход целевой решатель продолжает по своей траектории.
                        If priorAcceptedSpan > 0# And acceptedSpan >= 4# * priorAcceptedSpan And use <= priorAcceptedUse Then
                            If reached < BestLambda Then
                                If BestLambda - reached > mAccuracy.PeakTolerance(BestLambda) Then Exit Sub
                            End If
                        End If
                        priorAcceptedSpan = acceptedSpan: priorAcceptedUse = use
                    ElseIf use >= mBandFloor Then
                        Exit Sub
                    End If
                Else

                    If progressed = 0# Then initialCuts = initialCuts + 1
                    share = share / 2#
                End If
            Loop
            If progressed < 1# - 0.000000000001 Then Exit Sub
        End If
        guidePrevious = guide: oldReference = referenceFactor: oldFraction = fraction
    Next i
End Sub

' Пробует ход по опорной секущей и затем по фактически принятой. Обе пробы ограничены длиной текущей части шага.
Private Function TryQuadratureGuideStep(ByVal solver As CCoupledNewtonSolver, ByRef anchor() As Double, ByRef previous() As Double, _
        ByRef delta() As Double, ByVal share As Double, ByVal span As Double, ByVal guess As Double, _
        ByRef field() As Double, ByRef actual() As Double, ByRef reached As Double, ByRef use As Double, _
        Optional ByVal shouldForecast As Boolean = False, Optional ByRef wasDeferred As Boolean = False) As Boolean
    Dim motion() As Double, before() As Double, normal() As Double, seed() As Double, coordinate As Double, spacing As Double
    Dim mode As Long, j As Long, width As Double: width = share * span
    For mode = 1 To 2
        motion = delta: before = anchor: seed = anchor
        If mode = 2 Then
            For j = 1 To UBound(motion): motion(j) = anchor(j) - previous(j): Next j
        End If
        For j = 1 To UBound(motion): before(j) = anchor(j) - motion(j): Next j
        If solver.SelectSpatialDirectionControl(before, anchor, motion, normal, coordinate, spacing) Then
            For j = 1 To UBound(seed): seed(j) = anchor(j) + motion(j) * share * span / spacing: Next j
            solver.SetGuideContractionCheck shouldForecast
            If solver.TryGuidedEquilibrium(mOffset, mDirection, normal, coordinate + width, guess, reached, seed, width, _
                    mAbsolute, mRelative, GeomMin(18, mIterations), refinedControl:=True) Then
                solver.SetGuideContractionCheck False
                use = solver.GoverningMaterialUse(False)
                solver.CopyTrial field, actual
                If use <= 1# And reached <= mMaxLambda And solver.SpatialFieldDistance(anchor, field) <= GeomMax(4# * width, 0.000002) Then
                    TryQuadratureGuideStep = True: Exit Function
                End If
            End If
        End If
        If solver.GuideProbeDeferred Then wasDeferred = True
        solver.SetGuideContractionCheck False
        solver.DiscardStep
        If mBudget.IsExpired Then Exit Function
    Next mode
End Function

' Воспроизводит собственную историю целевой квадратуры до исходной заданной нагрузки и проверяет её отдельно.
Friend Function VerifyQuadratureGuideDesign(ByVal solver As CCoupledNewtonSolver) As Boolean
    Dim field() As Double, previous() As Double, fraction As Double, designFactor As Double, oldFraction As Double, oldLambda As Double
    Dim i As Long, j As Long, share As Double
    For i = 1 To mFields.Count
        mTrace.ReadPoint i, fraction, designFactor: field = mFields(i)
        If fraction = 1# And designFactor > 1# Then
            If oldFraction <> 1# Or oldLambda >= 1# Then Exit Function
            share = (1# - oldLambda) / (designFactor - oldLambda)
            For j = 1 To UBound(field): field(j) = previous(j) + share * (field(j) - previous(j)): Next j
            fraction = 1#: designFactor = 1#
        End If
        If Not ReplayPoint(solver, field, fraction, designFactor) Then Exit Function
        If fraction = 1# And designFactor = 1# Then VerifyQuadratureGuideDesign = True: Exit Function
        solver.AcceptStep: previous = field: oldFraction = fraction: oldLambda = designFactor
    Next i
End Function


' Включает передачу опоры и изменение шага на восстанавливающейся ветви расчёта со сдвигом.
Friend Sub UseAdaptiveGuideRecovery()
    mAdaptiveGuideRecovery = True
End Sub

' Опора завершена по геометрии принятой ветви и доступна для передачи целевому решателю.
Friend Property Get GuideReady() As Boolean
    GuideReady = mGuideReady
End Property

' Проверяет восстановление нагрузки на хорде относительно разрешённой длины нисходящего участка.
Private Function GuideRecoveryResolved(ByVal solver As CCoupledNewtonSolver, ByVal prior As Double, _
        ByVal reached As Double, ByVal peak As Double, ByVal stepLength As Double, ByRef descentSpan As Double, _
        ByRef chordLength As Double) As Boolean
    If peak <= 0# Or reached >= peak Then descentSpan = 0#: Exit Function
    If peak - reached <= mAccuracy.PeakTolerance(peak) Then Exit Function
    If reached < prior Then descentSpan = GeomMax(descentSpan, stepLength): Exit Function
    If reached = prior Or descentSpan <= 0# Or mFields.Count <= GUIDE_PARTS Then Exit Function

    Dim first As Long, i As Long, level As Double, load As Double, firstLoad As Double, lastLoad As Double
    Dim left() As Double, previous() As Double, right() As Double, length As Double, lastLength As Double
    first = mFields.Count - GUIDE_PARTS
    mTrace.ReadPoint first, level, firstLoad
    If level <> 1# Or firstLoad <= 0# Then Exit Function
    left = mFields(first): previous = left: lastLoad = firstLoad
    For i = first + 1 To mFields.Count
        mTrace.ReadPoint i, level, load
        If level <> 1# Or load <= lastLoad Then Exit Function
        right = mFields(i): length = solver.SpatialFieldDistance(previous, right)
        If length <= lastLength Then Exit Function
        lastLength = length: lastLoad = load: previous = right
    Next i
    chordLength = solver.SpatialFieldDistance(left, right)
    If chordLength < descentSpan Then Exit Function

    Dim relative As Double: relative = mAccuracy.PeakTolerance(firstLoad) / GeomMax(1#, firstLoad)
    GuideRecoveryResolved = GuideIntervalFits(solver, mFields, mTrace, first, mFields.Count, firstLoad, relative)
End Function


' Делит крупное найденное приращение на плоскости одной хорды. При отказе восстанавливает входящую историю.
Private Function FollowSubdividedChord(ByVal solver As CCoupledNewtonSolver, ByRef baseLoad() As Double, _
        ByRef direction() As Double, ByRef start() As Double, ByVal firstLoad As Double, ByRef finish() As Double, _
        ByVal lastLoad As Double, ByRef use() As Double, ByRef spacing As Double) As Boolean
    Const PARTS As Long = 4
    Dim chord() As Double, phase() As Double, endAt As Double, width As Double, i As Long, part As Long, attempt As Long
    chord = finish
    For i = 1 To UBound(chord): chord(i) = finish(i) - start(i): Next i
    If Not solver.SelectSpatialDirectionControl(start, finish, chord, phase, endAt, width) Then Exit Function
    spacing = width / PARTS
    Dim anchor() As Double, seed() As Double, field() As Double, actual() As Double, stored As New Collection
    Dim loads(1 To PARTS) As Double, load(1 To 6) As Double, steel As Double, point As Long, kind As Long
    Dim target As Double, ratio As Double, guess As Double, factor As Double, forceUse As Double
    Dim actuals As New Collection, elapsed As Double, solved As Boolean
    ReDim use(1 To PARTS): anchor = start: elapsed = mBudget.ElapsedSeconds
    For part = 1 To PARTS
        If mBudget.IsExpired Or mBudget.ElapsedSeconds - elapsed > 24# Then Exit For
        ratio = CDbl(part) / PARTS: target = endAt - (1# - ratio) * width
        guess = firstLoad + ratio * (lastLoad - firstLoad)
        For attempt = 1 To 2
            seed = anchor: solved = False: factor = 0#: forceUse = -1#
            For i = 1 To UBound(seed)
                If attempt = 1 Then seed(i) = anchor(i) + chord(i) / PARTS Else seed(i) = start(i) + ratio * chord(i)
            Next i
            If Not solver.TryGuidedEquilibrium(baseLoad, direction, phase, target, guess, factor, seed, spacing, _
                    mAbsolute, mRelative, GeomMin(mIterations, 12), fullSectionCorrection:=True, useStrainMetric:=True, useShearChordCorrection:=True) Then GoTo NextChordPredictor
            solver.CopyTrial field, actual
            solver.ReadSpatialMaterialUtilization use(part), steel, point, kind
            forceUse = solver.CandidateEquilibriumUse(mAbsolute, mRelative)
            solved = factor > 0# And factor <= mMaxLambda And GeomMax(use(part), steel) <= 1# And forceUse <= 1# And _
                solver.SpatialFieldDistance(anchor, field) <= 3# * spacing And Not mAccuracy.IsMaterialStrainLocalized(GeomMax(use(part), steel))
NextChordPredictor:
            If solved Then Exit For
            solver.DiscardStep
        Next attempt
        If Not solved Then Exit For
        solver.AcceptStep: stored.Add field: actuals.Add actual: loads(part) = factor: anchor = field
    Next part
    If stored.Count <> PARTS Then
        If stored.Count > 0 Then
            If Not solver.ReplayAcceptedFields(mFields, mFields.Count) Then Err.Raise 5, , "Не восстановлена входящая история продолжения по хорде."
        End If
        If mBudget.IsExpired Then Exit Function
        For i = 1 To 6: load(i) = baseLoad(i) + lastLoad * direction(i): Next i
        If Not solver.TryCheckForceField(load, finish, mAbsolute, mRelative) Then Err.Raise 5, , "Не восстановлено исходное равновесие крупного шага."
        Exit Function
    End If
    For part = 1 To PARTS
        factor = loads(part): field = stored(part): actual = actuals(part)
        mFields.Add field: mTrace.Add 1#, factor
        If factor > mPeak Then mPeak = factor: mPeakIndex = mTrace.Count: mPeakActual = actual
    Next part
    mLoad = actual
    FollowSubdividedChord = True
End Function


' Продолжает устойчивый рост сжатия по текущей мере. Возвратный шаг проходит полный контроль усилий.
Private Function TryReducedCompressionContinuation(ByVal solver As CCoupledNewtonSolver, ByRef baseLoad() As Double, _
        ByRef direction() As Double, ByRef previous() As Double, ByRef current() As Double, ByVal last As Double, _
        ByVal factor As Double, ByVal priorUse As Double, ByRef increment As Double, ByRef found As Double, _
        ByRef response() As Double) As Boolean
    Dim point As Long, side As Long, critical As Long, kind As Long, degree As Long, attempt As Long
    Dim measure As Double, limit As Double, raw As Double, oldRaw As Double, gain As Double
    Dim target As Double, share As Double, guess As Double, radius As Double, forceUse As Double
    Dim advance As Double, spacing As Double, use As Double, steel As Double
    Dim trial() As Double, actual() As Double, seed As Variant, solved As Boolean
    If Not solver.TrySelectASDCompressionControl(point, side, measure, limit) Then Exit Function
    If Not solver.TryReadFieldCompression(point, side, current, raw) Then Exit Function
    If Not solver.TryReadFieldCompression(point, side, previous, oldRaw) Then Exit Function
    gain = raw - oldRaw
    If gain <= 0# Or raw < 0.995 * measure Then Exit Function
    If increment = 0# Then
        Dim bandIncrement As Double: bandIncrement = mAccuracy.MaterialStrainRelativeTolerance * limit
        increment = bandIncrement
        If mAccuracy.UsesDirectShearContinuation Then increment = GeomMin(2# * bandIncrement, GeomMax(bandIncrement, gain))
    End If
    Dim incoming As Double: incoming = solver.SpatialFieldDistance(previous, current)
    For attempt = 1 To 4
        If mBudget.IsExpired Then Exit Function
        target = GeomMin(0.99995 * limit, measure + increment / (2# ^ (attempt - 1)))
        share = (target - raw) / gain
        If target <= measure Then Exit Function
        If share > 0# And share <= 4# Then
            trial = current
            For degree = 1 To UBound(trial): trial(degree) = current(degree) + share * (current(degree) - previous(degree)): Next degree
            If mAccuracy.UsesDirectShearContinuation Then _
                AlignCompressionSeed solver, point, side, current, previous, raw, target, share, trial
            seed = trial: guess = factor + share * (factor - last): found = 0#: forceUse = -1#
            radius = GeomMax(incoming, 3# * solver.SpatialFieldDistance(current, trial))
            mMaterialAdvanceProbes = mMaterialAdvanceProbes + 1
            solved = solver.TryASDCompressionDriveStep(baseLoad, direction, point, side, target, guess, found, _
                mAbsolute, mRelative, GeomMin(16, mIterations), initialField:=seed)
            If solved Then
                solver.CopyTrial response, actual
                solver.ReadSpatialMaterialUtilization use, steel, critical, kind
                forceUse = solver.CandidateEquilibriumUse(mAbsolute, mRelative)
                solved = GeomMax(use, steel) <= 1# And use > priorUse And forceUse <= 1# And found > 0# And found <= mMaxLambda And _
                    solver.SpatialFieldDistance(current, response) <= radius And _
                    solver.SpatialIncrementAdvances(previous, current, response, advance, spacing)
            End If
            If solved Then
                increment = GeomMin(5# * mAccuracy.MaterialStrainRelativeTolerance * limit, 1.3 * (target - measure))
                TryReducedCompressionContinuation = True: Exit Function
            End If
            solver.DiscardStep
        End If
    Next attempt
End Function

' Уточняет начальное поле по текущей мере сжатия, не обновляя принятую историю.
Private Sub AlignCompressionSeed(ByVal solver As CCoupledNewtonSolver, ByVal point As Long, ByVal side As Long, _
        ByRef current() As Double, ByRef previous() As Double, ByVal raw As Double, ByVal target As Double, _
        ByRef share As Double, ByRef trial() As Double)
    Const MIN_SHARE As Double = 0.00000001, MAX_SHARE As Double = 4#
    Dim value As Double, lowX As Double, lowY As Double, highX As Double, highY As Double, best As Double
    Dim x As Double, candidate() As Double, degree As Long, count As Long, mismatch As Double
    If Not solver.TryReadFieldCompression(point, side, trial, value) Then Exit Sub
    mismatch = Abs(value - target): best = share
    If value <= raw Or target <= raw Then Exit Sub
    candidate = trial
    lowY = raw: highX = share: highY = value
    For count = 1 To 3
        If highY <= lowY Or highX <= lowX Then Exit For
        x = lowX + (target - lowY) * (highX - lowX) / (highY - lowY)
        If x <= MIN_SHARE Or x > MAX_SHARE Or Abs(x - highX) <= MIN_SHARE Or Abs(x - lowX) <= MIN_SHARE Then Exit For
        If x < 0.25 * share Or x > 4# * share Then Exit For
        For degree = 1 To UBound(candidate)
            candidate(degree) = current(degree) + x * (current(degree) - previous(degree))
        Next degree
        If Not solver.TryReadFieldCompression(point, side, candidate, value) Then Exit For
        If Abs(value - target) < mismatch Then
            mismatch = Abs(value - target): best = x: trial = candidate
        End If
        If Abs(value - target) <= 0.00000000001 Then Exit For
        If value >= target Then
            highX = x: highY = value
        ElseIf target > highY And x > highX Then
            lowX = highX: lowY = highY: highX = x: highY = value
        Else
            lowX = x: lowY = value
        End If
    Next count
    If best = share Then Exit Sub
    share = best
End Sub




' Продолжает от последней принятой истории после исчерпания обычных геометрических проб.
Private Sub RecoverWithDirectedSteel(ByVal solver As CCoupledNewtonSolver, ByRef baseLoad() As Double, _
        ByRef direction() As Double, ByRef incoming() As Double, ByRef anchor() As Double, _
        ByVal last As Double, ByVal at As Double, ByVal utilization As Double)
    Dim previous() As Double, current() As Double, field() As Double, actual() As Double, predictor() As Double
    Dim row() As Double, rotated() As Double, movement() As Double, initial() As Double
    Dim width As Double, acceptedWidth As Double, requested As Double, target As Double, guessed As Double, reached As Double
    Dim use As Double, distance As Double, coordinate As Double
    Dim rotatedWidth As Double, predictedLoad As Double, pass As Long, cut As Long, stepIndex As Long, degree As Long
    Dim solved As Boolean, advances As Boolean, rotatedProbe As Boolean
    Dim defect As Double
    previous = incoming: current = anchor
    width = 2# * solver.SpatialFieldDistance(previous, current)
    If width <= 0# Then Exit Sub
    For stepIndex = 1 To MAX_TAIL_STEPS
        If mBudget.IsExpired Then Exit Sub
        solved = False
        For cut = 0 To 3
            If mBudget.IsExpired Then Exit Sub
            requested = width / (2# ^ cut)
            If solver.TryPredictSpatialContinuation(baseLoad, direction, previous, current, at, requested, predictor, guessed, row, target, _
                    atAccepted:=True, correctAnchor:=True, orientSteel:=True) Then
                For pass = 0 To 1
                    field = predictor: rotatedProbe = False

                    solved = solver.TryGuidedEquilibrium(baseLoad, direction, row, target, guessed, reached, field, requested, _
                        mAbsolute, mRelative, mIterations, fullSectionCorrection:=(pass = 1), useStrainMetric:=(pass = 1))
                    If solved Then
                        solver.CopyTrial field, actual
                        advances = CheckedDirectedAdvance(solver, previous, current, field, reached, distance, use)
                        solved = (advances And distance <= 3# * requested)
                        If advances And Not solved And Not mBudget.IsExpired Then
                            ' Поворачивает плоскость по найденному направлению, сохраняя физическую ширину исходной пробы.
                            movement = current
                            For degree = 1 To UBound(field): movement(degree) = field(degree) - current(degree): Next degree
                            If solver.SelectSpatialDirectionControl(current, field, movement, rotated, coordinate, rotatedWidth) Then
                                initial = current
                                For degree = 1 To UBound(field)
                                    initial(degree) = current(degree) + requested / rotatedWidth * movement(degree)
                                Next degree
                                predictedLoad = at + requested / rotatedWidth * (reached - at)
                                solver.DiscardStep
                                rotatedProbe = True
                                solved = solver.TryGuidedEquilibrium(baseLoad, direction, rotated, coordinate - rotatedWidth + requested, _
                                    predictedLoad, reached, initial, requested, mAbsolute, mRelative, mIterations)
                                If solved Then
                                    solver.CopyTrial field, actual
                                    solved = CheckedDirectedAdvance(solver, previous, current, field, reached, distance, use) And _
                                        distance <= 3# * requested
                                End If
                            End If
                        End If
                    End If

                    If solved Then Exit For
                    solver.DiscardStep
                    If mBudget.IsExpired Then Exit Sub
                Next pass
            End If
            If solved Then Exit For
        Next cut
        If Not solved Then Exit Sub
        ' Проверяет допустимое поле из полосы локализации на определяющей координате сжатия.
        If reached >= mPeak And use > utilization And mAccuracy.IsMaterialStrainLocalized(use) Then
            Dim witness As Variant, savedLoad As Double
            witness = field: savedLoad = reached
            If LocateCompression(solver, baseLoad, direction, previous, current, last, at, utilization, utilization, _
                    mPeak, reached, witness, savedLoad, use, directedWidth:=requested, confirmExistingOnly:=True) Then
                solver.CopyTrial field, actual
                AcceptOrdinary solver, field, actual, 1#, reached
                mLimitLambda = reached: Exit Sub
            End If
            ' После неудачного уточнения повторяем исходную проверку той же плоскости и поля.
            reached = savedLoad
            If rotatedProbe Then
                If Not solver.TryRestoreGuidedEquilibrium(baseLoad, direction, rotated, coordinate - rotatedWidth + requested, _
                        reached, field, mAbsolute, mRelative) Then Exit Sub
            ElseIf Not solver.TryRestoreGuidedEquilibrium(baseLoad, direction, row, target, _
                     reached, field, mAbsolute, mRelative) Then
                Exit Sub
            End If
            solver.CopyTrial field, actual: use = solver.GoverningMaterialUse(False)
        End If
        AcceptOrdinary solver, field, actual, 1#, reached
        previous = current: current = field: last = at: at = reached
        acceptedWidth = GeomMin(distance, requested)
        ' Квадратичная оценка ошибки касательного прогноза ограничивает рост следующей длины.
        If rotatedProbe Then
            defect = solver.SpatialFieldDistance(initial, field) / requested
        Else
            defect = solver.SpatialFieldDistance(predictor, field) / requested
        End If
        width = 1.5 * acceptedWidth
        If defect > 0.25 / (1.5 * 1.5) Then
            width = acceptedWidth * GeomMax(0.5, Sqr(0.25 / defect))
        End If
        If mAccuracy.IsMaterialStrainLocalized(use) And use > utilization And at >= mPeak Then
            If TryFinalizeDirectedCompression(solver, baseLoad, direction, previous, current, last, at, acceptedWidth) Then Exit Sub
        End If
        utilization = use
    Next stepIndex
End Sub

' Оценивает расстояние до предела по двум последним приращениям сжатия в определяющей точке.
Private Function RisingCompressionSupportsHandoff(ByVal solver As CCoupledNewtonSolver, ByRef older() As Double, _
        ByRef previous() As Double, ByRef current() As Double, ByVal last As Double, ByVal factor As Double, _
        ByVal utilization As Double, Optional ByRef priorCompression As Double = 0#) As Boolean
    If mFields.Count < 5 Or last >= factor Or mBudget.IsExpired Then Exit Function
    Dim point As Long, station As Long, historic As Double, limit As Double, earlier As Double, prior As Double, raw As Double
    If Not solver.TrySelectASDCompressionControl(point, station, historic, limit) Then Exit Function
    If Not solver.TryReadFieldCompression(point, station, older, earlier) Then Exit Function
    If Not solver.TryReadFieldCompression(point, station, previous, prior) Then Exit Function
    If Not solver.TryReadFieldCompression(point, station, current, raw) Then Exit Function
    If raw < 0.995 * historic Or historic / limit + 0.000000000001 < utilization Then Exit Function
    priorCompression = prior / limit
    Dim increment As Double: increment = GeomMin(raw - prior, prior - earlier)
    If increment <= 0# Then Exit Function
    RisingCompressionSupportsHandoff = ((limit - raw) / increment <= 6#)
End Function

' Продолжает принятую ветвь после повторного роста. Пробные поля остаются вне истории до проверки направления и материала.
Private Sub ContinueByAxialSlab(ByVal solver As CCoupledNewtonSolver, ByRef older() As Double, _
        ByRef previous() As Double, ByRef current() As Double, ByRef oldLoad As Double, ByRef last As Double, _
        ByRef factor As Double, ByRef priorUse As Double, ByRef currentUse As Double)
    If mFields.Count < 5 Or mBudget.IsExpired Then Exit Sub
    solver.UseJointSpectralTangent
    Dim left() As Double, motion() As Double, phase() As Double, seed() As Double, field() As Double, actual() As Double
    Dim nominal As Double, firstWidth As Double, stepSize As Double, width As Double, coordinate As Double
    Dim found As Double, guess As Double, share As Double, distance As Double, use As Double, backLoad As Double, fixedShare As Double
    Dim priorCompression As Double
    Dim pass As Long, trial As Long, degree As Long, secantSteps As Long, strategy As Long, calls As Long, passLimit As Long
    Dim atEntry As Long, lastHandoff As Long, corrector As ECoupledJointCorrector, accepted As Boolean
    atEntry = mFields.Count
    For pass = 1 To MAX_TAIL_STEPS
        If mBudget.IsExpired Then Exit For
        nominal = RecentAxialStep(solver)
        If nominal <= 0# Then Exit For
        firstWidth = 2# * nominal: secantSteps = 3
        LimitAxialPredictor solver, older, previous, current, nominal, firstWidth, secantSteps
        left = mFields(mFields.Count - secantSteps): motion = current
        For degree = 1 To UBound(current): motion(degree) = current(degree) - left(degree): Next degree
        If Not solver.SelectSpatialDirectionControl(left, current, motion, phase, coordinate, width) Then Exit For
        mTrace.ReadPoint mFields.Count - secantSteps, fixedShare, backLoad
        accepted = False
        For trial = 0 To 3
            stepSize = firstWidth / (2# ^ trial): share = stepSize / width
            seed = current
            For degree = 1 To UBound(seed): seed(degree) = current(degree) + share * motion(degree): Next degree
            guess = factor + share * (factor - backLoad)
            If guess > 0# Then
                For strategy = 1 To 2
                    If mBudget.IsExpired Then Exit Sub
                    corrector = cjcUnprojectedMinimax
                    If (trial = 0 And strategy = 1) Or (trial > 0 And strategy = 2) Then corrector = cjcAxialSlab
                    passLimit = 32
                    If corrector = cjcAxialSlab And trial = 0 And factor >= mPeak And last < factor Then passLimit = 16
                    If solver.TryJointArcCorrection(mOffset, mDirection, phase, coordinate + stepSize, 0#, seed, guess, _
                            factor, stepSize, 0#, mAbsolute, mRelative, corrector, found, calls, maximumPasses:=passLimit) Then
                        solver.CopyTrial field, actual
                        If CheckedDirectedAdvance(solver, previous, current, field, found, distance, use) Then
                            If distance <= 3# * stepSize Then accepted = True: Exit For
                        End If
                    End If
                    solver.DiscardStep
                Next strategy
            End If
            If accepted Then Exit For
        Next trial
        If Not accepted Then Exit For
        AcceptOrdinary solver, field, actual, 1#, found
        mAxialSlabStart = atEntry: mAxialSlabLast = mFields.Count
        older = previous: previous = current: current = field
        oldLoad = last: last = factor: factor = found: priorUse = currentUse: currentUse = use
        If lastHandoff = 0 Or mFields.Count - lastHandoff >= 2 Then
            If RisingCompressionSupportsHandoff(solver, older, previous, current, last, factor, use, priorCompression) Then
                priorUse = priorCompression
                ContinueByDistributedCompression solver, mOffset, mDirection, older, previous, current, oldLoad, last, factor, priorUse, currentUse
                If HasForwardPeak Or mLimitLambda > 0# Or mBudget.IsExpired Then Exit For
                lastHandoff = mFields.Count
            End If
        End If
        If use >= 1# - 2# * mAccuracy.MaterialStrainRelativeTolerance And found >= mPeak Then
            If TryFinalizeDirectedCompression(solver, mOffset, mDirection, previous, current, last, factor, stepSize) Then Exit For
        End If
    Next pass
End Sub

' Возвращает медиану последних принятых расстояний для выбора исходного шага.
Private Function RecentAxialStep(ByVal solver As CCoupledNewtonSolver) As Double
    Dim left() As Double, right() As Double, lengths() As Double, first As Long, count As Long, i As Long, j As Long, temporary As Double
    first = CLng(GeomMax(1#, mFields.Count - 16)): count = mFields.Count - first
    ReDim lengths(1 To count)
    For i = 1 To count
        left = mFields(first + i - 1): right = mFields(first + i)
        lengths(i) = solver.SpatialFieldDistance(left, right)
        For j = i To 2 Step -1
            If lengths(j - 1) <= lengths(j) Then Exit For
            temporary = lengths(j - 1): lengths(j - 1) = lengths(j): lengths(j) = temporary
        Next j
    Next i
    RecentAxialStep = 0.5 * (lengths((count + 1) \ 2) + lengths(count \ 2 + 1))
End Function

' Возвращает медиану последних четырёх тензорных приращений поля.
Private Function RecentFourSpatialSteps(ByVal solver As CCoupledNewtonSolver) As Double
    If mFields.Count < 5 Then Exit Function
    Dim i As Long, previous() As Double, current() As Double, distance As Double
    Dim shortest As Double, longest As Double, total As Double
    shortest = 1E+100
    For i = mFields.Count - 3 To mFields.Count
        previous = mFields(i - 1): current = mFields(i)
        distance = solver.SpatialFieldDistance(previous, current)
        total = total + distance: shortest = GeomMin(shortest, distance): longest = GeomMax(longest, distance)
    Next i
    RecentFourSpatialSteps = 0.5 * (total - shortest - longest)
End Function

' Продолжает равновесную ветвь на плоскости выходящей касательной, сохраняя проверку материала и максимума.
Private Sub ContinueByOutgoingTangent(ByVal solver As CCoupledNewtonSolver)
    solver.UseJointSpectralTangent
    Dim earlier() As Double, anchor() As Double, motion() As Double, plane() As Double
    Dim field() As Double, forces() As Double, prediction() As Double, fraction As Double
    Dim at As Double, last As Double, slope As Double, nominal As Double, stepSize As Double, distance As Double
    Dim target As Double, guess As Double, reached As Double, use As Double, forward As Double, spacing As Double
    Dim i As Long, j As Long, cut As Long, count As Long, accepted As Boolean
    Dim acceptedWidth As Double
    For count = 1 To MAX_TAIL_STEPS
        If mBudget.IsExpired Then Exit Sub
        i = mFields.Count
        earlier = mFields(i - 3): anchor = mFields(i)
        mTrace.ReadPoint i, fraction, at
        If fraction <> 1# Then Exit Sub
        mTrace.ReadPoint i - 3, fraction, last
        If fraction <> 1# Then Exit Sub
        nominal = GeomMax(RecentAxialStep(solver), RecentFourSpatialSteps(solver))
        If nominal <= 0# Then Exit Sub
        If Not solver.SelectOutgoingTangentControl(mOffset, mDirection, earlier, anchor, last, at, motion, plane, slope) Then Exit Sub
        accepted = False
        For cut = 0 To 6
            If mBudget.IsExpired Then Exit Sub
            stepSize = 2# * nominal / (2# ^ cut): target = 0#: guess = at + stepSize * slope
            If guess > 0# And guess <= mMaxLambda Then
                prediction = anchor
                For j = 1 To UBound(anchor)
                    prediction(j) = anchor(j) + stepSize * motion(j): target = target + plane(j) * prediction(j)
                Next j
                accepted = solver.TryGuidedEquilibrium(mOffset, mDirection, plane, target, guess, reached, _
                    prediction, stepSize, mAbsolute, mRelative, mIterations, forecastWideProbe:=(acceptedWidth > 0# And stepSize > acceptedWidth * (1# + 2# ^ (-46))))
                If accepted Then
                    solver.CopyTrial field, forces
                    use = solver.GoverningMaterialUse(False)
                    distance = solver.SpatialFieldDistance(anchor, field)
                    accepted = use <= 1# And reached > 0# And reached <= mMaxLambda And distance <= 2# * stepSize
                    If accepted Then accepted = solver.SpatialIncrementAdvances(earlier, anchor, field, forward, spacing)
                End If
            End If
            If accepted Then Exit For
            solver.DiscardStep
        Next cut
        If Not accepted Then Exit Sub
        acceptedWidth = stepSize
        AcceptOrdinary solver, field, forces, 1#, reached
        If use >= 1# - 2# * mAccuracy.MaterialStrainRelativeTolerance And reached >= mPeak Then
            If TryFinalizeDirectedCompression(solver, mOffset, mDirection, anchor, field, at, reached, _
                    distance, afterTangentMode:=True) Then Exit Sub
        End If
        If mAccuracy.IsMaterialStrainLocalized(use) Then Exit Sub
    Next count
End Sub

' Ограничивает отклонение секущей по изменению двух последних единичных направлений.
Private Sub LimitAxialPredictor(ByVal solver As CCoupledNewtonSolver, ByRef older() As Double, ByRef previous() As Double, _
        ByRef current() As Double, ByVal nominal As Double, ByRef firstWidth As Double, ByRef steps As Long)
    Dim first() As Double, second() As Double, i As Long
    Dim firstLength As Double, secondLength As Double, turn As Double, curvatureWidth As Double
    firstLength = solver.SpatialFieldDistance(older, previous)
    secondLength = solver.SpatialFieldDistance(previous, current)
    If GeomMin(firstLength, secondLength) <= 0# Then Exit Sub
    first = current: second = current
    For i = 1 To UBound(current)
        first(i) = (previous(i) - older(i)) / firstLength
        second(i) = (current(i) - previous(i)) / secondLength
    Next i
    turn = solver.SpatialFieldDistance(first, second)
    If turn <= 0# Then Exit Sub
    curvatureWidth = 0.125 * (firstLength + secondLength) / turn ' Прогноз ограничивает отклонение одной восьмой своего размера.
    If curvatureWidth >= nominal Then Exit Sub
    firstWidth = GeomMin(firstWidth, GeomMax(0.25 * nominal, curvatureWidth)): steps = 1
End Sub

' Продолжает равновесие по распределённому сжатию с укорочением шага при отказе.
' Средняя деформация задаёт только следующую точку траектории. Для остановки проверяется определяющий материал.
Private Sub ContinueByDistributedCompression(ByVal solver As CCoupledNewtonSolver, ByRef baseLoad() As Double, _
        ByRef direction() As Double, ByRef older() As Double, ByRef previous() As Double, ByRef current() As Double, _
        ByRef oldLoad As Double, ByRef last As Double, ByRef factor As Double, ByRef priorUse As Double, ByRef currentUse As Double)
    Dim material As CCoupledDistributedCompression: Set material = solver.CreateDistributedCompression()
    If material Is Nothing Then Exit Sub
    Dim left() As Double, right() As Double, motion() As Double, plane() As Double, seed() As Double
    Dim field() As Double, actual() As Double, stepSize As Double, target As Double, guess As Double, reached As Double
    Dim coordinate As Double, width As Double, nominal As Double, before As Double, use As Double, distance As Double
    Dim i As Long, degree As Long, trial As Long, stepIndex As Long, accepted As Boolean, share As Double
    Dim total As Double, minimum As Double, maximum As Double, spacing As Double, preferredWidth As Double, nextWidth As Double
    Dim fraction As Double, wideLoad As Double, tangentModeTried As Boolean
    Dim arrivalPeak As Double, cutLimit As Long, acceptedRadius As Double
    arrivalPeak = mPeak: cutLimit = 3
    If mUseSmallRebound Then cutLimit = 6
    For stepIndex = 1 To MAX_TAIL_STEPS
        If mBudget.IsExpired Or mFields.Count < 5 Then Exit Sub
        If TryForwardConcretePeak(solver, factor, currentUse, priorUse) Then Exit Sub
        left = mFields(mFields.Count - 3): motion = current
        For degree = 1 To UBound(current): motion(degree) = current(degree) - left(degree): Next degree
        If Not solver.SelectSpatialDirectionControl(left, current, motion, plane, coordinate, width) Then Exit Sub
        total = 0#: maximum = 0#
        For i = 1 To 4
            left = mFields(mFields.Count - 5 + i): right = mFields(mFields.Count - 4 + i)
            spacing = solver.SpatialFieldDistance(left, right)
            If i = 1 Then minimum = spacing
            total = total + spacing: minimum = GeomMin(minimum, spacing): maximum = GeomMax(maximum, spacing)
        Next i
        nominal = 0.5 * (total - minimum - maximum) ' Медиана четырёх последних приращений.
        If nominal <= 0# Then Exit Sub
        mTrace.ReadPoint mFields.Count - 3, fraction, wideLoad
        If fraction <> 1# Then Exit Sub
        before = material.ValueAt(current): accepted = False
        preferredWidth = 2# * nominal
        If mUseSmallRebound Then
            ' После локального деления сохраняем рабочий масштаб более длинного принятого участка.
            preferredWidth = GeomMax(preferredWidth, 2# * RecentAxialStep(solver))
        ElseIf nextWidth > 0# Then
            preferredWidth = GeomMin(preferredWidth, nextWidth)
        End If
        For trial = 0 To cutLimit
            If mBudget.IsExpired Then Exit Sub
            stepSize = preferredWidth / (2# ^ trial): share = stepSize / width
            seed = current
            For degree = 1 To UBound(seed): seed(degree) = current(degree) + share * motion(degree): Next degree
            target = material.ValueAt(seed): guess = factor + share * (factor - wideLoad)
            If guess > 0# And (target > before Or (mUseSmallRebound And target < before)) Then
                material.SetTarget target
                If mUseSmallRebound Then acceptedRadius = 2# * stepSize
                If solver.TryGuidedEquilibrium(baseLoad, direction, plane, coordinate + stepSize, guess, reached, seed, _
                        stepSize, mAbsolute, mRelative, GeomMin(20, mIterations), constraint:=material, acceptedFieldRadius:=acceptedRadius) Then
                    solver.CopyTrial field, actual
                    If CheckedDirectedAdvance(solver, previous, current, field, reached, distance, use) Then
                        If distance <= 2# * stepSize Then accepted = True: Exit For
                    End If
                End If
            End If
            solver.DiscardStep
        Next trial
        If Not accepted Then Exit Sub
        If reached >= mPeak And mAccuracy.IsMaterialStrainLocalized(use) Then
            Dim nearField As Variant, nearFactor As Double, restored As Double
            nearField = field
            If LocateCompression(solver, baseLoad, direction, previous, current, last, factor, _
                    priorUse, currentUse, mPeak, nearFactor, nearField, reached, use) Then
                If nearFactor >= mPeak Then
                    solver.CopyTrial field, actual
                    AcceptOrdinary solver, field, actual, 1#, nearFactor
                    mLimitLambda = nearFactor
                    Exit Sub
                End If
            End If
            solver.DiscardStep
            If Not solver.TryGuidedEquilibrium(baseLoad, direction, plane, coordinate + stepSize, reached, restored, field, _
                    stepSize, mAbsolute, mRelative, GeomMin(20, mIterations), constraint:=material, checkSeed:=True) Then Exit Sub
            solver.CopyTrial field, actual
            If restored <> reached Or Not CheckedDirectedAdvance(solver, previous, current, field, restored, distance, use) Then
                solver.DiscardStep: Exit Sub
            End If
        End If
        AcceptOrdinary solver, field, actual, 1#, reached
        older = previous: previous = current: current = field
        oldLoad = last: last = factor: factor = reached
        priorUse = currentUse: currentUse = use
        If Not tangentModeTried And trial > 0 And factor >= mPeak And use > priorUse And factor > last Then
            ' Укороченный растущий шаг может быть направлен поперёк более податливой ветви касательной.
            tangentModeTried = True
            solver.UseJointSpectralTangent
            If solver.TryRecoverTangentMode(baseLoad, direction, previous, last, factor, mMaxLambda, _
                    mAbsolute, mRelative, field, actual, reached) Then
                use = solver.GoverningMaterialUse(False)
                distance = solver.SpatialFieldDistance(current, field): stepSize = distance
                Call AcceptOrdinary(solver, field, actual, 1#, reached)
                older = previous: previous = current: current = field
                oldLoad = last: last = factor: factor = reached
                priorUse = currentUse: currentUse = use
                If TryFinalizeDirectedCompression(solver, baseLoad, direction, previous, current, last, factor, _
                        stepSize, afterTangentMode:=True) Then Exit Sub
            End If
        End If
        If use >= 1# - 2# * mAccuracy.MaterialStrainRelativeTolerance And reached >= mPeak Then
            If TryFinalizeDirectedCompression(solver, baseLoad, direction, previous, current, last, factor, stepSize) Then Exit Sub
        End If
        If mUseSmallRebound And trial >= 2 And factor > last And use > priorUse And factor >= mPeak Then
            ' Рост после нескольких делений даёт новую опору для выходящей касательной.
            If factor - arrivalPeak > mAccuracy.PeakTolerance(arrivalPeak) Then Exit Sub
        End If
        If trial >= 3 And distance < 0.35 * nominal Then Exit Sub
        nextWidth = 1.25 * stepSize
    Next stepIndex
End Sub

' Проверяет допустимость материала и движение в ту же сторону на масштабе следующей плоскости.
Private Function CheckedDirectedAdvance(ByVal solver As CCoupledNewtonSolver, ByRef previous() As Double, _
        ByRef current() As Double, ByRef field() As Double, ByVal factor As Double, ByRef distance As Double, _
        ByRef utilization As Double) As Boolean
    If Not AdmissibleContinuationTrial(solver, factor, utilization) Then Exit Function
    If solver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then Exit Function
    Dim advance As Double, spacing As Double
    If Not solver.SpatialIncrementAdvances(previous, current, field, advance, spacing) Then Exit Function
    distance = solver.SpatialFieldDistance(current, field)
    CheckedDirectedAdvance = (distance > 0#)
End Function

' Локализует сжатие внутри полосы с отдельной оценкой изменения нагрузки.
' После смены касательной оценивает рост по выходящему направлению от принятого поля.
Private Function TryFinalizeDirectedCompression(ByVal solver As CCoupledNewtonSolver, ByRef baseLoad() As Double, _
        ByRef direction() As Double, ByRef prior() As Double, ByRef current() As Double, ByVal last As Double, _
        ByVal at As Double, ByVal acceptedWidth As Double, Optional ByVal afterTangentMode As Boolean = False) As Boolean
    If mBudget.IsExpired Then Exit Function
    Dim point As Long, side As Long, historic As Double, limit As Double, raw As Double, oldRaw As Double
    If Not solver.TrySelectASDCompressionControl(point, side, historic, limit) Then Exit Function
    If Not solver.TryReadFieldCompression(point, side, current, raw) Then Exit Function
    Dim seed() As Double, degree As Long, margin As Double, relative As Double
    margin = COMPRESSION_BRACKET_MARGIN: relative = 0.25 * mRelative
    If afterTangentMode Then
        Dim nextRaw As Double
        seed = current
        For degree = 1 To UBound(seed): seed(degree) = current(degree) + 0.25 * (current(degree) - prior(degree)): Next degree
        If Not solver.TryReadFieldCompression(point, side, seed, nextRaw) Then Exit Function
        oldRaw = raw - 4# * (nextRaw - raw) ' Эквивалентное начало секущей по выходящему приращению.
        margin = 0.75: relative = mRelative ' Сначала проверяется внутренняя часть разрешённой полосы.
    ElseIf Not solver.TryReadFieldCompression(point, side, prior, oldRaw) Then
        Exit Function
    End If
    Dim target As Double: target = limit * (1# - margin * mAccuracy.MaterialStrainRelativeTolerance)
    If raw < 0.995 * historic Or raw <= oldRaw Or target <= historic Then Exit Function
    Dim share As Double: share = (target - raw) / (raw - oldRaw)
    If share <= 0# Or share > 1# Then Exit Function
    Dim supplied As Variant, guessed As Double, found As Double
    seed = current
    For degree = 1 To UBound(seed): seed(degree) = current(degree) + share * (current(degree) - prior(degree)): Next degree
    supplied = seed: guessed = at + share * (at - last)
    If Not solver.TryASDCompressionDriveStep(baseLoad, direction, point, side, target, guessed, found, _
            mAbsolute, relative, mIterations, initialField:=supplied, minimizeMaximum:=Not afterTangentMode, _
            reducedCoordinates:=afterTangentMode) Then GoTo Failed
    Dim field() As Double, actual() As Double, use As Double, distance As Double
    Dim materialPoint As Long, materialSide As Long, materialKind As ECoupledPhysicalLimitKind, steel As Double
    solver.CopyTrial field, actual
    If Not CheckedDirectedAdvance(solver, prior, current, field, found, distance, use) Then GoTo Failed
    If distance > 3# * acceptedWidth Or found < mPeak Or use <= historic / limit Then GoTo Failed
    use = solver.GoverningMaterialUse(False, materialPoint, materialKind, steel, materialSide)
    If materialKind <> cplConcreteCompression Or Not mAccuracy.IsMaterialStrainLocalized(use) Then GoTo Failed
    If materialPoint <> point Or materialSide <> side Then
        ' Пробное поле задаёт верхнюю опору для локализации в фактически определяющей точке.
        Dim localized As Double
        supplied = field
        If Not LocateCompression(solver, baseLoad, direction, prior, current, last, at, historic / limit, historic / limit, _
                mPeak, localized, supplied, found, use, directedWidth:=acceptedWidth) Then GoTo Failed
        found = localized
        solver.CopyTrial field, actual
    Else
        Dim uncertainty As Double, remainder As Double
        If Not solver.TrialLambdaUncertainty(mAbsolute, 0#, uncertainty, componentwise:=afterTangentMode) Then GoTo Failed
        remainder = (1# - use) * Abs(found - at) / (use - historic / limit)
        If uncertainty + remainder > mAccuracy.MaterialTolerance(found, found, verifiedDesignLoad:=mDesign) Then GoTo Failed
        mLimitPoint = point: mLimitSide = side: mUse = use: mUncertainty = uncertainty: mRemainder = remainder
    End If
    AcceptOrdinary solver, field, actual, 1#, found
    mLimitLambda = found: TryFinalizeDirectedCompression = True
    Exit Function
Failed:
    solver.DiscardStep
End Function


' Три последних принятых приращения задают более длинную секущую на исходной плоскости.
Private Function TryLongerSecant(ByVal solver As CCoupledNewtonSolver, ByRef offset() As Double, _
        ByRef direction() As Double, ByRef projection() As Double, ByVal coordinate As Double, ByVal width As Double, _
        ByRef current() As Double, ByVal factor As Double, ByVal refined As Boolean, ByRef guess As Double, _
        ByRef found As Double, ByRef trial() As Double) As Boolean
    Dim older() As Double, olderLoad As Double, fraction As Double, index As Long, span As Double
    index = mFields.Count - 3
    If index < 1 Then Exit Function
    mTrace.ReadPoint index, fraction, olderLoad
    If fraction <> 1# Then Exit Function
    older = mFields(index)
    For index = 1 To UBound(projection)
        span = span + projection(index) * (current(index) - older(index))
    Next index
    If span < width Then Exit Function
    Dim share As Double: share = width / span
    Dim prediction() As Double, seed As Double
    prediction = current
    For index = 1 To UBound(prediction)
        prediction(index) = current(index) + share * (current(index) - older(index))
    Next index
    seed = factor + share * (factor - olderLoad)

    TryLongerSecant = solver.TryGuidedEquilibrium(offset, direction, projection, coordinate, seed, found, prediction, _
        width, mAbsolute, mRelative, mIterations, refinedControl:=refined)

    If Not TryLongerSecant Then Exit Function
    guess = seed: trial = prediction
End Function


' Переходит при повторном росте несущей способности и преимущественном расходовании запаса сжатия.
Private Function CompressionForecastReady(ByVal solver As CCoupledNewtonSolver, ByVal older As Double, _
        ByVal last As Double, ByVal at As Double, ByVal nextLoad As Double, ByVal peak As Double) As Boolean
    If mForecastTried Or mBudget.IsExpired Or Not mUseWidePrediction Then Exit Function
    Dim compression As Double, steel As Double, growing As Boolean
    If Not AcceptedTurnUse(solver, compression, steel) Then
        mForecastGrowth = 0: mForecastMeasured = False
        Exit Function
    End If
    If mForecastMeasured And nextLoad > at And at > last And nextLoad >= peak And compression < 1# And steel < 1# Then
        If compression > mForecastCompression Then
            growing = ((compression - mForecastCompression) * (1# - mForecastSteel) > _
                       GeomMax(0#, steel - mForecastSteel) * (1# - mForecastCompression))
        End If
    End If
    mForecastMeasured = True: mForecastCompression = compression: mForecastSteel = steel
    If growing Then mForecastGrowth = mForecastGrowth + 1 Else mForecastGrowth = 0
    If mForecastGrowth < 3 Or older >= last Then Exit Function
    If nextLoad - at >= at - last Or at - last >= last - older Then Exit Function
    If Not mTrace.HasRecoveredTurn(mAccuracy) Then Exit Function
    mForecastTried = True
    CompressionForecastReady = True
End Function


' Возобновляет прогноз от последнего принятого более высокого максимума.
Private Sub ResumeCompressionForecast(ByVal solver As CCoupledNewtonSolver, ByVal initialPeak As Double)
    If HasForwardPeak Or mLimitLambda > 0# Or mBudget.IsExpired Or mAccuracy.StopAfterFirstPeak Or Not mMaterialDirectedTurn Then Exit Sub
    If mPeak - initialPeak <= mAccuracy.PeakTolerance(initialPeak) Then Exit Sub
    Dim count As Long: count = mFields.Count
    If count < 5 Or count <> mTrace.Count Then Exit Sub
    Dim fraction As Double, at As Double, last As Double, use As Double, priorUse As Double
    mTrace.ReadPoint count, fraction, at
    If fraction <> 1# Or at < mPeak Then Exit Sub
    mTrace.ReadPoint count - 1, fraction, last
    If fraction <> 1# Or at <= last Then Exit Sub
    If Not solver.MatchesAcceptedHistory(mFields, count) Then Exit Sub
    Dim previous() As Double, current() As Double
    previous = mFields(count - 1): current = mFields(count)
    use = solver.GoverningMaterialUse(True): priorUse = use
    ContinueByCompressionForecast solver, previous, current, last, at, priorUse, use
End Sub


' Увеличивает сжатие в пределах локального радиуса, подтверждая всякий шаг по равновесию.
Private Sub ContinueByCompressionForecast(ByVal solver As CCoupledNewtonSolver, ByRef previous() As Double, _
        ByRef current() As Double, ByVal last As Double, ByVal at As Double, ByVal priorUse As Double, ByVal use As Double)
    Dim point As Long, side As Long, historic As Double, bound As Double, move() As Double
    Dim seed As Variant, guess As Double, reached As Double, radius As Double, target As Double
    Dim field() As Double, forces() As Double, distance As Double, used As Double, done As Boolean, ready As Boolean
    Dim probe As Long, stepIndex As Long, increment As Double, fraction As Double, degree As Long
    Dim initialUse As Double, forecastField() As Double, forecastLoad As Double, materialGain As Double
    If mFields.Count < 5 Or mBudget.IsExpired Then Exit Sub
    solver.SetWallBudget mBudget
    solver.UseJointSpectralTangent
    radius = CompressionForecastWidth(solver)
    If radius <= 0# Then Exit Sub
    For stepIndex = 1 To MAX_TAIL_STEPS
        If mBudget.IsExpired Then Exit For
        If Not solver.TrySelectASDCompressionControl(point, side, historic, bound) Then Exit For
        initialUse = historic / bound
        If TryForwardConcretePeak(solver, at, use, priorUse) Then Exit Sub
        ready = False
        If stepIndex > 1 Then
            solver.UseReducedCompressionCorrector True
            ready = TryReducedCompressionContinuation(solver, mOffset, mDirection, previous, current, last, at, use, increment, reached, field)
            solver.UseReducedCompressionCorrector False
        End If
        If Not ready Then
            radius = CompressionForecastWidth(solver)
            If radius <= 0# Then Exit For
            If solver.ForecastCompression(mOffset, mDirection, previous, current, at, radius, point, side, bound, _
                    mAbsolute, mRelative, forecastField, forecastLoad, materialGain, _
                    neutralDirection:=(stepIndex > 1)) Then
                If Not solver.TryReadFieldCompression(point, side, current, target) Then Exit For
                Dim raw As Double, firstShare As Double: raw = target
                firstShare = GeomMin(0.6, (bound * 0.9998 - raw) / materialGain)
                For probe = 0 To 2
                    If mBudget.IsExpired Then Exit For
                    fraction = firstShare / (2# ^ probe)
                    target = GeomMin(bound * 0.9998, raw + fraction * materialGain)
                    If target <= historic Then Exit For
                    move = current
                    For degree = 1 To UBound(move): move(degree) = current(degree) + fraction * (forecastField(degree) - current(degree)): Next degree
                    seed = move: guess = at + fraction * (forecastLoad - at)
                    If solver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, guess, reached, _
                            mAbsolute, mRelative, mIterations, initialField:=seed, minimizeMaximum:=True, _
                            correctionRadius:=radius, centerCorrectionAtAccepted:=True) Then
                        solver.CopyTrial field, forces
                        If CheckedDirectedAdvance(solver, previous, current, field, reached, distance, used) Then
                            ready = (distance <= radius And used > initialUse)
                        End If
                        If ready Then Exit For
                        solver.DiscardStep
                    End If
                Next probe
                If ready Then increment = 0#
            End If
        End If
        If Not ready Then Exit For
        solver.CopyTrial field, forces
        used = solver.GoverningMaterialUse(False)
        If mAccuracy.IsMaterialStrainLocalized(used) Then
            seed = field
            Dim localized As Double: localized = 0#
            ' Подтверждение раннего максимума остаётся у вызывающего поиска.
            If LocateCompression(solver, mOffset, mDirection, previous, current, last, at, priorUse, use, 0#, _
                    localized, seed, reached, used, directedWidth:=radius) Then
                solver.CopyTrial field, forces
                AcceptOrdinary solver, field, forces, 1#, localized
                mLimitLambda = localized
                done = True
            End If
            If Not done Then solver.DiscardStep
            Exit For
        End If
        AcceptOrdinary solver, field, forces, 1#, reached
        previous = current: current = field: last = at: at = reached: priorUse = use: use = used
    Next stepIndex
End Sub

' Берёт верхний квартиль последних принятых приращений для масштаба прогноза.
Private Function CompressionForecastWidth(ByVal solver As CCoupledNewtonSolver) As Double
    Dim older() As Double, newer() As Double, widths() As Double, count As Long, index As Long
    count = GeomMin(mFields.Count - 1, 23)
    ReDim widths(1 To count)
    For index = 1 To count
        older = mFields(mFields.Count - count - 1 + index): newer = mFields(mFields.Count - count + index)
        widths(index) = solver.SpatialFieldDistance(older, newer)
    Next index
    SortScalars widths, count
    CompressionForecastWidth = 2# * widths(CLng(Fix(0.75 * (count - 1))) + 1)
End Function


' Продолжает уточнённую историю, если восстановленная конечная плоскость осталась перед полосой сжатия.
' Каждый принятый шаг перестраивает секущую. Длина шага сама по себе предела не подтверждает.
Private Function CompleteMaterialFromSavedPlanes(ByVal solver As CCoupledNewtonSolver, ByRef previous() As Double, _
        ByRef current() As Double, ByVal last As Double, ByVal at As Double, ByVal before As Double) As Boolean
    Dim band As Double: band = mAccuracy.MaterialStrainRelativeTolerance
    Dim use As Double: use = solver.GoverningMaterialUse(True)
    If use <= before Or use >= mBandFloor Or mBandFloor - use > band Then Exit Function
    Dim change() As Double, projection() As Double, center As Double, recent As Double, i As Long, stage As Long
    Dim widths As Variant, share As Variant, preferred As Double, calls As Long, accepted As Boolean
    Dim found As Double, uncertainty As Double, remainder As Double, utilization As Double, steel As Double
    Dim point As Long, side As Long, kind As ECoupledPhysicalLimitKind
    Dim guess As Double, goal() As Double, field() As Double, actual() As Double, distance As Double
    solver.UseJointSpectralTangent
    For stage = 1 To 4
        accepted = False: change = current
        For i = 1 To UBound(current): change(i) = current(i) - previous(i): Next i
        If Not solver.SelectSpatialDirectionControl(previous, current, change, projection, center, recent) Then Exit Function
        preferred = GeomMin(1#, (1# - 0.5 * band - use) / (use - before))
        widths = Array(preferred, 0.5 * preferred, 0.25 * preferred, 1.5 * preferred, 2# * preferred)
        For Each share In widths
            If mBudget.IsExpired Then Exit Function
            distance = CDbl(share) * recent: guess = at + CDbl(share) * (at - last): goal = current
            For i = 1 To UBound(current): goal(i) = current(i) + share * change(i): Next i
            If solver.TryJointArcCorrection(mOffset, mDirection, projection, center + distance, 0#, goal, guess, at, _
                    distance, 1#, mAbsolute, mRelative, cjcNormalizedMinimax, found, calls) Then
                utilization = solver.GoverningMaterialUse(False, point, kind, steel, side)
                If kind = cplConcreteCompression And utilization > use And utilization <= 1# And _
                        steel <= 1# And found > 0# And found <= mMaxLambda Then
                    solver.CopyTrial field, actual
                    If solver.SpatialFieldDistance(current, field) <= 2# * distance Then
                        If utilization < mBandFloor Then
                            AcceptOrdinary solver, field, actual, 1#, found
                            previous = current: current = field: last = at: at = found: before = use: use = utilization
                            accepted = True
                            Exit For
                        End If
                        remainder = Abs(found - at) * (1# - utilization) / (utilization - use)
                        If solver.TrialLambdaUncertainty(mAbsolute, 0#, uncertainty, componentwise:=True) Then
                            If uncertainty + remainder <= mAccuracy.MaterialTolerance(found, found, verifiedDesignLoad:=mDesign) Then
                                AcceptOrdinary solver, field, actual, 1#, found
                                mLimitLambda = found: mLimitPoint = point: mLimitSide = side: mUse = utilization
                                mUncertainty = uncertainty: mRemainder = remainder
                                CompleteMaterialFromSavedPlanes = True
                                Exit Function
                            End If
                        End If
                    End If
                End If
            End If
            solver.DiscardStep
        Next share
        If Not accepted Then Exit For
    Next stage
End Function
