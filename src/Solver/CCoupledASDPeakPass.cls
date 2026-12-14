VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDPeakPass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Одна ветвь равновесий при управлении средней эквивалентной деформацией растяжения ASD.
Private mPausedForSpatialContinuation As Boolean
Private mSpatialWitnessOutgrown As Boolean
Private mProvisionalPeakOutgrown As Boolean
Private Const MAX_STEP_REDUCTIONS As Long = 4
Private mPeakIndex As Long, mPeak As Double, mPeakError As Double, mTailError As Double
Private mHasLeading As Boolean, mLeadingFactor As Double, mLeadingError As Double
Private mHasPeakError As Boolean, mHasTailError As Boolean
Private mHeldFields As Collection, mHeldTrace As CCoupledLoadTrace
Private mHeldCount As Long, mHeldLevel As Long
Private mHeldNominal As Double, mStartValue As Double, mOldValue As Double, mValue As Double, mHeldTarget As Double

' Остановиться можно только после принятого равновесия или перед новой пробой с тем же материальным состоянием.
Friend Property Get CanResume() As Boolean
    CanResume = (mHeldCount > 0)
End Property

' Хранит номер ступени и контрольные координаты. Материал восстанавливается по всему принятому префиксу.
Private Sub Hold(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal nominal As Double, _
        ByVal level As Long, ByVal target As Double, ByVal oldValue As Double, ByVal value As Double)
    Set mHeldFields = fields: Set mHeldTrace = trace
    mHeldCount = fields.Count: mHeldLevel = level: mHeldTarget = target
    mHeldNominal = nominal: mOldValue = oldValue: mValue = value
End Sub

' Проверяет, различимы ли по нагрузке два максимума и непосредственно предшествующее равновесие этой ветви.
Friend Function LeadingLoadUnresolved(ByVal other As CCoupledASDPeakPass) As Boolean
    If Not mHasLeading Then Exit Function
    Dim low As Double, high As Double, uncertainty As Double
    low = GeomMin(mLeadingFactor, other.PeakFactor): high = GeomMax(mPeak, other.PeakFactor)
    uncertainty = GeomMin(mLeadingError, GeomMin(mPeakError, other.PeakUncertainty))
    LeadingLoadUnresolved = (high - low <= uncertainty)
End Function

' Возвращает номер равновесного состояния с наибольшим множителем на пройденном участке.
Friend Property Get PeakIndex() As Long
    PeakIndex = mPeakIndex
End Property
' Возвращает наибольший множитель нагрузки на рассмотренной траектории.
Friend Property Get PeakFactor() As Double
    PeakFactor = mPeak
End Property
' Возвращает численную оценку погрешности множителя нагрузки в вершине.
Friend Property Get PeakUncertainty() As Double
    PeakUncertainty = mPeakError
End Property
' Возвращает численную оценку погрешности множителя в точке проверки спада.
Friend Property Get TailUncertainty() As Double
    TailUncertainty = mTailError
End Property

' Решает последовательность равновесий до заданного спада, сохраняя поля и оценку погрешности пика.
Friend Function Follow(ByVal solver As CCoupledNewtonSolver, ByVal equation As CCoupledASDMeanTension, _
        ByRef offset() As Double, ByRef direction() As Double, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal nominal As Double, ByVal previousMaximum As Double, ByVal maximumFactor As Double, ByVal policy As CCoupledSearchAccuracy, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal iterations As Long, _
        ByRef probes As Long, ByVal probeLimit As Long, ByVal guide As CCoupledASDPeakGuide, ByVal refine As Boolean, _
        Optional ByVal otherPeakLower As Double = 0#, Optional ByVal recorded As CCoupledASDPeakGuide = Nothing, Optional ByVal shoulderOnly As Boolean = False, _
        Optional ByVal absoluteGuide As Boolean = False, Optional ByVal growTail As Boolean = False, _
        Optional ByVal higherPeakUpper As Double = 0#, _
        Optional ByVal checkOvershoot As Boolean = False, Optional ByVal recoveredPeakLower As Double = 0#, Optional ByVal earlierGuide As CCoupledASDPeakGuide = Nothing, _
        Optional ByVal useMatchedSpacing As Boolean = False, _
        Optional ByVal pauseAfterRecovery As Boolean = False, Optional ByVal provisionalPeakUpper As Double = 0#) As Boolean
    mPausedForSpatialContinuation = False
    mProvisionalPeakOutgrown = False
    If nominal <= 0# Or fields.Count < 2 Or trace.Count <> fields.Count Then Exit Function
    Dim previous() As Double, anchor() As Double, field() As Double, gradient() As Double
    Dim oldValue As Double, value As Double, startValue As Double, factor As Double, previousFactor As Double, fraction As Double
    previous = fields(fields.Count - 1): anchor = fields(fields.Count)
    trace.ReadPoint fields.Count - 1, fraction, previousFactor: If fraction <> 1# Then Exit Function
    trace.ReadPoint fields.Count, fraction, factor: If fraction <> 1# Then Exit Function
    Dim matchedTail As Boolean, higherAccepted As Long
    matchedTail = useMatchedSpacing And growTail And CanResume And Not (earlierGuide Is Nothing)
    Dim initialLevel As Long: initialLevel = 1
    If CanResume Then
        If Not (fields Is mHeldFields) Or Not (trace Is mHeldTrace) Or fields.Count <> mHeldCount Or nominal <> mHeldNominal Then _
            Err.Raise 5, "CCoupledASDPeakPass", "Изменены поля или шаг возобновляемого прохода."
        If Not solver.ReplayAcceptedFields(fields, fields.Count) Then Exit Function
        oldValue = mOldValue: value = mValue: initialLevel = mHeldLevel
        If mHasPeakError And mHasTailError Then
            If policy.HasRequiredPeakDrop(mPeak, mPeakError, factor, mTailError) Then
                If otherPeakLower <= 0# Or factor + mTailError <= (1# - policy.PeakDropPercent / 100#) * otherPeakLower Then
                    Follow = True: Exit Function
                End If
            End If
        End If
    Else
        If Not solver.ReplayAcceptedFields(fields, fields.Count - 1) Then Exit Function
        ' После точного восстановления читается принятая координата состояния.
        Dim highest As Double
        If absoluteGuide Then
            oldValue = equation.AcceptedMean(highest)
        Else
            oldValue = equation.Measure(previous, False, gradient)
        End If
        If Not solver.ReplayAcceptedFields(fields, fields.Count) Then Exit Function
        If absoluteGuide Then
            value = equation.AcceptedMean(highest)
        Else
            value = equation.Measure(anchor, False, gradient)
        End If
        If value <= oldValue Then Exit Function
        mStartValue = value: mPeakIndex = 0: mPeak = previousMaximum
        If Not refine Then guide.AddPoint value, factor, anchor
        If Not recorded Is Nothing Then recorded.AddPoint value, factor, anchor
    End If
    startValue = mStartValue
    Dim target As Double, nextLevel As Double, increment As Double, ratio As Double, trial As Double, nextValue As Double
    Dim prediction() As Double, estimate As Double, solved As Boolean, guided As Boolean, chord As Boolean
    Dim i As Long, method As Long, reductions As Long, stepIndex As Long
    Dim active As ICoupledFieldConstraint
    Dim belowShoulder As Boolean, shoulderError As Double
    Dim tailGrid As Boolean, tailStep As Double, falling As Long, signedAdvance As Double, referenceIncrement As Double
    Dim hasDecline As Boolean, hasRecovery As Boolean, descendingSteps As Long
    tailStep = nominal
    For stepIndex = initialLevel To probeLimit
        If tailGrid Then
            nextLevel = value + tailStep
        Else
            nextLevel = startValue + stepIndex * nominal
        End If
        target = nextLevel
        If mHeldCount > 0 Then target = mHeldTarget: mHeldCount = 0
        Do While target > value
            If solver.WallTimeExpired Or probes >= probeLimit Then Exit Function
            If shoulderOnly And refine Then
                If Not guide.CoversTarget(target) Then
                    Hold fields, trace, nominal, stepIndex, target, oldValue, value
                    Exit Function
                End If
            End If
            increment = target - value: ratio = increment / (value - oldValue)
            solved = False
            For method = 1 To 3
                guided = False: chord = (method = 3)
                If method = 1 And refine Then
                    If absoluteGuide Then
                        guided = guide.TryPredictTarget(target, prediction, estimate)
                    Else
                        guided = guide.TryPredict(value, target, anchor, factor, prediction, estimate)
                    End If
                    If Not guided And Not (earlierGuide Is Nothing) Then
                        guided = earlierGuide.TryPredict(value, target, anchor, factor, prediction, estimate)
                    End If
                End If
                If method = 2 And Not refine Then chord = True
                If Not guided Then
                    prediction = anchor
                    For i = 1 To UBound(anchor): prediction(i) = anchor(i) + ratio * (anchor(i) - previous(i)): Next i
                    estimate = factor + ratio * (factor - previousFactor)
                End If
                Set active = Nothing
                If (Not guided Or absoluteGuide) And Not chord Then Set active = equation
                ' После неудачного нелинейного шага сначала пробуем линейную меру и деление интервала.
                ' Глобальный резерв для обеих мер используется при исчерпании локального дробления.
                Dim allowHybrid As Boolean
                allowHybrid = Not guided And (Not chord Or refine Or reductions >= MAX_STEP_REDUCTIONS)
                ' В первом скалярном разбиении сначала проверяем дешёвые поправки и дробление.
                ' Резерв остаётся доступен при исчерпании локального дробления.
                If Not refine And Not chord And reductions < MAX_STEP_REDUCTIONS Then
                    If policy.StopAfterFirstPeak Then allowHybrid = False
                End If
                solved = CorrectTarget(solver, equation, active, offset, direction, prediction, estimate, target, increment, _
                    maximumFactor, absoluteTolerance, relativeTolerance, iterations, probes, probeLimit, allowHybrid, policy, field, trial, nextValue)
                If solved Then Exit For
                solver.DiscardStep
                If solver.WallTimeExpired Or probes >= probeLimit Or chord Then Exit For
                If Not guided And refine Then method = 2
            Next method
            If solved And checkOvershoot And increment > nominal Then
                solved = solver.SpatialIncrementAdvances(previous, anchor, field, signedAdvance, referenceIncrement)
                If solved Then solved = (solver.SpatialFieldDistance(anchor, field) <= 2# * ratio * referenceIncrement)
                If Not solved Then solver.DiscardStep
            End If
            If solved And matchedTail And tailGrid And increment > nominal Then
                If trial >= mPeak - 2# * mPeakError And factor < mPeak - 2# * mPeakError Then
                    solved = False: solver.DiscardStep
                End If
            End If
            If solved Then
                If matchedTail And tailGrid And mHasPeakError And trial < mPeak - 2# * mPeakError Then
                    ' Следующая ступень опирается на фактическое разбиение уже пройденного участка.
                    ' Небольшой локальный подъём на спаде не требует заново локализовывать достигнутую вершину.
                    Dim cap As Double
                    cap = GeomMax(4# * nominal, guide.LocalStep(nextValue))
                    cap = GeomMax(cap, earlierGuide.LocalStep(nextValue))
                    tailStep = GeomMin(cap, GeomMax(nominal, 2# * increment))
                ElseIf growTail Then
                    If trial < factor And mHasPeakError Then
                        falling = falling + 1
                        If falling >= 3 And mPeak - trial > GeomMax(2# * mPeakError, mPeak * policy.PeakDropPercent / 500#) Then
                            tailGrid = True
                            tailStep = GeomMin(4# * nominal, GeomMax(nominal, 2# * increment))
                        End If
                    Else
                        falling = 0: tailStep = nominal
                    End If
                End If
                If pauseAfterRecovery Then
                    Dim resolution As Double: resolution = 0.000000000002 * (1# + Abs(factor))
                    If trial < factor - resolution Then
                        hasDecline = True: descendingSteps = descendingSteps + 1
                    Else
                        descendingSteps = 0
                        If hasDecline And trial > mPeak + resolution Then hasRecovery = True
                    End If
                End If
                If trial >= mPeak Then
                    mHasLeading = mHasPeakError And mPeakIndex = fields.Count
                    mLeadingFactor = mPeak: mLeadingError = mPeakError
                    mHasPeakError = solver.TrialLambdaUncertainty(absoluteTolerance, relativeTolerance, mPeakError)
                    mPeak = trial: mPeakIndex = fields.Count + 1
                End If
                belowShoulder = False
                Dim stopForShoulder As Boolean
                stopForShoulder = shoulderOnly Or (higherPeakUpper > 0# And mPeak - mPeakError > higherPeakUpper)
                If recoveredPeakLower > 0# And mPeakIndex > 0 And mHasPeakError Then
                    If mPeak + mPeakError >= recoveredPeakLower Then stopForShoulder = True
                End If
                If stopForShoulder And mHasPeakError And trial < mPeak - mPeakError And (refine Or fields.Count > mPeakIndex) Then
                    If solver.TrialLambdaUncertainty(absoluteTolerance, relativeTolerance, shoulderError) Then _
                        belowShoulder = (trial + shoulderError < mPeak - mPeakError)
                End If
                mHasTailError = False
                If mHasPeakError And trial < mPeak Then
                    If policy.HasRequiredPeakDrop(mPeak, mPeakError, trial, 0#) Then _
                        mHasTailError = solver.TrialLambdaUncertainty(absoluteTolerance, relativeTolerance, mTailError)
                End If
                solver.AcceptStep: fields.Add field: trace.Add 1#, trial
                If Not refine Then guide.AddPoint nextValue, trial, field
                If Not recorded Is Nothing Then recorded.AddPoint nextValue, trial, field
                If provisionalPeakUpper > 0# Then
                    If trial > factor And mHasPeakError And trial - mPeakError > provisionalPeakUpper Then
                        higherAccepted = higherAccepted + 1
                        If higherAccepted >= 2 Then mProvisionalPeakOutgrown = True: Exit Function
                    Else
                        higherAccepted = 0
                    End If
                End If
                previous = anchor: anchor = field: previousFactor = factor: factor = trial
                oldValue = value: value = nextValue: reductions = 0
                If mHasPeakError And mHasTailError Then
                    If policy.HasRequiredPeakDrop(mPeak, mPeakError, trial, mTailError) Then
                        If otherPeakLower <= 0# Or trial + mTailError <= (1# - policy.PeakDropPercent / 100#) * otherPeakLower Then
                            If shoulderOnly Then HoldAfterStep fields, trace, nominal, stepIndex, target, nextLevel, oldValue, value
                            Follow = True: Exit Function
                        End If
                    End If
                End If
                If pauseAfterRecovery And Not growTail And hasRecovery And descendingSteps >= 2 Then
                    pauseAfterRecovery = False
                    HoldAfterStep fields, trace, nominal, stepIndex, target, nextLevel, oldValue, value
                    mPausedForSpatialContinuation = True: Follow = belowShoulder: Exit Function
                End If
                If belowShoulder Then
                    HoldAfterStep fields, trace, nominal, stepIndex, target, nextLevel, oldValue, value
                    Follow = True: Exit Function
                End If
                If target = nextLevel Then Exit Do
                target = nextLevel
            Else
                reductions = reductions + 1
                If reductions > MAX_STEP_REDUCTIONS Then Exit Function
                target = value + increment / 2#
            End If
        Loop
    Next stepIndex
End Function

 ' Возобновление продолжает исходную сетку, включая остаток ранее разделённой ступени.
Private Sub HoldAfterStep(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal nominal As Double, _
        ByVal level As Long, ByVal target As Double, ByVal nextLevel As Double, ByVal oldValue As Double, ByVal value As Double)
    If target = nextLevel Then
        level = level + 1: nextLevel = mStartValue + level * nominal
    End If
    Hold fields, trace, nominal, level, nextLevel, oldValue, value
End Sub

' Уточняет равновесное поле на заданном уровне деформации и проверяет допустимость пробного состояния.
Friend Function CorrectTarget(ByVal solver As CCoupledNewtonSolver, ByVal equation As CCoupledASDMeanTension, _
        ByVal active As ICoupledFieldConstraint, ByRef offset() As Double, ByRef direction() As Double, _
        ByRef prediction() As Double, ByVal estimate As Double, ByVal target As Double, ByVal increment As Double, _
        ByVal maximumFactor As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal iterations As Long, ByRef probes As Long, ByVal probeLimit As Long, ByVal allowHybrid As Boolean, ByVal policy As CCoupledSearchAccuracy, _
        ByRef field() As Double, ByRef trial As Double, ByRef nextValue As Double, Optional ByVal allowMaterialBand As Boolean = False, Optional ByRef usePowellCorrection As Boolean = False) As Boolean
    Dim gradient() As Double, linearTarget As Double, attained As Double, rowScale As Double, seed As Variant
    Dim i As Long, correction As Long, actual() As Double, concreteUse As Double, steelUse As Double, critical As Long, kind As Long
    For correction = 1 To 6
        If solver.WallTimeExpired Or probes >= probeLimit Then Exit Function
        attained = equation.measure(prediction, True, gradient): linearTarget = target - attained
        rowScale = solver.MeanTensionRowScale(offset, direction, estimate, increment, absoluteTolerance, relativeTolerance)
        Dim hasGradient As Boolean: hasGradient = False
        For i = 1 To UBound(gradient)
            If gradient(i) <> 0# Then hasGradient = True
            linearTarget = linearTarget + gradient(i) * prediction(i): gradient(i) = gradient(i) * rowScale
        Next i
        If Not hasGradient Then Exit Function
        equation.BeginTrial target, rowScale: seed = prediction: probes = probes + 1
        Dim solved As Boolean: solved = False
        If Not usePowellCorrection Then
            solved = solver.TryDeformationStep(offset, direction, gradient, linearTarget * rowScale, estimate, trial, _
                absoluteTolerance, relativeTolerance, iterations, initialField:=seed, allowHybridRecovery:=allowHybrid, fieldConstraint:=active)
        End If
        If Not solved And allowMaterialBand And allowHybrid And Not solver.WallTimeExpired Then
            solved = solver.TryMeanTensionPowellCorrection(offset, direction, active, prediction, estimate, trial, absoluteTolerance, _
                relativeTolerance, 72, solver.MeanTensionStressScale(rowScale) * (0.001 * increment))
            If solved Then usePowellCorrection = True
        End If
        If Not solved Then Exit Function
        solver.copyTrial field, actual
        nextValue = equation.measure(field, False, gradient)
        solver.ReadSpatialMaterialUtilization concreteUse, steelUse, critical, kind
        If trial < 0# Or trial > maximumFactor Or GeomMax(concreteUse, steelUse) > 1# Or _
                (Not allowMaterialBand And (GeomMax(concreteUse, steelUse) >= 1# Or _
                policy.IsMaterialStrainLocalized(GeomMax(concreteUse, steelUse)))) Then
            solver.DiscardStep: Exit Function
        End If
        If Abs(nextValue - target) <= 0.001 * increment Then CorrectTarget = True: Exit Function
        solver.DiscardStep: prediction = field: estimate = trial
    Next correction
End Function


' Принимает подтверждённые характеристики независимого прохода через активацию бетона.
Friend Sub UseActivationPass(ByVal record As CCoupledASDActivationPass)
    mPeak = record.PeakFactor: mPeakIndex = record.PeakIndex
    mPeakError = record.PeakUncertainty: mTailError = record.TailUncertainty
    If mPeak <= 0# Or mPeakError <= 0# Or mTailError <= 0# Then Err.Raise 5, "CCoupledASDPeakPass", "Нужны нагрузка и оценки погрешности принятого прохода."
    mHasPeakError = True: mHasTailError = True
End Sub


' Измеряет пространственное продолжение ветви после восстановления нагрузки и двух спадов.
Private Sub ContinueSpatialTail(ByVal solver As CCoupledNewtonSolver, ByRef offset() As Double, _
        ByRef direction() As Double, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal maximumFactor As Double, ByRef probes As Long, ByVal probeLimit As Long, _
        ByVal absTol As Double, ByVal relTol As Double, ByVal maxIterations As Long, ByVal policy As CCoupledSearchAccuracy)
    If policy.StopAfterFirstPeak Then
        Dim startCount As Long: startCount = fields.Count
        ContinueJointSpatialTail solver, offset, direction, fields, trace, maximumFactor, probes, probeLimit, _
            absTol, relTol, maxIterations, policy
        If fields.Count > startCount Or solver.WallTimeExpired Then Exit Sub
    End If
    Dim previous() As Double, current() As Double, seed() As Double, row() As Double, field() As Double, actual() As Double
    Dim target As Double, estimate As Double, factor As Double, fraction As Double, reached As Double, width As Double, startWidth As Double
    Dim distance As Double, advance As Double, reference As Double, forceUse As Double
    Dim stepIndex As Long, attempt As Long, solved As Boolean
    previous = fields(fields.Count - 1): current = fields(fields.Count)
    trace.ReadPoint fields.Count, fraction, factor
    width = 0.5 * solver.SpatialFieldDistance(previous, current): startWidth = width
    For stepIndex = 1 To 12
        If width <= 0# Or solver.WallTimeExpired Then Exit Sub
        solved = False
        For attempt = 1 To 4
            If probes >= probeLimit Or solver.WallTimeExpired Then Exit Sub
            probes = probes + 1
            solved = solver.TryPredictSpatialContinuation(offset, direction, previous, current, factor, width, _
                seed, estimate, row, target, atAccepted:=True, correctAnchor:=True, absoluteTolerance:=absTol, relativeTolerance:=relTol)
            If solved Then solved = solver.TryGuidedEquilibrium(offset, direction, row, target, estimate, reached, _
                seed, width, absTol, relTol, CLng(GeomMin(12, maxIterations)), fullSectionCorrection:=True)
            If solved Then
                solver.CopyTrial field, actual
                distance = solver.SpatialFieldDistance(current, field)
                forceUse = solver.CandidateEquilibriumUse(absTol, relTol)
                solved = reached > 0# And reached <= maximumFactor And distance <= 2# * width And forceUse <= 1# And _
                    solver.GoverningMaterialUse(False) <= 1# And solver.SpatialIncrementAdvances(previous, current, field, advance, reference)
            End If
            If solved Then Exit For
            solver.DiscardStep: width = width * 0.5
        Next attempt
        If Not solved Then Exit Sub
        solver.AcceptStep: fields.Add field: trace.Add 1#, reached
        previous = current: current = field: factor = reached
        If distance < 1.35 * width And forceUse < 0.5 Then width = GeomMin(3# * startWidth, 1.2 * width)
        If policy.HasRequiredPeakDrop(mPeak, 2# * policy.PeakTolerance(mPeak), reached, 0#) Then Exit Sub
    Next stepIndex
End Sub

' Сигнализирует о сохранённой точке перехода к отдельному пространственному уточнению.
Friend Property Get PausedForSpatialContinuation() As Boolean
    PausedForSpatialContinuation = mPausedForSpatialContinuation
End Property

' Два последовательных принятых состояния превышают верхнюю оценку первоначальной вершины.
Friend Property Get ProvisionalPeakOutgrown() As Boolean
    ProvisionalPeakOutgrown = mProvisionalPeakOutgrown
End Property



' Продолжает пространственную пробу по копии действующего скалярного префикса.
' Исходный журнал и его скалярная координата сохраняются для возобновления.
Friend Sub FollowSpatialTail(ByVal solver As CCoupledNewtonSolver, ByRef offset() As Double, _
        ByRef direction() As Double, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal maximumFactor As Double, ByRef probes As Long, ByVal probeLimit As Long, _
        ByVal absTol As Double, ByVal relTol As Double, ByVal maxIterations As Long, ByVal policy As CCoupledSearchAccuracy)
    If Not CanResume Or (fields Is mHeldFields) Or (trace Is mHeldTrace) Or fields.Count <> mHeldCount Or trace.Count <> mHeldCount Then _
        Err.Raise 5, "CCoupledASDPeakPass", "Пространственная проба требует копии сохранённого префикса равновесий."
    mSpatialWitnessOutgrown = False
    ContinueSpatialTail solver, offset, direction, fields, trace, maximumFactor, probes, probeLimit, absTol, relTol, maxIterations, policy
End Sub

' Отмечает выход вспомогательной пробы за окрестность её раннего максимума.
Friend Property Get SpatialWitnessOutgrown() As Boolean
    SpatialWitnessOutgrown = mSpatialWitnessOutgrown
End Property


' Продолжает быстрый поиск по совместной дуге с упругим масштабом изменения нагрузки.
Private Sub ContinueJointSpatialTail(ByVal solver As CCoupledNewtonSolver, ByRef offset() As Double, _
        ByRef direction() As Double, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal maximumFactor As Double, ByRef probes As Long, ByVal probeLimit As Long, _
        ByVal absTol As Double, ByVal relTol As Double, ByVal maxIterations As Long, ByVal policy As CCoupledSearchAccuracy)
    Dim weight As Double: weight = solver.JointElasticWeight(direction)
    If weight <= 0# Then Exit Sub
    solver.UseJointSpectralTangent
    Dim a() As Double, b() As Double, seed() As Double, row() As Double, field() As Double, actual() As Double
    Dim physicalWidth As Double, totalWidth As Double, width As Double, baseWidth As Double, arc As Double
    Dim prior As Double, latest As Double, guess As Double, reached As Double, fraction As Double, target As Double
    Dim gap As Double, advance As Double, distance As Double, projection As Double, change As Double, forceUse As Double, reference As Double
    Dim i As Long, stepIndex As Long, attempt As Long, method As Long, degree As Long, ready As Boolean, solved As Boolean
    Dim peakLoad As Double, peakError As Double, tailError As Double, hasPeak As Boolean, tailLocated As Boolean
    Dim earlyUpper As Double, higherAccepted As Long, possibleDrop As Boolean
    If policy.UserPeakRegrowth And mHasPeakError And mPeak > 0# Then _
        earlyUpper = mPeak + mPeakError + policy.PeakTolerance(mPeak)
    peakLoad = mPeak: peakError = mPeakError: hasPeak = mHasPeakError
    a = fields(fields.Count - 1): b = fields(fields.Count)
    trace.ReadPoint fields.Count - 1, fraction, prior: trace.ReadPoint fields.Count, fraction, latest
    physicalWidth = solver.SpatialFieldDistance(a, b): change = weight * (latest - prior)
    baseWidth = Sqr(physicalWidth * physicalWidth + change * change): width = 0.5 * baseWidth
    If width <= 0# Then Exit Sub
    For stepIndex = 1 To probeLimit
        solved = False
        For attempt = 1 To MAX_STEP_REDUCTIONS
            For method = 1 To 2
                If probes >= probeLimit Or solver.WallTimeExpired Then Exit Sub
                ready = True
                If method = 2 Then
                    ready = solver.TryPredictSpatialContinuation(offset, direction, a, b, latest, width, _
                        seed, guess, row, target, atAccepted:=True, correctAnchor:=True, _
                        absoluteTolerance:=absTol, relativeTolerance:=relTol)
                Else
                    seed = b: change = weight * (latest - prior)
                    physicalWidth = solver.SpatialFieldDistance(a, b)
                    totalWidth = Sqr(physicalWidth * physicalWidth + change * change)
                    If totalWidth <= 0# Then Exit Sub
                    For i = 1 To UBound(b): seed(i) = b(i) + width / totalWidth * (b(i) - a(i)): Next i
                    guess = latest + width / totalWidth * (latest - prior)
                End If
                forceUse = 1E+100: gap = 1E+100: reached = 0#
                If ready And guess > 0# And guess <= maximumFactor Then
                    field = seed
                    For i = 1 To UBound(b): field(i) = seed(i) - b(i): Next i
                    If solver.SelectSpatialDirectionControl(b, seed, field, row, target, physicalWidth) Then
                        change = weight * (guess - latest)
                        arc = Sqr(physicalWidth * physicalWidth + change * change)
                        If arc > 0# Then
                            projection = weight * change / arc: target = projection * guess
                            For degree = 1 To UBound(row)
                                row(degree) = row(degree) * physicalWidth / arc
                                target = target + row(degree) * seed(degree)
                            Next degree
                            probes = probes + 1
                            Dim original As Variant: original = seed
                            solved = solver.TryDeformationStep(offset, direction, row, target, guess, reached, absTol, relTol, _
                                maxIterations, initialField:=original, spatialArcRadius:=arc, _
                                spatialArcLoadWeight:=weight, spatialArcBaseLambda:=latest)
                            If solved Then
                                solver.CopyTrial field, actual
                                distance = solver.SpatialFieldDistance(field, seed): change = weight * (reached - guess)
                                gap = Sqr(distance * distance + change * change) / arc
                                forceUse = solver.CandidateEquilibriumUse(absTol, relTol)
                                solved = forceUse <= 1# And reached > 0# And reached <= maximumFactor _
                                    And solver.GoverningMaterialUse(False) <= 1# _
                                    And solver.SpatialIncrementAdvances(a, b, field, advance, reference)
                            End If
                        End If
                    End If
                End If
                If solved Then Exit For
                solver.DiscardStep
            Next method
            If solved Then Exit For
            width = width * 0.5
            If width <= baseWidth / 256# Then Exit Sub
        Next attempt
        If Not solved Then Exit Sub
        If reached > peakLoad Then
            peakLoad = reached
            hasPeak = solver.TrialLambdaUncertainty(absTol, 0#, peakError, componentwise:=True)
        End If
        tailLocated = False
        If hasPeak And reached < peakLoad Then
            If policy.HasRequiredPeakDrop(peakLoad, peakError, reached, 0#) Then
                If solver.TrialLambdaUncertainty(absTol, 0#, tailError, componentwise:=True) Then _
                    tailLocated = policy.HasRequiredPeakDrop(peakLoad, peakError, reached, tailError)
            End If
        End If
        If earlyUpper > 0# And Not possibleDrop Then
            If hasPeak And reached < peakLoad Then
                ' Не бросаем проверку, если оценки равновесий допускают требуемый спад.
                If Not solver.TrialLambdaUncertainty(absTol, 0#, tailError, componentwise:=True) Then
                    possibleDrop = True
                Else
                    possibleDrop = policy.HasRequiredPeakDrop(peakLoad + peakError, 0#, GeomMax(0#, reached - tailError), 0#)
                End If
            End If
            If Not possibleDrop And reached > latest And reached = peakLoad And hasPeak And reached - peakError > earlyUpper Then
                higherAccepted = higherAccepted + 1
            Else
                higherAccepted = 0
            End If
        End If
        solver.AcceptStep: fields.Add field: trace.Add 1#, reached
        If higherAccepted >= 2 Then mSpatialWitnessOutgrown = True: Exit Sub
        a = b: b = field: prior = latest: latest = reached
        If gap <= 0.25 And forceUse <= 0.8 Then width = GeomMin(baseWidth, 1.3 * width)
        If tailLocated Then Exit Sub
    Next stepIndex
End Sub
