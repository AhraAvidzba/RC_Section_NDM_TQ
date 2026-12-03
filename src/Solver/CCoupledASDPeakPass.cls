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
Private mPeakIndex As Long, mPeak As Double, mPeakError As Double, mTailError As Double
Private mHasLeading As Boolean, mLeadingFactor As Double, mLeadingError As Double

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
        Optional ByVal otherPeakLower As Double = 0#, Optional ByVal recorded As CCoupledASDPeakGuide = Nothing) As Boolean
    If nominal <= 0# Or fields.Count < 2 Or trace.Count <> fields.Count Then Exit Function
    Dim previous() As Double, anchor() As Double, field() As Double, gradient() As Double
    Dim oldValue As Double, value As Double, startValue As Double, factor As Double, previousFactor As Double, fraction As Double
    previous = fields(fields.Count - 1): anchor = fields(fields.Count)
    trace.ReadPoint fields.Count - 1, fraction, previousFactor: If fraction <> 1# Then Exit Function
    trace.ReadPoint fields.Count, fraction, factor: If fraction <> 1# Then Exit Function
    If Not solver.ReplayAcceptedFields(fields, fields.Count - 1) Then Exit Function
    oldValue = equation.Measure(previous, False, gradient)
    If Not solver.ReplayAcceptedFields(fields, fields.Count) Then Exit Function
    value = equation.Measure(anchor, False, gradient)
    If value <= oldValue Then Exit Function
    startValue = value: mPeakIndex = 0: mPeak = previousMaximum
    If Not refine Then guide.AddPoint value, factor, anchor
    If Not recorded Is Nothing Then recorded.AddPoint value, factor, anchor
    Dim target As Double, nextLevel As Double, increment As Double, ratio As Double, trial As Double, nextValue As Double
    Dim prediction() As Double, estimate As Double, solved As Boolean, guided As Boolean, chord As Boolean
    Dim i As Long, method As Long, reductions As Long, stepIndex As Long, havePeakError As Boolean, haveTailError As Boolean
    Dim active As ICoupledFieldConstraint
    For stepIndex = 1 To probeLimit
        nextLevel = startValue + stepIndex * nominal: target = nextLevel
        Do While target > value
            If solver.WallTimeExpired Or probes >= probeLimit Then Exit Function
            increment = target - value: ratio = increment / (value - oldValue)
            solved = False
            For method = 1 To 3
                guided = False: chord = (method = 3)
                If method = 1 And refine Then guided = guide.TryPredict(value, target, anchor, factor, prediction, estimate)
                If method = 2 And Not refine Then chord = True
                If Not guided Then
                    prediction = anchor
                    For i = 1 To UBound(anchor): prediction(i) = anchor(i) + ratio * (anchor(i) - previous(i)): Next i
                    estimate = factor + ratio * (factor - previousFactor)
                End If
                Set active = Nothing
                If Not guided And Not chord Then Set active = equation
                solved = CorrectTarget(solver, equation, active, offset, direction, prediction, estimate, target, increment, _
                    maximumFactor, absoluteTolerance, relativeTolerance, iterations, probes, probeLimit, guided, policy, field, trial, nextValue)
                If solved Then Exit For
                solver.DiscardStep
                If solver.WallTimeExpired Or probes >= probeLimit Or chord Then Exit For
                If Not guided And refine Then method = 2
            Next method
            If solved Then
                If trial >= mPeak Then
                    mHasLeading = havePeakError And mPeakIndex = fields.Count
                    mLeadingFactor = mPeak: mLeadingError = mPeakError
                    havePeakError = solver.TrialLambdaUncertainty(absoluteTolerance, relativeTolerance, mPeakError)
                    mPeak = trial: mPeakIndex = fields.Count + 1
                End If
                haveTailError = False
                If havePeakError And trial < mPeak Then
                    If policy.HasRequiredPeakDrop(mPeak, mPeakError, trial, 0#) Then _
                        haveTailError = solver.TrialLambdaUncertainty(absoluteTolerance, relativeTolerance, mTailError)
                End If
                solver.AcceptStep: fields.Add field: trace.Add 1#, trial
                If Not refine Then guide.AddPoint nextValue, trial, field
                If Not recorded Is Nothing Then recorded.AddPoint nextValue, trial, field
                previous = anchor: anchor = field: previousFactor = factor: factor = trial
                oldValue = value: value = nextValue: reductions = 0
                If havePeakError And haveTailError Then
                    If policy.HasRequiredPeakDrop(mPeak, mPeakError, trial, mTailError) Then
                        If otherPeakLower <= 0# Or trial + mTailError <= (1# - policy.PeakDropPercent / 100#) * otherPeakLower Then
                            Follow = True: Exit Function
                        End If
                    End If
                End If
                If target = nextLevel Then Exit Do
                target = nextLevel
            Else
                reductions = reductions + 1
                If reductions > 4 Then Exit Function
                target = value + increment / 2#
            End If
        Loop
    Next stepIndex
End Function

' Уточняет равновесное поле на заданном уровне деформации и проверяет допустимость пробного состояния.
Private Function CorrectTarget(ByVal solver As CCoupledNewtonSolver, ByVal equation As CCoupledASDMeanTension, _
        ByVal active As ICoupledFieldConstraint, ByRef offset() As Double, ByRef direction() As Double, _
        ByRef prediction() As Double, ByVal estimate As Double, ByVal target As Double, ByVal increment As Double, _
        ByVal maximumFactor As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal iterations As Long, ByRef probes As Long, ByVal probeLimit As Long, ByVal guided As Boolean, ByVal policy As CCoupledSearchAccuracy, _
        ByRef field() As Double, ByRef trial As Double, ByRef nextValue As Double) As Boolean
    Dim gradient() As Double, linearTarget As Double, attained As Double, rowScale As Double, seed As Variant
    Dim i As Long, correction As Long, actual() As Double, concreteUse As Double, steelUse As Double, critical As Long, kind As Long
    For correction = 1 To 6
        If solver.WallTimeExpired Or probes >= probeLimit Then Exit Function
        attained = equation.Measure(prediction, True, gradient): linearTarget = target - attained
        rowScale = solver.MeanTensionRowScale(offset, direction, estimate, increment, absoluteTolerance, relativeTolerance)
        Dim hasGradient As Boolean: hasGradient = False
        For i = 1 To UBound(gradient)
            If gradient(i) <> 0# Then hasGradient = True
            linearTarget = linearTarget + gradient(i) * prediction(i): gradient(i) = gradient(i) * rowScale
        Next i
        If Not hasGradient Then Exit Function
        equation.BeginTrial target, rowScale: seed = prediction: probes = probes + 1
        If Not solver.TryDeformationStep(offset, direction, gradient, linearTarget * rowScale, estimate, trial, _
                absoluteTolerance, relativeTolerance, iterations, initialField:=seed, allowHybridRecovery:=Not guided, fieldConstraint:=active) Then Exit Function
        solver.copyTrial field, actual
        nextValue = equation.Measure(field, False, gradient)
        solver.ReadSpatialMaterialUtilization concreteUse, steelUse, critical, kind
        If trial < 0# Or trial > maximumFactor Or GeomMax(concreteUse, steelUse) >= 1# Or policy.IsMaterialStrainLocalized(GeomMax(concreteUse, steelUse)) Then
            solver.DiscardStep: Exit Function
        End If
        If Abs(nextValue - target) <= 0.001 * increment Then CorrectTarget = True: Exit Function
        solver.DiscardStep: prediction = field: estimate = trial
    Next correction
End Function
