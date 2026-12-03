VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDActivationPass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Участок равновесной ветви через активацию растяжения бетона ASD
' ==========================================================================
Private mSolver As CCoupledNewtonSolver, mPolicy As CCoupledSearchAccuracy
Private mFields As Collection, mTrace As CCoupledLoadTrace
Private mFixed() As Double, mDirection() As Double
Private mPoint As Long, mStation As Long, mPeakIndex As Long, mProbes As Long, mProbeLimit As Long
Private mPeak As Double, mPeakError As Double, mTailError As Double, mMaximum As Double
Private mAbsoluteTolerance As Double, mRelativeTolerance As Double
Private Const LOCAL_FORCE_TOL As Double = 0.00000001
Private Const ARC_TOL As Double = 0.0000000001
Private Const RADIUS_ERROR As Double = 0.001
Private Const WITNESS_ERROR As Double = 0.0625

Friend Property Get Fields() As Collection
    Set Fields = mFields
End Property
Friend Property Get Trace() As CCoupledLoadTrace
    Set Trace = mTrace
End Property
Friend Property Get MaterialPoint() As Long
    MaterialPoint = mPoint
End Property
Friend Property Get Station() As Long
    Station = mStation
End Property
Friend Property Get PeakIndex() As Long
    PeakIndex = mPeakIndex
End Property
Friend Property Get PeakFactor() As Double
    PeakFactor = mPeak
End Property
Friend Property Get PeakUncertainty() As Double
    PeakUncertainty = mPeakError
End Property
Friend Property Get TailUncertainty() As Double
    TailUncertainty = mTailError
End Property
Friend Property Get ProbeCount() As Long
    ProbeCount = mProbes
End Property

' Строит собственное продолжение из восходящей части перед локальным максимумом.
Friend Function Follow(ByVal solver As CCoupledNewtonSolver, ByRef fixed() As Double, ByRef direction() As Double, _
        ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal anchorIndex As Long, _
        ByVal policy As CCoupledSearchAccuracy, ByVal absTol As Double, ByVal relTol As Double, _
        ByVal reachedLower As Double, ByVal maximumFactor As Double, ByVal probeLimit As Long, Optional ByVal guidePass As CCoupledASDActivationPass = Nothing) As Boolean
    If Not mSolver Is Nothing Then Err.Raise 5, "CCoupledASDActivationPass", "Проход уже начат."
    If anchorIndex < 2 Or anchorIndex > fields.Count Or trace.Count <> fields.Count Or reachedLower <= 0# Then Exit Function
    Set mSolver = solver: Set mPolicy = policy: mFixed = fixed: mDirection = direction
    mProbeLimit = probeLimit: mMaximum = maximumFactor: mAbsoluteTolerance = absTol: mRelativeTolerance = relTol
    If Not policy.StopAfterFirstPeak Or Not solver.HasPrincipalBoundaries Or solver.WallTimeExpired Then Exit Function
    Dim oldLoad As Double, currentLoad As Double, fraction As Double
    trace.ReadPoint anchorIndex - 1, fraction, oldLoad: If fraction <> 1# Then Exit Function
    trace.ReadPoint anchorIndex, fraction, currentLoad: If fraction <> 1# Or currentLoad <= oldLoad Then Exit Function
    If Not solver.ReplayAcceptedFields(fields, anchorIndex) Then Exit Function
    Set mFields = New Collection: Set mTrace = trace.CopyPrefix(anchorIndex)
    Dim i As Long: For i = 1 To anchorIndex: mFields.Add fields(i): Next i
    Dim previous() As Double, anchor() As Double, prediction() As Double, eventField() As Double, outgoing() As Double
    Dim length As Double, entry As Double, predictedDrive As Double, eventRatio As Double, options As Long, outgoingLoad As Double
    previous = fields(anchorIndex - 1): anchor = fields(anchorIndex)
    prediction = SecantField(previous, anchor, anchor, 1#)
    If Not solver.FindNextTensionActivation(prediction, mPoint, mStation, eventRatio, options) Then
        prediction = SecantField(previous, anchor, anchor, 2#)
        If Not solver.FindNextTensionActivation(prediction, mPoint, mStation, eventRatio, options) Then Exit Function
    End If
    If Not MaterialStep(prediction, 0#, currentLoad, eventField, mPeak) Then Exit Function
    If mPeak <= currentLoad Or Not solver.TrialLambdaUncertainty(absTol, relTol, mPeakError) Then Exit Function
    If mPeakError <= 0# Then Exit Function
    Accept eventField, mPeak: mPeakIndex = mFields.Count
    length = solver.SpatialFieldDistance(previous, anchor): If length <= 0# Then Exit Function
    prediction = SecantField(previous, anchor, eventField, GeomMin(1#, solver.SpatialFieldDistance(anchor, eventField) / length))
    If Not solver.ReadTensionDrive(eventField, mPoint, mStation, entry) Then Exit Function
    If Not solver.ReadTensionDrive(prediction, mPoint, mStation, predictedDrive) Then Exit Function
    If predictedDrive <= entry Then Exit Function
    If Not ResolveDeparture(eventField, prediction, entry, predictedDrive - entry, outgoing, outgoingLoad) Then Exit Function
    If outgoingLoad >= mPeak Then Exit Function
    Accept outgoing, outgoingLoad
    Dim arcGuide As CCoupledASDPeakGuide
    If Not guidePass Is Nothing Then
        If guidePass.MaterialPoint = mPoint And guidePass.Station = mStation Then Set arcGuide = guidePass.DepartureGuide()
    End If
    Follow = FollowDecline(eventField, outgoing, outgoingLoad, reachedLower, arcGuide)
End Function

Private Function SecantField(ByRef fromField() As Double, ByRef toField() As Double, ByRef origin() As Double, _
        ByVal ratio As Double) As Double()
    Dim result() As Double, i As Long: result = origin
    For i = 1 To UBound(result): result(i) = origin(i) + ratio * (toField(i) - fromField(i)): Next i
    SecantField = result
End Function

Private Function CanProbe() As Boolean
    If mProbes >= mProbeLimit Or mSolver.WallTimeExpired Then Exit Function
    mProbes = mProbes + 1: CanProbe = True
End Function

Private Function Admissible(ByVal factor As Double, ByRef field() As Double) As Boolean
    If Not IsFiniteDouble(factor) Or factor < 0# Or factor > mMaximum Then Exit Function
    Dim concrete As Double, steel As Double, point As Long, kind As Long, actual() As Double
    mSolver.ReadSpatialMaterialUtilization concrete, steel, point, kind
    Dim materialUse As Double: materialUse = GeomMax(concrete, steel)
    If materialUse >= 1# Or mPolicy.IsMaterialStrainLocalized(materialUse) Then Exit Function
    mSolver.copyTrial field, actual: Admissible = True
End Function

Private Sub Accept(ByRef field() As Double, ByVal factor As Double)
    mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, factor
End Sub

Private Function MaterialStep(ByRef prediction() As Double, ByVal target As Double, ByVal forecast As Double, _
        ByRef field() As Double, ByRef factor As Double) As Boolean
    If Not CanProbe Then Exit Function
    Dim seed As Variant: seed = prediction
    If Not mSolver.TryASDCompressionDriveStep(mFixed, mDirection, mPoint, mStation, target, forecast, factor, _
            LOCAL_FORCE_TOL, ARC_TOL, 50, initialField:=seed, tensionActivation:=True) Then Exit Function
    MaterialStep = Admissible(factor, field)
End Function

' Сверяет два равновесия от одной предыстории; принимать разрешено только меньшую ступень.
Private Function AgreesWithHalf(ByRef origin() As Double, ByRef full() As Double, ByRef half() As Double, _
        ByVal reference As Double, ByVal fullLoad As Double, ByVal halfLoad As Double) As Boolean
    Dim radius As Double: radius = mSolver.SpatialFieldDistance(origin, full): If radius <= 0# Then Exit Function
    Dim midpoint() As Double: midpoint = SecantField(origin, full, origin, 0.5)
    Dim fieldError As Double: fieldError = 2# * mSolver.SpatialFieldDistance(midpoint, half) / radius
    Dim loadError As Double: loadError = Abs((fullLoad - reference) - 2# * (halfLoad - reference)) / GeomMax(Abs(fullLoad - reference), ARC_TOL)
    AgreesWithHalf = GeomMax(fieldError, loadError) <= WITNESS_ERROR
End Function

Private Function ResolveDeparture(ByRef origin() As Double, ByRef forecast() As Double, ByVal entry As Double, _
        ByVal initialDrive As Double, ByRef half() As Double, ByRef halfLoad As Double) As Boolean
    Dim drive As Double, predicted() As Double, full() As Double, fullLoad As Double, retry As Long, reuse As Boolean
    drive = initialDrive
    For retry = 0 To 10
        If mSolver.WallTimeExpired Or mProbes >= mProbeLimit Then Exit Function
        If Not reuse Then
            predicted = SecantField(origin, forecast, origin, drive / initialDrive)
            reuse = MaterialStep(predicted, entry + drive, mPeak, full, fullLoad)
        End If
        If reuse Then
            reuse = False: mSolver.DiscardStep
            predicted = SecantField(origin, full, origin, 0.5)
            If MaterialStep(predicted, entry + 0.5 * drive, 0.5 * (mPeak + fullLoad), half, halfLoad) Then
                If AgreesWithHalf(origin, full, half, mPeak, fullLoad, halfLoad) Then ResolveDeparture = True: Exit Function
                full = half: fullLoad = halfLoad: reuse = True
            End If
        End If
        mSolver.DiscardStep: drive = drive * 0.5
    Next retry
End Function

Private Function ArcStep(ByRef projection() As Double, ByVal coordinate As Double, ByVal radius As Double, _
        ByRef origin() As Double, ByRef prediction() As Double, ByVal forecast As Double, _
        ByRef field() As Double, ByRef factor As Double, ByRef cosine As Double) As Boolean
    If Not CanProbe Then Exit Function
    Dim seed As Variant: seed = prediction
    If Not mSolver.TryDeformationStep(mFixed, mDirection, projection, coordinate + radius, forecast, factor, _
             ARC_TOL, ARC_TOL, 40, initialField:=seed, allowHybridRecovery:=True, spatialArcRadius:=radius) Then Exit Function
    If Not Admissible(factor, field) Then Exit Function
    Dim actualRadius As Double: actualRadius = mSolver.SpatialFieldDistance(origin, field)
    If actualRadius <= 0# Or Abs(actualRadius / radius - 1#) > RADIUS_ERROR Then Exit Function
    Dim previous() As Double, advance As Double, spacing As Double
    previous = mFields(mFields.Count - 1)
    If Not mSolver.SpatialIncrementAdvances(previous, origin, field, advance, spacing) Then Exit Function
    cosine = advance / actualRadius: ArcStep = True
End Function

Private Function FollowDecline(ByRef eventField() As Double, ByRef outgoing() As Double, _
        ByVal currentLoad As Double, ByVal reachedLower As Double, ByVal guide As CCoupledASDPeakGuide) As Boolean
    Dim previous() As Double, current() As Double, movement() As Double, projection() As Double, field() As Double
    Dim full() As Double, predicted() As Double, radius As Double, coordinate As Double, spacing As Double, cosine As Double
    Dim previousLoad As Double, factor As Double, fullLoad As Double, retry As Long, i As Long, solved As Boolean
    previous = eventField: current = outgoing: previousLoad = mPeak
    radius = mSolver.SpatialFieldDistance(previous, current)
    Dim position As Double, estimate As Double, guided As Boolean
    position = radius
    Do While mProbes < mProbeLimit And Not mSolver.WallTimeExpired
        movement = current
        For i = 1 To UBound(movement): movement(i) = current(i) - previous(i): Next i
        If Not mSolver.SelectSpatialDirectionControl(previous, current, movement, projection, coordinate, spacing) Then Exit Function
        For retry = 0 To 6
            If mSolver.WallTimeExpired Or mProbes >= mProbeLimit Then Exit Function
            guided = False: solved = False
            If Not guide Is Nothing Then guided = guide.TryPredict(position, position + radius, current, currentLoad, predicted, estimate)
            If guided Then
                solved = ArcStep(projection, coordinate, radius, current, predicted, estimate, field, factor, cosine)
                If Not solved Then mSolver.DiscardStep
            End If
            If Not solved Then
                predicted = SecantField(previous, current, current, radius / spacing)
                solved = ArcStep(projection, coordinate, radius, current, predicted, _
                            currentLoad + (currentLoad - previousLoad) * radius / spacing, field, factor, cosine)
            End If
            If solved And cosine < 0.5 Then
                full = field: fullLoad = factor: mSolver.DiscardStep
                predicted = SecantField(current, full, current, 0.5)
                solved = ArcStep(projection, coordinate, radius * 0.5, current, predicted, _
                             0.5 * (currentLoad + fullLoad), field, factor, cosine)
                If solved Then solved = AgreesWithHalf(current, full, field, currentLoad, fullLoad, factor)
            End If
            If solved Then Exit For
            radius = 0.5 * radius: mSolver.DiscardStep
        Next retry
        If Not solved Or factor > mPeak Then Exit Function
        Dim dropCeiling As Double, confirmed As Boolean
        dropCeiling = (1# - mPolicy.PeakDropPercent / 100#) * GeomMin(reachedLower, mPeak - mPeakError)
        If factor <= dropCeiling Then
            If Not mSolver.TrialLambdaUncertainty(mAbsoluteTolerance, mRelativeTolerance, mTailError) Then Exit Function
            If mTailError <= 0# Then Exit Function
            confirmed = factor + mTailError <= dropCeiling
        End If
        Accept field, factor
        If confirmed Then FollowDecline = True: Exit Function
        position = position + mSolver.SpatialFieldDistance(current, field)
        previous = current: current = field: previousLoad = currentLoad: currentLoad = factor
        If retry = 0 And cosine > 0.9 Then radius = 1.5 * radius
    Loop
End Function

' Использует расстояние от подтверждённого материального перехода только для прогноза нового равновесия.
Friend Function DepartureGuide() As CCoupledASDPeakGuide
    Dim guide As New CCoupledASDPeakGuide, previous() As Double, current() As Double
    Dim position As Double, distance As Double, fraction As Double, factor As Double, i As Long
    For i = mPeakIndex To mFields.Count
        current = mFields(i)
        If i > mPeakIndex Then
            distance = mSolver.SpatialFieldDistance(previous, current)
            If distance <= 0# Then Exit Function
            position = position + distance
        End If
        mTrace.ReadPoint i, fraction, factor
        guide.AddPoint position, factor, current
        previous = current
    Next i
    Set DepartureGuide = guide
End Function
