' Контекст пробного доверительного корректора. При s=1 читаются исходные уравнения.
Friend Function TryGuidedSpatialPoint(ByRef fixedLoad() As Double, ByRef variableLoad() As Double, _
        ByRef row() As Double, ByVal target As Double, ByVal acceptedFactor As Double, _
        ByRef predictor() As Double, ByVal predictorFactor As Double, ByRef factor As Double, _
        ByRef log As String, ByRef ordinaryCalls As Long, ByRef usedGuide As Boolean, Optional ByVal guideOnly As Boolean = False) As Boolean
    On Error GoTo Failed
    Dim revision As Long: revision = mAcceptedRevision
    Dim n As Long, i As Long, equations As ICoupledEquationSystem
    Dim initial() As Double, accepted() As Double, found() As Double, guide() As Double
    Dim jacobian() As Double, residual() As Double, delta() As Double, guess() As Double
    Dim station As Double, s As Double, ds As Double, lastTried As Double, attempt As Long
    Dim errorNumber As Long, errorMessage As String
    Set equations = Me: n = mDegreeCount + 1
    ordinaryCalls = 0: usedGuide = False: DiscardStep
    ConfigureControlledLoad fixedLoad, variableLoad
    mControlActive = True: mArcLoadProjection = 0#: mControlProjection = row: mTargetControl = target
    mEnvelopeControl = False: mResidualGuideScale = 0#
    If Not PrepareHybridScales() Then GoTo Clean
    ReDim mHybridSeed(1 To n), initial(1 To n), accepted(1 To n)
    For i = 1 To mDegreeCount
        initial(i) = predictor(i) / mHybridScales(i): accepted(i) = mAccepted(i) / mHybridScales(i)
    Next i
    initial(n) = predictorFactor / mHybridScales(n): accepted(n) = acceptedFactor / mHybridScales(n)
    mHybridOriginRevision = revision: ActivateHybridContext
    If Not guideOnly Then
        If GuidedRoot(equations, initial, found, 0.00000002, 65, log, ordinaryCalls) Then
            If ConfirmGuidedPhysicalRoot(found, factor, log) Then TryGuidedSpatialPoint = True: GoTo Clean
        End If
    End If
    If WallTimeExpired Then GoTo Clean
    If Not equations.TryEvaluate(accepted, False, mResidualGuideOrigin, jacobian) Then GoTo Clean
    Dim originNorm As Double
    For i = 1 To mDegreeCount: originNorm = GeomMax(originNorm, Abs(mResidualGuideOrigin(i))): Next i
    log = log & " defect=" & CStr(originNorm)
    If originNorm <= 0.000001 Then GoTo Clean
    usedGuide = True: guide = accepted: ds = 0.25
    For attempt = 1 To 12
        If WallTimeExpired Or ds < 1# / 128# Then Exit For
        station = GeomMin(0.95, s + ds)
        If station <= s Then Exit For
        mResidualGuideScale = 1# - s
        If Not equations.TryEvaluate(guide, True, residual, jacobian) Then Exit For
        ReDim delta(1 To n)
        For i = 1 To n: delta(i) = -(station - s) * mResidualGuideOrigin(i): Next i
        If Not mSystem.Solve(jacobian, delta, n) Then Exit For
        guess = guide
        For i = 1 To n: guess(i) = guess(i) + delta(i): Next i
        mResidualGuideScale = 1# - station
        If GuidedRoot(equations, guess, found, 0.00000001, 40, log) Then
            guide = found: s = station
            If s - lastTried >= 0.24 Or s = 0.95 Then
                lastTried = s: mResidualGuideScale = 0#
                If GuidedRoot(equations, guide, found, 0.00000002, 65, log) Then
                    If ConfirmGuidedPhysicalRoot(found, factor, log) Then TryGuidedSpatialPoint = True: Exit For
                End If
            End If
        Else
            ds = ds * 0.5
        End If
    Next attempt
    If Not TryGuidedSpatialPoint And s > lastTried And Not WallTimeExpired Then
        mResidualGuideScale = 0#
        If GuidedRoot(equations, guide, found, 0.00000002, 65, log) Then TryGuidedSpatialPoint = ConfirmGuidedPhysicalRoot(found, factor, log)
    End If
Clean:
    mHybridActive = False: mResidualGuideScale = 0#: Erase mResidualGuideOrigin
    If Not TryGuidedSpatialPoint Then DiscardStep
    If revision <> mAcceptedRevision Then Err.Raise 5, "TryGuidedSpatialPoint", "Accepted history changed in a trial."
    If errorNumber <> 0 Then Err.Raise errorNumber, "TryGuidedSpatialPoint", errorMessage
    Exit Function
Failed:
    errorNumber = Err.Number: errorMessage = Err.Description
    On Error GoTo 0
    GoTo Clean
End Function

Private Function GuidedRoot(ByVal equations As ICoupledEquationSystem, ByRef start() As Double, _
        ByRef result() As Double, ByVal tolerance As Double, ByVal calls As Long, ByRef log As String, Optional ByRef usedCalls As Long) As Boolean
    Dim solver As New CCoupledHybridSolver
    GuidedRoot = solver.TrySolve(equations, start, calls, calls, tolerance, 0.00000000001, 0.1, result, automaticScaling:=True)
    usedCalls = solver.FunctionCalls
    log = log & " [s=" & CStr(1# - mResidualGuideScale) & ",r=" & CStr(solver.BestResidual) & _
        ",f=" & CStr(solver.FunctionCalls) & ",j=" & CStr(solver.JacobianCalls) & ",code=" & CStr(solver.StopCode) & "]"
End Function

Friend Property Get GuidedWallElapsed() As Double
    If Not mWallBudget Is Nothing Then GuidedWallElapsed = mWallBudget.ElapsedSeconds
End Property

Friend Function GuidedMaterialStation() As Long
    RequireCandidate
    Dim station As Long, response As CCoupledReinforcedResponse, highest As Double
    highest = -1#
    For station = -1 To 1
        Select Case station
            Case -1: Set response = mMinusResponse
            Case 0: Set response = mResponse
            Case 1: Set response = mPlusResponse
        End Select
        If response.TrialMaterialUtilization > highest Then highest = response.TrialMaterialUtilization: GuidedMaterialStation = station
    Next station
End Function

Friend Function GuidedMaterialLabel(ByVal point As Long, ByVal kind As ECoupledPhysicalLimitKind) As String
    Select Case kind
        Case cplSteel
            If mSection.TransverseGroupAt(point) > 0 Then
                GuidedMaterialLabel = "Хомут группы " & mSection.TransverseGroupAt(point)
            Else
                GuidedMaterialLabel = "Продольная арматура"
            End If
            GuidedMaterialLabel = GuidedMaterialLabel & " " & mSection.SteelClassAt(point)
        Case cplConcreteCompression: GuidedMaterialLabel = "Бетон при сжатии"
        Case cplConcreteTension: GuidedMaterialLabel = "Бетон при растяжении"
    End Select
End Function

Private Function ConfirmGuidedPhysicalRoot(ByRef coordinates() As Double, ByRef factor As Double, ByRef log As String) As Boolean
    If mResidualGuideScale <> 0# Then Err.Raise 5, , "Modified equation at physical acceptance."
    Dim field() As Double, load(1 To 6) As Double
    ReadEquationField coordinates, field, factor
    SetControlledLoad factor, load
    If Not Evaluate(field, False) Then Exit Function
    Dim actualNorm As Double: actualNorm = EquilibriumNorm(load, field)
    log = log & " physical=" & CStr(actualNorm)
    If actualNorm > 0.000001 Or Not GaugesVerified(0.000001) Then Exit Function
    mCandidate = field: PublishCandidate factor
    ConfirmGuidedPhysicalRoot = True
End Function
