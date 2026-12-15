Attribute VB_Name = "modTestCoupledFieldBranch"
Option Explicit

' =======================================================================
' ДЛЯ ТЕСТОВ: фазовое управление и незавершённый поиск полного поля
' =======================================================================

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет аналитическую строку, тайм-аут и отсутствие ложного предела.
Public Sub TestWriteFieldBranchChecks(ByVal folder As String)
    Dim passed As Long, failed As Long, report As String, output As Object
    On Error GoTo Failed
    TestPhaseControl passed, failed, report
    TestUnfinishedFieldBranch passed, failed, report
    report = report & "TOTAL_FIELD_BRANCH: passed=" & CStr(passed) & "; failed=" & CStr(failed)
    GoTo WriteReport
Failed:
    report = report & "RUNTIME ERROR: " & Err.Source & " " & Err.Description
WriteReport:
    Set output = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "/FieldBranch.txt", True, True)
    output.Write report: output.Close
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сравнивает независимую аналитическую форму и защищённость копий.
Private Sub TestPhaseControl(ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    Dim plane As New CCoupledFieldPhaseControl, equation As ICoupledFieldConstraint
    Dim projection(1 To 3) As Double, field(1 To 3) As Double, gradient() As Double, invalid(1 To 2) As Double
    projection(1) = -7#: projection(2) = 0.5: projection(3) = 2#
    field(1) = 0.1: field(2) = -0.2: field(3) = 0.3
    plane.Initialize projection, 0.8: Set equation = plane
    projection(1) = 500#
    TestBranchCheck Abs(equation.Residual(field) + 1#) < 1E-14, "analytic phase and copied input", passed, failed, report
    equation.CopyGradient field, gradient
    TestBranchCheck gradient(1) = -7# And gradient(2) = 0.5 And gradient(3) = 2#, "analytic phase gradient", passed, failed, report
    gradient(1) = 100#: equation.CopyGradient field, gradient
    TestBranchCheck gradient(1) = -7#, "gradient copy is independent", passed, failed, report
    Dim number As Long, reason As String, value As Double
    On Error Resume Next
    value = equation.Residual(invalid): number = Err.Number: reason = Err.Source: Err.Clear
    On Error GoTo 0
    TestBranchCheck number = 5 And reason = "CCoupledFieldPhaseControl", "wrong physical field dimension rejected", passed, failed, report
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Настоящая силовая ветвь используется как подтверждённая нижняя граница.
Private Sub TestUnfinishedFieldBranch(ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    Dim geometry As CGeometryRegion, mesh As New CFiberMeshBuilder, builder As New CSectionModelBuilder, section As CSectionModel
    Set geometry = TestFixtureBox(180#, 120#): mesh.BuildMesh geometry, 18#, 12#, cellGeometry:="Contour"
    Set section = builder.BuildFromGenerated(mesh, Nothing): geometry.BuildContours section.Contours
    Dim operators As New CCoupledElasticState, material As New CTestCoupledPointResponse, response As New CCoupledReinforcedResponse
    operators.PrepareModel section, 30000#, 0#, 1, 1, 5
    material.TestInitialize operators.PointCount: response.Initialize operators, material, Nothing
    Dim solver As New CCoupledNewtonSolver, path As New CLoadPathVector, branch As New CCoupledLoadContinuation
    Dim policy As New CCoupledSearchAccuracy, fields As Collection, trace As CCoupledLoadTrace
    solver.Initialize operators, response, 30000#
    path.Initialize 0#, 1000#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#
    policy.Initialize 0.001, 0.02
    branch.Initialize solver, path, 4, 50, 20, 0.0001, 0.001, True
    branch.TraceMaterialLimit response, 1#, 1#, 0.001, searchAccuracy:=policy
    Set fields = branch.AcceptedFields: Set trace = branch.SavedTrace
    If fields.Count < 2 Or Not branch.HasAcceptedVariableState Then Err.Raise 5, , "Не сформирована контрольная силовая ветвь."
    Dim expired As New CCoupledWallBudget, controlled As New CCoupledFieldContinuation, i As Long
    Dim number As Long, reason As String
    On Error Resume Next
    controlled.Follow fields, trace: number = Err.Number: reason = Err.Source: Err.Clear
    On Error GoTo 0
    TestBranchCheck number = 5 And reason = "CCoupledFieldContinuation", "unprepared continuation has a clear contract error", passed, failed, report
    expired.Initialize 0.000001
    Do Until expired.IsExpired
        i = i + 1
    Loop
    controlled.Initialize solver, path, policy, expired, 100#, 0.0001, 0.001, 12
    controlled.Follow fields, trace
    Dim meta As CResultMeta: Set meta = controlled.ResultMeta
    TestBranchCheck meta.InternalStatus = rsTimeOut And meta.ResultCode = rcTimeLimitReached And controlled.BestLambda = 1#, _
        "timeout retains actual lower bound and its own status", passed, failed, report
    Dim factor As Double, actual() As Double, bound As Double, design As Boolean
    TestBranchCheck Not controlled.CopyTerminalMaximum(factor, actual, bound, design), "timeout is not a capacity limit", passed, failed, report
    On Error Resume Next
    controlled.Follow fields, trace: number = Err.Number: reason = Err.Source: Err.Clear
    On Error GoTo 0
    TestBranchCheck number = 5 And reason = "CCoupledFieldContinuation", "repeated follow is not disguised as timeout", passed, failed, report

    Dim budget As New CCoupledWallBudget: budget.Initialize 30#
    Set controlled = New CCoupledFieldContinuation
    controlled.Initialize solver, path, policy, budget, 1#, 0.0001, 0.001, 12
    controlled.Follow fields, trace: Set meta = controlled.ResultMeta
    TestBranchCheck meta.InternalStatus = rsNumericalFailure And controlled.BestLambda = 1#, _
        "unresolved elastic continuation is NumFail with its lower bound", passed, failed, report
    TestBranchCheck Not controlled.CopyTerminalMaximum(factor, actual, bound, design), "NumFail is not a material or peak limit", passed, failed, report
    Dim returned As Collection, recorded As CCoupledLoadTrace
    controlled.CopyAccepted returned, recorded
    TestBranchCheck returned.Count = fields.Count And recorded.Count = trace.Count, "rejected probes do not extend accepted history", passed, failed, report

    Set branch = New CCoupledLoadContinuation
    branch.Initialize solver, path, 4, 50, 20, 0.0001, 0.001, True
    branch.TraceMaterialLimit response, 0.25, 2#, 0.001, preferDeformationAfterInitial:=True, searchAccuracy:=policy
    Set fields = branch.AcceptedFields: Set trace = branch.SavedTrace
    Dim before As Long: before = fields.Count
    Set budget = New CCoupledWallBudget: budget.Initialize 30#
    Set controlled = New CCoupledFieldContinuation
    controlled.Initialize solver, path, policy, budget, 2#, 0.0001, 0.001, 12, tryOrdinaryCorrection:=True
    controlled.Follow fields, trace: controlled.CopyAccepted returned, recorded
    Dim foundDesign As Boolean, stage As Double, multiplier As Double
    For i = before + 1 To recorded.Count
        recorded.ReadPoint i, stage, multiplier
        If stage = 1# And multiplier = 1# Then foundDesign = True
    Next i
    TestBranchCheck foundDesign, "crossed design load is solved and accepted at exact lambda one", passed, failed, report
    TestBranchCheck fields.Count = before And trace.Count = before, "design insertion preserves caller prefix", passed, failed, report

    Dim subdivided As Collection, subtrace As CCoupledLoadTrace, divisions As Long, peak As Long
    Dim originalCount As Long, originalField() As Double, refinedField() As Double, samePrefix As Boolean, k As Long
    originalCount = returned.Count: peak = originalCount - 1
    If peak < 3 Then Err.Raise 5, , "Для проверки разбиения нужны оба плеча контрольного участка."
    For divisions = 2 To 4 Step 2
        Set controlled = New CCoupledFieldContinuation
        controlled.Initialize solver, path, policy, budget, 3#, 0.0001, 0.001, 12, tryOrdinaryCorrection:=True
        TestBranchCheck controlled.RefinePeakPrefix(returned, recorded, peak, divisions, subdivided, subtrace), _
            "affine field refinement solves all subintervals " & CStr(divisions), passed, failed, report
        TestBranchCheck subdivided.Count = peak - 2 + 3 * divisions And subtrace.Count = subdivided.Count, _
            "refinement has the requested subdivisions " & CStr(divisions), passed, failed, report
        samePrefix = (returned.Count = originalCount And recorded.Count = originalCount)
        For i = 1 To peak - 2
            originalField = returned(i): refinedField = subdivided(i)
            For k = 1 To UBound(originalField): samePrefix = samePrefix And originalField(k) = refinedField(k): Next k
        Next i
        TestBranchCheck samePrefix, "refinement preserves caller and exact common prefix " & CStr(divisions), passed, failed, report
        TestBranchCheck Not controlled.CopyTerminalMaximum(factor, actual, bound, design), _
            "subdivision itself never confirms physical capacity " & CStr(divisions), passed, failed, report
    Next divisions
    Set controlled = New CCoupledFieldContinuation
    controlled.Initialize solver, path, policy, budget, 3#, 0.0001, 0.001, 12
    On Error Resume Next
    controlled.RefinePeakPrefix returned, recorded, peak, 1, subdivided, subtrace
    number = Err.Number: reason = Err.Source: Err.Clear
    On Error GoTo 0
    TestBranchCheck number = 5 And reason = "CCoupledFieldContinuation", "invalid subdivision has a clear contract error", passed, failed, report
    Set controlled = New CCoupledFieldContinuation
    controlled.Initialize solver, path, policy, expired, 3#, 0.0001, 0.001, 12
    Dim revision As Long: revision = solver.AcceptedRevision
    TestBranchCheck Not controlled.RefinePeakPrefix(returned, recorded, peak, 2, subdivided, subtrace), _
        "expired refinement uses its own common budget", passed, failed, report
    TestBranchCheck solver.AcceptedRevision = revision, "expired refinement does not replay or accept material history", passed, failed, report
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет каждое утверждение и общий счётчик.
Private Sub TestBranchCheck(ByVal ok As Boolean, ByVal name As String, ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    If ok Then passed = passed + 1: report = report & "PASS " Else failed = failed + 1: report = report & "FAIL "
    report = report & name & vbCrLf
End Sub
