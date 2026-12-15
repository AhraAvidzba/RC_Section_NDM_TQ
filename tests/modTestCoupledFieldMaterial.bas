Attribute VB_Name = "modTestCoupledFieldMaterial"
Option Explicit

' =======================================================================
' ДЛЯ ТЕСТОВ: физические материальные координаты общего продолжения
' =======================================================================

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет проверки направлений стали, обеих мер ASD и привязки к истории.
Public Sub TestWriteFieldMaterialControls(ByVal folder As String)
    Dim report As String, passed As Long, failed As Long, file As Long
    On Error GoTo Failed
    TestFieldControls passed, failed, report
    report = report & "TOTAL_FIELD_MATERIAL: passed=" & CStr(passed) & "; failed=" & CStr(failed)
    GoTo WriteReport
Failed:
    report = report & "RUNTIME ERROR: " & Err.Source & " " & Err.Description
WriteReport:
    file = FreeFile: Open folder & "/FieldMaterial.txt" For Output As #file
    Print #file, report: Close #file
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Использует два класса стали и фактическую проекцию хомута на трёх станциях.
Private Sub TestFieldControls(ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    Dim geometry As CGeometryRegion, mesh As New CFiberMeshBuilder, builder As New CSectionModelBuilder
    Dim section As CSectionModel, layout As New CTransverseRebarLayout
    Set geometry = TestFixtureBox(180#, 120#): mesh.BuildMesh geometry, 18#, 12#, cellGeometry:="Contour"
    Set section = builder.BuildFromGenerated(mesh, Nothing): geometry.BuildContours section.Contours
    section.AddRebarElement -50#, -30#, 12#, GEOM_PI * 36#, "Longitudinal"
    section.AddRebarElement 50#, 30#, 12#, GEOM_PI * 36#, "Longitudinal"
    layout.AddContourGroup section, "FieldHoop", "", 8#, 100#, 10#, "Transverse"
    Dim longitudinal As New CCoupledSteelModel, transverse As New CCoupledSteelModel, models As Object
    longitudinal.Initialize 200000#, 400#, 350#, 100#, 100#, 0.025, 0.018
    transverse.Initialize 190000#, 240#, 220#, 80#, 80#, 0.022, 0.014
    Set models = CreateObject("Scripting.Dictionary")
    models.Add "Longitudinal", longitudinal: models.Add "Transverse", transverse
    Dim operators As New CCoupledElasticState, solver As New CCoupledNewtonSolver
    operators.PrepareModel section, 30000#, 0.2, 1, 1, 5, layout, 200000#, models
    Dim concrete(-1 To 1) As CCoupledConcreteResponse, response(-1 To 1) As CCoupledReinforcedResponse
    Dim limits As New CCoupledASDStrainLimits, disabled As New CCoupledASDStrainLimits
    Dim side As Long, point As Long, mode As Long, direction As Long, degree As Long, component As Long, count As Long
    limits.Initialize 0.0035, 0.004, True: disabled.Initialize 0.0035, 0#, False
    For side = -1 To 1
        Set concrete(side) = New CCoupledConcreteResponse: concrete(side).InitializeASD operators.PointCount, TestFieldFlow()
        Set response(side) = New CCoupledReinforcedResponse
        response(side).Initialize operators, concrete(side), models, limits
    Next side
    solver.Initialize operators, response(0), 30000#, response(1), response(-1)
    count = operators.DegreeCount
    Dim field() As Double, gradient() As Double, axis(1 To 6) As Double, tensor(1 To 6) As Double
    Dim control As CCoupledFieldMaterialControl, equation As ICoupledFieldConstraint
    Dim strain As Double, limit As Double, expected As Double, found As Double, signedLimit As Double, item As Variant
    For side = -1 To 1
        For point = operators.ConcretePointCount + 1 To operators.PointCount
            operators.SteelProjection point, axis
            For direction = -1 To 1 Step 2
                If operators.SteelClassAt(point) = "Longitudinal" Then
                    signedLimit = longitudinal.SignedStrainLimit(CDbl(direction))
                Else
                    signedLimit = transverse.SignedStrainLimit(CDbl(direction))
                End If
                Set control = New CCoupledFieldMaterialControl
                control.Initialize solver, operators, response(side), point, side, side * 0.001, cplSteel, signedLimit
                control.SetTarget 0.995 * control.LimitValue: Set equation = control
                For mode = 1 To 4
                    ReDim field(1 To count)
                    For degree = 1 To count: field(degree) = 0.0001 * Sin(mode * 0.31 + degree * 0.73): Next degree
                    operators.PointStrainAtStation point, field, side * 0.001, tensor
                    expected = 0#
                    For component = 1 To 6: expected = expected + axis(component) * tensor(component): Next component
                    expected = Sgn(signedLimit) * expected
                    found = control.ValueAt(field)
                    TestFieldCheck Abs(found - expected) < 1E-12 And control.LimitValue = Abs(signedLimit), _
                        "steel tensor/sign/limit " & CStr(point) & "/" & CStr(side) & "/" & CStr(direction) & "/" & CStr(mode), passed, failed, report
                    equation.CopyGradient field, gradient: strain = 0#
                    For degree = 1 To count: strain = strain + gradient(degree) * field(degree): Next degree
                    TestFieldCheck Abs(strain - expected) < 1E-12 And _
                        Abs(equation.Residual(field) - expected + 0.995 * Abs(signedLimit)) < 1E-12, _
                        "steel derivative and target", passed, failed, report
                Next mode
                operators.CopySteelStrainProjection point, gradient, side * 0.001
                ReDim Preserve gradient(1 To count)
                Dim square As Double, candidate As Variant
                square = 0#
                For degree = 1 To count: square = square + gradient(degree) * gradient(degree): Next degree
                If square <= 0# Then Err.Raise 5, , "Не определена физическая проекция пробной деформации стали."
                ReDim field(1 To count)
                For degree = 1 To count: field(degree) = direction * 0.0001 * gradient(degree) / square: Next degree
                candidate = field
                Set control = solver.CreateFieldMaterialControl(point, side, cplSteel, candidate)
                TestFieldCheck control.LimitValue = Abs(signedLimit) And Abs(control.ValueAt(field) - 0.0001) < 1E-12, _
                    "candidate steel signed limit without accepted strain " & CStr(point) & "/" & CStr(side) & "/" & CStr(direction), passed, failed, report
            Next direction
        Next point
        For Each item In Array(1, operators.ConcretePointCount)
            point = CLng(item)
            For direction = 0 To 1
                Dim kind As ECoupledPhysicalLimitKind
                If direction = 0 Then kind = cplConcreteCompression Else kind = cplConcreteTension
                Set control = solver.CreateFieldMaterialControl(point, side, kind)
                control.SetTarget 0.999 * control.LimitValue: Set equation = control
                ReDim field(1 To count): field(1) = -0.0007
                If direction = 1 Then field(1) = 0.0002
                TestFieldGradient control, equation, field, passed, failed, report
            Next direction
        Next item
    Next side
    Dim wrongField(1 To 1) As Double, wrongCandidate As Variant, number As Long, reason As String
    wrongCandidate = wrongField
    On Error Resume Next
    Set control = solver.CreateFieldMaterialControl(operators.ConcretePointCount + 1, 0, cplSteel, wrongCandidate)
    number = Err.Number: reason = Err.Source: Err.Clear
    On Error GoTo 0
    TestFieldCheck number = 5 And reason = "CCoupledNewtonSolver", "candidate field dimension has a clear error", passed, failed, report
    Set control = solver.CreateFieldMaterialControl(1, 0, cplConcreteTension)
    Set equation = control
    response(0).Initialize operators, concrete(0), models, disabled
    TestFieldCheck TestFieldRejects(equation, field), "changed material configuration rejected", passed, failed, report
    Set control = solver.CreateFieldMaterialControl(1, 0, cplConcreteTension)
    TestFieldCheck control Is Nothing, "disabled concrete tension has no control", passed, failed, report
    Set control = solver.CreateFieldMaterialControl(1, 0, cplConcreteCompression): Set equation = control
    solver.ResetHistory
    TestFieldCheck TestFieldRejects(equation, field), "changed accepted history rejected", passed, failed, report
    Set control = solver.CreateGoverningFieldControl()
    TestFieldCheck control Is Nothing, "virgin history has no invented governing material", passed, failed, report
    For side = -1 To 1: response(side).Initialize operators, concrete(side), models: Next side
    solver.Initialize operators, response(0), 30000#, response(1), response(-1)
    For direction = -1 To 1 Step 2
        solver.ResetHistory
        If Not solver.TryStep(direction * 4320#, 0#, 0#, 0#, 0#, 0#, 0.0001, 0.0000001, 30) Then _
            Err.Raise 5, , "Не получено упругое контрольное равновесие для выбора знакового предела стали."
        solver.AcceptStep: solver.CopyAccepted field
        Set control = solver.CreateGoverningFieldControl()
        If control Is Nothing Then Err.Raise 5, , "Не выбрана определяющая арматурная точка."
        Dim stress As Double
        solver.ReadAcceptedSteelAt control.Point, control.Side, strain, limit, stress
        TestFieldCheck control.Kind = cplSteel And Sgn(strain) = direction And Sgn(limit) = direction And _
            control.LimitValue = Abs(limit), "governing steel signed limit " & CStr(direction), passed, failed, report
        TestFieldCheck Abs(control.ValueAt(field) - Sgn(limit) * strain) < 1E-12, _
            "governing steel accepted projection", passed, failed, report
    Next direction
    Set equation = control
    operators.PrepareModel section, 30000#, 0.2, 1, 1, 5, layout, 200000#, models
    TestFieldCheck TestFieldRejects(equation, field), "changed operator configuration rejected", passed, failed, report
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сверяет спектральную производную независимым изменением физического поля.
Private Sub TestFieldGradient(ByVal control As CCoupledFieldMaterialControl, ByVal equation As ICoupledFieldConstraint, _
        ByRef field() As Double, ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    Const H As Double = 0.000000001
    Dim gradient() As Double, plus() As Double, minus() As Double, i As Long, slope As Double, finiteDifference As Double, motion As Double
    equation.CopyGradient field, gradient: plus = field: minus = field
    For i = 1 To UBound(field)
        motion = Sin(i * 0.47): slope = slope + gradient(i) * motion
        plus(i) = plus(i) + H * motion: minus(i) = minus(i) - H * motion
    Next i
    finiteDifference = (control.ValueAt(plus) - control.ValueAt(minus)) / (2# * H)
    TestFieldCheck Abs(slope - finiteDifference) <= 0.00001 * (1# + Abs(slope)), _
        "ASD full-field gradient " & CStr(control.Kind) & "/" & CStr(control.Point) & "/" & CStr(control.Side), passed, failed, report
    TestFieldCheck Abs(equation.Residual(field) - control.ValueAt(field) + 0.999 * control.LimitValue) < 1E-12, _
        "ASD physical target", passed, failed, report
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет понятную ошибку вместо скрытого использования изменённой истории.
Private Function TestFieldRejects(ByVal equation As ICoupledFieldConstraint, ByRef field() As Double) As Boolean
    On Error GoTo Rejected
    Dim value As Double: value = equation.Residual(field)
    Exit Function
Rejected:
    TestFieldRejects = (Err.Number = 5 And Err.Source = "CCoupledFieldMaterialControl")
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Готовит табличный материал обоих знаков без внешних файлов.
Private Function TestFieldFlow() As CCoupledASDFlow
    Dim tension As New CCoupledConcreteBackbone, compression As New CCoupledConcreteBackbone
    Dim e(1 To 5) As Double, s(1 To 5) As Double, effective(1 To 5) As Double
    e(2) = 0.0001: e(3) = 0.0003: e(4) = 0.001: e(5) = 0.004
    s(2) = 3#: s(3) = 2#: s(4) = 0.8: s(5) = 0.05
    effective(2) = 3#: effective(3) = 5#: effective(4) = 8#: effective(5) = 15#
    tension.Initialize e, s, effective, 5, 0.00000075
    e(2) = 0.0005: e(3) = 0.002: e(4) = 0.004: e(5) = 0.01
    s(2) = 15#: s(3) = 30#: s(4) = 20#: s(5) = 2#
    effective(2) = 15#: effective(3) = 40#: effective(4) = 60#: effective(5) = 90#
    compression.Initialize e, s, effective, 5, 0.00001
    Dim flow As New CCoupledASDFlow
    flow.Initialize tension, compression, 30000#, 0.2, True
    Set TestFieldFlow = flow
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет отдельное утверждение без подмены неуспеха исключением.
Private Sub TestFieldCheck(ByVal ok As Boolean, ByVal name As String, ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    If ok Then passed = passed + 1: report = report & "PASS " Else failed = failed + 1: report = report & "FAIL "
    report = report & name & vbCrLf
End Sub
