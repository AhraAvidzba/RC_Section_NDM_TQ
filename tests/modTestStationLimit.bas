Attribute VB_Name = "modTestStationLimit"
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------

' Проверяет выбор станции, материала и знака независимо от поиска равновесия.
Public Function TestStationSteelSigns() As String
    On Error GoTo Failed
    Dim geometry As CGeometryRegion, mesh As New CFiberMeshBuilder, builder As New CSectionModelBuilder, section As CSectionModel
    Set geometry = TestFixtureBox(300#, 500#): mesh.BuildMesh geometry, 30#, 50#, cellGeometry:="Contour"
    Set section = builder.BuildFromGenerated(mesh, Nothing): geometry.BuildContours section.Contours
    section.AddRebarElement -102#, 202#, 20#, GEOM_PI * 100#, "A400"
    Dim layout As New CTransverseRebarLayout: layout.AddContourGroup section, "Hoop", "", 8#, 37.5, 30#, "A240"
    Dim c As New CConcreteMaterialParameters, s As New CSteelMaterialParameters, provider As New CMaterialModelProvider
    c.Initialize 30#, 3#, 30#, 3#, 30000#, 30000#, RbMc2:=15#
    s.Initialize 350#, 400#, 350#, 400#, 200000#, 200000#, 0.018, 0.025
    Dim limits As New CCoupledASDStrainLimits: limits.Initialize 0.0035, 0#, False
    provider.TestInitializeFromParameters c, s, "ThreeLine", "UseDiagram", "TwoLine", DiagramExtensionEnabled:=False, plateauSlopeFactor:=0.0005
    Dim hoop As New CCoupledSteelModel, grades As Object, supplementary As Object
    hoop.Initialize 200000#, 240#, 240#, 100#, 100#, 0.021, 0.013
    Set grades = CreateObject("Scripting.Dictionary"): grades.Add "A240", hoop
    Set supplementary = CreateObject("Scripting.Dictionary"): supplementary.Add "ULS(I)", grades
    Dim quadrature As New CCoupledDiscretization: quadrature.Initialize 1, 1, 5, True, True, boundaryPointTarget:=64
    Dim analysis As New CCoupledSectionAnalysis, spec As New CMaterialModelSpec
    analysis.Initialize section, layout, provider, 0.2, 0.12, 80#, 125#, 16# / 30#, 0.002, "A400", 30, supplementary, discretization:=quadrature, concreteLaw:="ASD", concreteLimits:=limits
    spec.Initialize "ULS(I)", "ThreeLine", "UseDiagram", "TwoLine"

    Dim response(-1 To 1) As CCoupledReinforcedResponse, model As ICoupledPointResponse, ignored As CCoupledNewtonSolver
    Dim solver As New CCoupledNewtonSolver, ops As CCoupledElasticState, side As Long
    For side = -1 To 1
        analysis.TestPreparedFrozenSolver spec, ignored, response(side), ops
    Next side
    solver.Initialize ops, response(0), 30000#, response(1), response(-1)
    Dim group As Long, direction As Long, winner As Long, alternate As Long, point As Long
    Dim strainLimit As Double, cases As Long, checkCount As Long
    For group = 1 To 2
        point = ops.ConcretePointCount + group
        For direction = -1 To 1 Step 2
            If group = 1 Then
                If direction < 0 Then strainLimit = 0.018 Else strainLimit = 0.025
            Else
                If direction < 0 Then strainLimit = 0.013 Else strainLimit = 0.021
            End If
            For winner = -1 To 1
                For side = -1 To 1
                    Set model = response(side): model.ClearHistory
                    TestStationTensor ops, model, point, direction * strainLimit * IIf(side = winner, 0.995, 0.5)
                Next side
                CheckStation solver, False, 0.995, point, winner: checkCount = checkCount + 1
                For side = -1 To 1: Set model = response(side): model.AcceptTrial: Next side
                CheckStation solver, True, 0.995, point, winner: checkCount = checkCount + 1
                alternate = winner + 1: If alternate > 1 Then alternate = -1
                For side = -1 To 1
                    Set model = response(side)
                    TestStationTensor ops, model, point, direction * strainLimit * IIf(side = alternate, 1.005, 0.7)
                Next side
                CheckStation solver, False, 1.005, point, alternate: checkCount = checkCount + 1
                CheckStation solver, True, 0.995, point, winner: checkCount = checkCount + 1
                cases = cases + 1
            Next winner
        Next direction
    Next group
    CheckStationProjection ops, solver, response
    TestStationSteelSigns = "PASS stations [-1,0,+1], longitudinal and hoop, tension and compression; cases=" & cases & "; state checks=" & checkCount & "; signed side projection cases=4"
    Exit Function
Failed:
    TestStationSteelSigns = "FAIL group=" & group & ", sign=" & direction & ", station=" & winner & ": " & Err.Number & "; " & Err.Source & "; " & Err.Description
End Function

' Проверяет отдельно неопределённость коррекции и заведомое превышение на боковой станции.
' Поля заданы кинематически; равновесие проверяется в холодных испытаниях сечения.
Private Sub CheckStationProjection(ByVal ops As CCoupledElasticState, ByVal solver As CCoupledNewtonSolver, ByRef responses() As CCoupledReinforcedResponse)
    Const POSITION As Double = 0.001
    Dim point As Long: point = ops.ConcretePointCount + 1
    Dim center() As Double, plus() As Double, gradientDegree As Long, degree As Long
    ops.CopySteelStrainProjection point, center
    ops.CopySteelStrainProjection point, plus, POSITION
    If Abs(center(1) - 1#) > 0.000000000001 Then Err.Raise 5, "CheckStationProjection", "Не воспроизведено равномерное продольное растяжение."
    For degree = 1 To UBound(plus)
        If Abs(plus(degree) - center(degree) - POSITION) < 0.000000000001 And center(degree) = 0# Then
            gradientDegree = degree: Exit For
        End If
    Next degree
    If gradientDegree = 0 Then Err.Raise 5, "CheckStationProjection", "Отсутствует продольный градиент равномерного растяжения."

    Dim sign As Long, side As Long, limit As Double, field() As Double, correction() As Double
    Dim critical As Long, location As Double, target As Double, unresolved As ECoupledSteelUncertainty
    Dim governingSide As Long, utilization As Double, strain As Double, stress As Double, history As Collection
    For sign = -1 To 1 Step 2
        If sign = -1 Then limit = -0.018 Else limit = 0.025
        For side = -1 To 1 Step 2
            ReDim field(1 To ops.DegreeCount): ReDim correction(1 To ops.DegreeCount)
            field(1) = 0.98 * limit
            field(gradientDegree) = side * 0.015 * limit / POSITION
            correction(gradientDegree) = side * 0.006 * limit / POSITION
            If responses(0).SteelBoundaryWithinCorrection(ops, field, correction, critical, unresolved) Then _
                Err.Raise 5, "CheckStationProjection", "Центр ошибочно достиг границы."
            If Not responses(0).SteelBoundaryWithinCorrection(ops, field, correction, critical, unresolved, POSITION, location, target) Then _
                Err.Raise 5, "CheckStationProjection", "Не обнаружено возможное пересечение на боковой станции."
            If critical <> point Or unresolved <> csuLongitudinal Or location <> side * POSITION Or target <> limit Then _
                Err.Raise 5, "CheckStationProjection", "Неверная группа, станция или знаковый предел."
            field(gradientDegree) = side * 0.025 * limit / POSITION
            correction(gradientDegree) = 0#
            If responses(0).SteelBoundaryWithinCorrection(ops, field, correction, critical, unresolved, POSITION) Or unresolved <> csuNone Then _
                Err.Raise 5, "CheckStationProjection", "Достоверное превышение ошибочно отмечено как неопределённое."
            Set history = New Collection: history.Add field
            If Not solver.ReplayAcceptedFields(history, 1) Then Err.Raise 5, "CheckStationProjection", "Не восстановлен отклик на заданное поле."
            utilization = solver.AcceptedSteelControl(False, critical, governingSide)
            If critical <> point Or governingSide <> side Or Abs(utilization - 1.005) > 0.000000001 Then _
                Err.Raise 5, "CheckStationProjection", "Достоверное превышение не передано в контроль продольной арматуры."
            solver.ReadAcceptedSteelAt critical, governingSide, strain, target, stress
            If target <> limit Or Abs(strain - 1.005 * limit) > 0.000000000001 Or stress <> responses(side).AcceptedSteelStress(point) Then _
                Err.Raise 5, "CheckStationProjection", "Для вывода использованы значения разных станций."
            utilization = solver.AcceptedSteelControl(True, critical, governingSide)
            If utilization <> 0# Or critical <= point Then Err.Raise 5, "CheckStationProjection", "Продольная деформация перенесена на плоский хомут."
        Next side
    Next sign
End Sub

' Проецирует заданную знаковую деформацию ровно на один реальный стержень. Остальные материальные точки получают нули.
Private Sub TestStationTensor(ByVal ops As CCoupledElasticState, ByVal model As ICoupledPointResponse, ByVal steelPoint As Long, ByVal value As Double)
    Dim strain(1 To 6) As Double, stress(1 To 6) As Double, tangent(1 To 6, 1 To 6) As Double
    Dim projection(1 To 6) As Double, denom As Double, point As Long, i As Long
    ops.steelProjection steelPoint, projection
    For i = 1 To 6: denom = denom + projection(i) * projection(i): Next i
    For point = 1 To ops.PointCount
        For i = 1 To 6
            If point = steelPoint Then strain(i) = value * projection(i) / denom Else strain(i) = 0#
        Next i
        If model.EvaluatePoint(point, strain, stress, tangent, ctmStressOnly, True) <> sfcNone Then Err.Raise 5, , "material response"
    Next point
End Sub

Private Sub CheckStation(ByVal solver As CCoupledNewtonSolver, ByVal accepted As Boolean, ByVal expected As Double, ByVal expectedPoint As Long, ByVal expectedStation As Long)
    Dim point As Long, kind As ECoupledPhysicalLimitKind, steel As Double, station As Long, actual As Double
    actual = solver.GoverningMaterialUse(accepted, point, kind, steel, station)
    If Abs(actual - expected) > 0.000000001 Or Abs(steel - expected) > 0.000000001 Or point <> expectedPoint Or station <> expectedStation Or kind <> cplSteel Then _
        Err.Raise 5, "CheckStation", CStr(actual) & " vs " & CStr(expected) & "; steel=" & steel & "; station=" & station & "/" & expectedStation & "; point=" & point & "/" & expectedPoint
End Sub
