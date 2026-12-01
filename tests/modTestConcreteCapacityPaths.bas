Attribute VB_Name = "modTestConcreteCapacityPaths"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ. Полный поиск предела при разных направлениях шести усилий
' ==========================================================================

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Создаёт одно сечение с неизменными материалами. Нагрузка, хомут и квадратура заданы записью случая.
Public Function TestRunConcreteCapacityPath(ByVal folder As String) As String
    On Error GoTo Failed
    Dim channel As Integer, i As Long, components(1 To 6) As Double
    Dim order As Long, pathCode As Long, diameter As Double, spacing As Double
    channel = FreeFile
    Open folder & "\Input.bin" For Binary Access Read As #channel
    If LOF(channel) <> 72 Then Err.Raise 5, , "Неверная запись контрольного сочетания."
    For i = 1 To 6: Get #channel, , components(i): Next i
    Get #channel, , pathCode: Get #channel, , order: Get #channel, , diameter: Get #channel, , spacing
    Close #channel: channel = 0

    Dim geometry As CGeometryRegion, mesh As New CFiberMeshBuilder, builder As New CSectionModelBuilder, section As CSectionModel
    Set geometry = TestFixtureBox(300#, 500#): mesh.BuildMesh geometry, 30#, 50#, cellGeometry:="Contour"
    Set section = builder.BuildFromGenerated(mesh, Nothing): geometry.BuildContours section.contours
    section.AddRebarElement -102#, 202#, 20#, GEOM_PI * 100#, "A400"
    section.AddRebarElement 102#, 202#, 20#, GEOM_PI * 100#, "A400"
    section.AddRebarElement 102#, -202#, 20#, GEOM_PI * 100#, "A400"
    section.AddRebarElement -102#, -202#, 20#, GEOM_PI * 100#, "A400"
    Dim layout As New CTransverseRebarLayout
    layout.AddContourGroup section, "TestASDCapacityHoop", "", diameter, spacing, 30#, "A240"

    Dim c As New CConcreteMaterialParameters, s As New CSteelMaterialParameters, provider As New CMaterialModelProvider
    c.Initialize 30#, 3#, 30#, 3#, 30000#, 30000#, RbMc2:=15#
    s.Initialize 350#, 400#, 350#, 400#, 200000#, 200000#, 0.018, 0.025
    provider.TestInitializeFromParameters c, s, "ThreeLine", "UseDiagram", "TwoLine", DiagramExtensionEnabled:=False, plateauSlopeFactor:=0.0005
    Dim hoop As New CCoupledSteelModel, grades As Object, supplementary As Object
    hoop.Initialize 200000#, 240#, 240#, 100#, 100#, 0.02, 0.02
    Set grades = CreateObject("Scripting.Dictionary"): grades.Add "A240", hoop
    Set supplementary = CreateObject("Scripting.Dictionary"): supplementary.Add "ULS(I)", grades
    Dim quadrature As New CCoupledDiscretization, limits As New CCoupledASDStrainLimits
    quadrature.Initialize 1, 1, order, True, True, boundaryPointTarget:=64
    limits.Initialize 0.0035, 0#, False
    Dim analysis As New CCoupledSectionAnalysis, spec As New CMaterialModelSpec
    analysis.Initialize section, layout, provider, 0.2, 0.12, 80#, 125#, 16# / 30#, 0.002, "A400", 30, supplementary, discretization:=quadrature, concreteLaw:="ASD", concreteLimits:=limits
    analysis.ConfigureNumericalControl 64, False
    analysis.ConfigureCapacityTermination False, 0#, 240#
    spec.Initialize "ULS(I)", "ThreeLine", "UseDiagram", "TwoLine"

    Dim loads As New CSectionLoadState, paths As Variant, capacity As CCapacityResult
    loads.Initialize components(1), components(2), components(3), 0#, 0#: loads.SetSpatialComponents components(4), components(5), components(6)
    paths = Array("", "N", "Mx", "My", "T", "Qx", "Qy", "All6")
    Dim started As Double, seconds As Double: started = Timer
    Dim observer As New CConcreteCapacityHistoryTest
    Set capacity = analysis.SolveCapacity(loads, ChrW$(&H3BB) & "*" & paths(pathCode), spec, 1#, 100#, 0.1, 30, progress:=observer, relativeLambdaTolerance:=0.02)
    seconds = Timer - started: If seconds < 0# Then seconds = seconds + 86400#
    Dim state As CSectionStateResult, target() As Double, actual() As Double, area As Double, length As Double
    ReDim target(1 To 6): ReDim actual(1 To 6)
    Set state = capacity.StateResult
    If Not state Is Nothing Then state.CopyCoupledEquilibrium target, actual, area, length
    Dim values As Variant, number As Double
    channel = FreeFile: Open folder & "\Result.bin" For Binary Access Write As #channel
    values = Array(Abs(CLng(capacity.HasUltimatePoint)), capacity.LambdaCapacity, capacity.PeakLambda, _
                   CLng(capacity.CoupledLimitKind), Abs(CLng(capacity.HasMaterialLimitPoint)), seconds, area, length)
    For i = LBound(values) To UBound(values): number = CDbl(values(i)): Put #channel, , number: Next i
    For i = 1 To 6: Put #channel, , target(i): Next i
    For i = 1 To 6: Put #channel, , actual(i): Next i
    Dim fields As Collection, material As Double, longitudinal As Double, transverse As Double, kind As Long, previousMaximum As Double
    Set fields = observer.TestMaterialPath(capacity.PeakLambda > 0#)
    If Not fields Is Nothing Then TestReplayMaterialPath analysis, spec, fields, material, longitudinal, transverse, kind, previousMaximum
    values = Array(material, longitudinal, transverse, kind, previousMaximum)
    For i = LBound(values) To UBound(values): number = CDbl(values(i)): Put #channel, , number: Next i
    Close #channel: channel = 0
    Dim output As Object: Set output = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\Status.txt", True, True)
    output.WriteLine capacity.Status: output.WriteLine capacity.ResultMeta.resultComment: output.WriteLine capacity.DiagnosticLog
    output.Close
    TestRunConcreteCapacityPath = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    Dim reason As String: reason = Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
    TestRunConcreteCapacityPath = "RUNTIME ERROR: " & reason
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Повторяет материальные приращения в каждой точке трёх станций, включая граничные точки с нулевой площадью.
Private Sub TestReplayMaterialPath(ByVal analysis As CCoupledSectionAnalysis, ByVal spec As CMaterialModelSpec, ByVal fields As Collection, _
        ByRef material As Double, ByRef longitudinal As Double, ByRef transverse As Double, ByRef kind As Long, ByRef previousMaximum As Double)
    Dim solver As CCoupledNewtonSolver, response As CCoupledReinforcedResponse, operators As CCoupledElasticState
    analysis.TestPreparedFrozenSolver spec, solver, response, operators
    Dim model As ICoupledPointResponse: Set model = response
    Dim strain(1 To 6) As Double, slope(1 To 6) As Double, stress(1 To 6) As Double, tangent(1 To 6, 1 To 6) As Double
    Dim field() As Double, station As Long, stepIndex As Long, point As Long, j As Long
    For station = -1 To 1
        model.ClearHistory
        For stepIndex = 1 To fields.Count
            field = fields(stepIndex)
            For point = 1 To operators.pointCount
                operators.PointStrain point, field, strain
                If station <> 0 Then
                    operators.AxialGradientAtPoint point, field, slope
                    For j = 1 To 6: strain(j) = strain(j) + station * 0.001 * slope(j): Next j
                End If
                If model.EvaluatePoint(point, strain, stress, tangent, ctmStressOnly) <> sfcNone Then Err.Raise 5, , "Не воспроизведено состояние материала контрольной ветви."
            Next point
            model.AcceptTrial
            If stepIndex < fields.Count Then previousMaximum = GeomMax(previousMaximum, response.AcceptedMaterialUtilization)
        Next stepIndex
        If response.AcceptedMaterialUtilization > material Then
            material = response.AcceptedMaterialUtilization: kind = response.AcceptedMaterialKind
        End If
        longitudinal = GeomMax(longitudinal, response.AcceptedLongitudinalUtilization)
        transverse = GeomMax(transverse, response.AcceptedTransverseSteelUtilization)
    Next station
End Sub
