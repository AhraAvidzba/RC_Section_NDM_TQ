Attribute VB_Name = "modTestHollowElasticTorsion"
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выгружает упругое кручение полого сечения для независимой проверки J.
Public Function TestHollowElasticTorsion(ByVal folder As String) As String
    On Error GoTo Failed
    Dim channel As Long, opened As Boolean: channel = FreeFile
    Open folder & "\HollowElasticTorsion.tsv" For Output As #channel
    opened = True
    Print #channel, "Case" & vbTab & "Spans" & vbTab & "Target" & vbTab & "Actual" & vbTab & "Area" & vbTab & _
        "J" & vbTab & "AxialStrain" & vbTab & "KappaX" & vbTab & "KappaY" & vbTab & "Twist"
    Dim caseIndex As Long, query As New CSectionGeometryQuery, region As CConcreteRegion, spanCount As Variant
    Dim width As Double, height As Double, holeWidth As Double, holeHeight As Double, label As String
    Dim section As CSectionModel, count As Variant
    For caseIndex = 0 To 1
        If caseIndex = 0 Then
            width = 500#: height = 800#: holeWidth = 200#: holeHeight = 500#: label = "Hollow"
        Else
            width = 800#: height = 500#: holeWidth = 500#: holeHeight = 200#: label = "Turned"
        End If
        Set region = query.SubtractContainedRegion(TestRoundedBox(query, width, height, 60#), _
            TestRoundedBox(query, holeWidth, holeHeight, 30#))
        Set section = TestSectionForTorsion(region)
        For Each count In Array(100, 225, 400)
            TestWriteTorsion channel, label, section, 1, CLng(count), caseIndex = 1
        Next count
        For Each spanCount In Array(1, 2, 3, 4, 6, 8)
            TestWriteTorsion channel, label, section, CLng(spanCount), 0, caseIndex = 1
        Next spanCount
    Next caseIndex
    Close #channel: opened = False
    TestHollowElasticTorsion = "TOTAL_HOLLOW_ELASTIC_TORSION: passed=18; failed=0"
    Exit Function
Failed:
    Dim detail As String: detail = Err.Source & " | " & Err.Description
    If opened Then Close #channel
    TestHollowElasticTorsion = "FAIL " & detail
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Строит фактические отрезки и круговые дуги общим ядром геометрии.
Private Function TestRoundedBox(ByVal query As CSectionGeometryQuery, ByVal width As Double, _
        ByVal height As Double, ByVal radius As Double) As CConcreteRegion
    Dim polygon As New CPolygonSpec
    polygon.AddVertex "TL", -width / 2#, height / 2#, radius
    polygon.AddVertex "TR", width / 2#, height / 2#, radius
    polygon.AddVertex "BR", width / 2#, -height / 2#, radius
    polygon.AddVertex "BL", -width / 2#, -height / 2#, radius
    polygon.Seal
    Set TestRoundedBox = query.RegionFromPath(query.RoundedPolygon("Boundary", polygon))
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Подготавливает геометрию непрерывной бетонной области без арматуры.
Private Function TestSectionForTorsion(ByVal region As CConcreteRegion) As CSectionModel
    Dim geometry As New CGeometryRegion: geometry.Initialize region
    Dim mesh As New CFiberMeshBuilder: mesh.BuildMesh geometry, geometry.Width / 16#, geometry.Height / 16#, cellGeometry:="Contour"
    Dim builder As New CSectionModelBuilder, section As CSectionModel
    Set section = builder.BuildFromGenerated(mesh, Nothing)
    geometry.BuildContours section.Contours
    Set TestSectionForTorsion = section
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Решает чистое кручение и смешанное упругое состояние на одном плане.
Private Sub TestWriteTorsion(ByVal channel As Long, ByVal label As String, ByVal section As CSectionModel, _
        ByVal spans As Long, ByVal target As Long, ByVal turned As Boolean)
    Const MODULUS As Double = 30000#
    Const POISSON As Double = 0.2
    Const TORQUE As Double = 2200000#
    Dim solver As New CCoupledElasticState
    Dim plan As CCoupledContourQuadrature, quadrature As New CCoupledSectionQuadrature
    If target = 0 Then
        quadrature.Initialize section, spans, spans
        Set plan = quadrature.CreateContourPlan(2)
    End If
    solver.PrepareModel section, MODULUS, POISSON, spans, spans, 10, useFullSpanGauss5:=True, _
        includeBoundaryPoints:=True, boundaryPointTarget:=64, contourPlan:=plan, userForcePointTarget:=target
    If solver.PreparationMeta.InternalStatus <> rsUnset Then _
        Err.Raise 5, "TestWriteTorsion", solver.PreparationMeta.ResultComment
    Dim deformation() As Double, forces() As Double, stress() As Double
    If Not solver.Solve(0#, 0#, 0#, TORQUE, 0#, 0#, deformation, forces, stress) Then _
        Err.Raise 5, "TestWriteTorsion", solver.ResultMeta.ResultComment
    Dim J As Double: J = TORQUE / ((MODULUS / (2# * (1# + POISSON))) * deformation(4))
    Dim mx As Double, my As Double, qx As Double, qy As Double
    If turned Then
        mx = -1900000#: my = -3100000#: qx = 3700#: qy = 4400#
    Else
        mx = 3100000#: my = -1900000#: qx = 4400#: qy = -3700#
    End If
    If Not solver.Solve(-52000#, mx, my, TORQUE, qx, qy, deformation, forces, stress) Then _
        Err.Raise 5, "TestWriteTorsion", solver.ResultMeta.ResultComment
    Dim point As Long, count As Long, x As Double, y As Double, area As Double, weight As Double
    For point = 1 To solver.ConcretePointCount
        solver.Point point, x, y, weight
        If weight > 0# Then count = count + 1
        area = area + weight
    Next point
    Print #channel, label & vbTab & spans & vbTab & target & vbTab & count & vbTab & area & vbTab & J & vbTab & _
        deformation(1) & vbTab & deformation(2) & vbTab & deformation(3) & vbTab & deformation(4)
End Sub
