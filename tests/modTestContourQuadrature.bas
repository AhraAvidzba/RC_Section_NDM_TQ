Attribute VB_Name = "modTestContourQuadrature"
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет координаты и веса на точных контурах. Файлы узлов предназначены
' для независимого вычисления геометрических моментов и принадлежности бетону.

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Готовит представительные сечения через те же запросы геометрии, что использует решатель.
Public Function TestContourQuadrature(ByVal folder As String) As String
    On Error GoTo Failed
    Dim query As New CSectionGeometryQuery, region As CConcreteRegion, opening As CConcreteRegion
    Dim summary As String, components As New Collection
    Set region = query.RectangleRegion(0#, 0#, 300#, 500#)
    summary = TestCase(folder, "Rectangle100", region, 1, 1, 2, 100)
    Set region = TestAngle(query, 0#)
    summary = summary & TestCase(folder, "Angle", region, 1, 1, 1, 50)
    Set region = TestAngle(query, GEOM_PI / 7#)
    summary = summary & TestCase(folder, "RotatedAngle", region, 2, 2, 1, 0)
    Set region = query.RectangleRegion(0#, 0#, 300#, 500#)
    Set opening = query.RectangleRegion(0#, 0#, 298#, 498#)
    Set region = query.SubtractContainedRegion(region, opening)
    summary = summary & TestCase(folder, "ThinBox", region, 1, 1, 1, 100)
    Set region = query.CircleRegion(0#, 0#, 100#)
    summary = summary & TestCase(folder, "Circle", region, 1, 1, 1, 0)
    Set opening = query.CircleRegion(7#, 2#, 89#)
    Set region = query.SubtractContainedRegion(region, opening)
    summary = summary & TestCase(folder, "EccentricRing", region, 1, 1, 1, 0)
    Set region = query.RectangleRegion(0#, 0#, 280#, 170#)
    Set opening = query.CircleRegion(-50#, 18#, 40#)
    Set region = query.SubtractContainedRegion(region, opening)
    Set opening = query.CircleRegion(62#, -22#, 40#)
    Set region = query.SubtractContainedRegion(region, opening)
    summary = summary & TestCase(folder, "TwoHoles", region, 2, 2, 1, 0)
    Set region = query.RectangleRegion(-35#, 80#, 70#, 60#): components.Add region
    Set region = query.CircleRegion(40#, -50#, 30#): components.Add region
    Set region = query.MergeDisjointRegions(components)
    summary = summary & TestCase(folder, "DisjointGeometry", region, 1, 1, 1, 0)
    TestContourQuadrature = summary & "TOTAL_CONTOUR_QUADRATURE: passed=8; failed=0"
    Exit Function
Failed:
    TestContourQuadrature = summary & "FAIL " & Err.Source & " | " & Err.Description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Создаёт Г-образный контур в повернутой системе координат.
Private Function TestAngle(ByVal query As CSectionGeometryQuery, ByVal angle As Double) As CConcreteRegion
    Dim points(1 To 6, 1 To 2) As Double, x As Variant, y As Variant, i As Long
    x = Array(0#, 300#, 300#, 40#, 40#, 0#): y = Array(0#, 0#, 50#, 50#, 500#, 500#)
    For i = 1 To 6
        points(i, 1) = x(i - 1) * Cos(angle) - y(i - 1) * Sin(angle)
        points(i, 2) = x(i - 1) * Sin(angle) + y(i - 1) * Cos(angle)
    Next i
    Set TestAngle = query.PolygonRegion(points)
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет вес и копирование плана, затем сохраняет численные узлы без локали Excel.
Private Function TestCase(ByVal folder As String, ByVal label As String, ByVal region As CConcreteRegion, _
        ByVal spansX As Long, ByVal spansY As Long, ByVal subdivisions As Long, ByVal expectedCount As Long) As String
    On Error GoTo Failed
    Dim plan As New CCoupledContourQuadrature, started As Double, seconds As Double
    started = Timer
    plan.Initialize region, spansX, spansY, subdivisions
    seconds = Timer - started
    If seconds < 0# Then seconds = seconds + 86400#
    If expectedCount > 0 And plan.Count <> expectedCount Then _
        Err.Raise 5, , "Фактическое число силовых узлов " & CStr(plan.Count) & " не совпало с контрольным."
    Dim points() As Double, check() As Double, i As Long, fileNumber As Integer
    plan.CopyPoints points
    If UBound(points, 1) <> 3 Or UBound(points, 2) <> plan.Count Then Err.Raise 5, , "Размер массива не совпадает с числом узлов."
    For i = 1 To plan.Count
        If points(3, i) <= 0# Then Err.Raise 5, , "У точки неположительный вес."
    Next i
    plan.CopyPoints check
    check(3, 1) = -1#
    plan.CopyPoints check
    If check(3, 1) <> points(3, 1) Then Err.Raise 5, , "Потребитель смог изменить сохранённый план."
    fileNumber = FreeFile
    Open folder & "\" & label & ".csv" For Output As #fileNumber
    Print #fileNumber, "X,Y,Weight"
    For i = 1 To plan.Count
        Print #fileNumber, Trim$(Str$(points(1, i))) & "," & Trim$(Str$(points(2, i))) & "," & Trim$(Str$(points(3, i)))
    Next i
    Close #fileNumber
    TestCase = label & " | points=" & CStr(plan.Count) & " | seconds=" & Trim$(Str$(seconds)) & vbCrLf
    Exit Function
Failed:
    Err.Raise Err.Number, "modTestContourQuadrature." & label, Err.Description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Пропускает один план через упругие операторы двух профилей, сохраняя физические проверки.
Public Function TestContourElasticOperators() As String
    On Error GoTo Failed
    Dim query As New CSectionGeometryQuery, region As CConcreteRegion, result As String
    Set region = query.RectangleRegion(0#, 0#, 300#, 500#)
    result = TestElasticCase("Rectangle", region, 1, 2, True)
    Set region = query.CircleRegion(0#, 0#, 100#)
    result = result & TestElasticCase("Circle", region, 2, 1, False, 100#)
    Set region = query.SubtractContainedRegion(region, query.CircleRegion(7#, 2#, 89#))
    result = result & TestElasticCase("EccentricRing", region, 2, 1, False)
    Set region = query.RectangleRegion(0#, 0#, 280#, 170#)
    Set region = query.SubtractContainedRegion(region, query.CircleRegion(-50#, 18#, 40#))
    Set region = query.SubtractContainedRegion(region, query.CircleRegion(62#, -22#, 40#))
    result = result & TestElasticCase("TwoHoles", region, 2, 1, False)
    TestRejectForeignPlan query
    TestContourElasticOperators = result & "TOTAL_CONTOUR_OPERATORS: passed=5; failed=0"
    Exit Function
Failed:
    TestContourElasticOperators = result & "FAIL " & Err.Source & " | " & Err.Description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Подготавливает рабочую модель в тех же координатах, что использует ядро.
Private Function TestOperatorSection(ByVal region As CConcreteRegion) As CSectionModel
    Dim geometry As New CGeometryRegion: geometry.Initialize region
    Dim mesh As New CFiberMeshBuilder
    mesh.BuildMesh geometry, geometry.Width / 16#, geometry.Height / 16#, cellGeometry:="Contour"
    Dim builder As New CSectionModelBuilder, section As CSectionModel
    Set section = builder.BuildFromGenerated(mesh, Nothing)
    geometry.BuildContours section.Contours
    Set TestOperatorSection = section
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сверяет все шесть интегралов, аналитическую плоскую часть и смену упругого профиля.
Private Function TestElasticCase(ByVal label As String, ByVal region As CConcreteRegion, ByVal spans As Long, _
        ByVal divisions As Long, ByVal checkOld As Boolean, Optional ByVal radius As Double = 0#) As String
    On Error GoTo Failed
    Const ELASTIC_MODULUS As Double = 30000#
    Const NEXT_MODULUS As Double = 36000#
    Dim section As CSectionModel: Set section = TestOperatorSection(region)
    Dim basis As New CCoupledSectionQuadrature: basis.Initialize section, spans, spans
    Dim plan As CCoupledContourQuadrature, started As Double, setupSeconds As Double
    started = Timer
    Set plan = basis.CreateContourPlan(divisions)
    setupSeconds = Timer - started
    If setupSeconds < 0# Then setupSeconds = setupSeconds + 86400#
    Dim first As New CCoupledElasticState, second As New CCoupledElasticState
    first.PrepareModel section, ELASTIC_MODULUS, 0#, spans, spans, divisions * 5, useFullSpanGauss5:=True, _
        includeBoundaryPoints:=True, boundaryPointTarget:=64, contourPlan:=plan
    second.PrepareModel section, NEXT_MODULUS, 0#, spans, spans, divisions * 5, useFullSpanGauss5:=True, _
        includeBoundaryPoints:=True, boundaryPointTarget:=64, contourPlan:=plan
    Dim i As Long, x As Double, y As Double, weight As Double, oldX As Double, oldY As Double, oldWeight As Double
    If first.PointCount <> second.PointCount Or first.ConcretePointCount <= plan.Count Then _
        Err.Raise 5, , "Повтор использовал другие узлы или потерял граничные точки."
    Dim positive As Long
    For i = 1 To first.PointCount
        first.CopyAxialIntegrationPoint i, x, y, weight
        second.CopyAxialIntegrationPoint i, oldX, oldY, oldWeight
        If x <> oldX Or y <> oldY Or weight <> oldWeight Then Err.Raise 5, , "Профили используют разные квадратуры."
        If weight > 0# Then positive = positive + 1
        If (i <= plan.Count) <> (weight > 0#) Then Err.Raise 5, , "Силовые и контрольные узлы перемешались."
    Next i
    If positive <> plan.Count Then Err.Raise 5, , "Упругий оператор потерял силовой узел."
    Dim n As Double, mx As Double, my As Double, torque As Double, qx As Double, qy As Double
    n = -52000#: mx = 3100000#: my = -1900000#: torque = 2200000#: qx = 4400#: qy = -3700#
    Dim deformation() As Double, scaled() As Double, recovered() As Double, stress() As Double, scaledStress() As Double
    If Not first.Solve(n, mx, my, torque, qx, qy, deformation, recovered, stress) Then _
        Err.Raise 5, , "Упругое равновесие первого профиля: " & first.ResultMeta.ResultComment
    Dim residual As Double
    residual = TestResultants(first, basis.frame.originX, basis.frame.originY, stress, Array(n, mx, my, torque, qx, qy))
    If Not second.Solve(n, mx, my, torque, qx, qy, scaled, recovered, scaledStress) Then _
        Err.Raise 5, , "Упругое равновесие второго профиля: " & second.ResultMeta.ResultComment
    Dim k As Long
    For k = 1 To 4
        TestNear deformation(k), scaled(k) * NEXT_MODULUS / ELASTIC_MODULUS, 0.00000001
    Next k
    For i = 1 To first.PointCount
        For k = 3 To 6
            TestNear stress(k, i), scaledStress(k, i), 0.00000001
        Next k
    Next i
    Dim query As New CSectionGeometryQuery, props As TGeometryProperties
    query.RegionProperties region, props
    Dim dx As Double, dy As Double, nx As Double, ny As Double, determinant As Double, kx As Double, ky As Double
    dx = props.CentroidX - basis.frame.OriginX: dy = props.CentroidY - basis.frame.OriginY
    nx = mx - n * dy: ny = my - n * dx
    determinant = props.Ixc * props.Iyc - props.Ixyc ^ 2
    kx = (nx * props.Iyc - ny * props.Ixyc) / (ELASTIC_MODULUS * determinant)
    ky = (ny * props.Ixc - nx * props.Ixyc) / (ELASTIC_MODULUS * determinant)
    TestNear deformation(1), n / (ELASTIC_MODULUS * props.Area) - kx * dy - ky * dx, 0.000001
    TestNear deformation(2), kx, 0.000001
    TestNear deformation(3), ky, 0.000001
    If radius > 0# Then TestNear deformation(4), torque / (0.5 * ELASTIC_MODULUS * GEOM_PI * radius ^ 4 / 2#), 0.000001
    If checkOld Then
        Dim original As New CCoupledElasticState
        original.PrepareModel section, ELASTIC_MODULUS, 0#, spans, spans, divisions * 5, useFullSpanGauss5:=True, _
            includeBoundaryPoints:=True, boundaryPointTarget:=64
        If Not original.Solve(n, mx, my, torque, qx, qy, scaled, recovered, scaledStress) Then _
            Err.Raise 5, , "Исходный упругий расчёт прямоугольника не прошёл контроль."
        For k = 1 To 4: TestNear deformation(k), scaled(k), 0.00000001: Next k
    End If
    TestElasticCase = label & " | points=" & CStr(plan.Count) & " | boundary=" & CStr(first.PointCount - plan.Count) & _
        " | setup_seconds=" & Trim$(Str$(setupSeconds)) & " | force_error=" & Trim$(Str$(residual)) & vbCrLf
    Exit Function
Failed:
    Err.Raise Err.Number, "modTestContourQuadrature." & label, Err.Description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Самостоятельно суммирует напряжения вместе с их плечами в локальной системе.
Private Function TestResultants(ByVal state As CCoupledElasticState, ByVal originX As Double, ByVal originY As Double, _
        ByRef stress() As Double, ByVal expected As Variant) As Double
    Dim result(1 To 6) As Double, i As Long, x As Double, y As Double, area As Double
    For i = 1 To state.PointCount
        state.Point i, x, y, area
        x = x - originX: y = y - originY
        result(1) = result(1) + area * stress(3, i)
        result(2) = result(2) + area * y * stress(3, i)
        result(3) = result(3) + area * x * stress(3, i)
        result(4) = result(4) + area * (x * stress(6, i) - y * stress(5, i))
        result(5) = result(5) + area * stress(5, i)
        result(6) = result(6) + area * stress(6, i)
    Next i
    Dim relative As Double
    For i = 1 To 6
        relative = Abs(result(i) / CDbl(expected(i - 1)) - 1#)
        TestResultants = GeomMax(TestResultants, relative)
    Next i
    If TestResultants > 0.00000001 Then Err.Raise 5, , "Относительное расхождение интегралов шести усилий " & CStr(TestResultants) & "."
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет точность масштабирования с нижней границей для нулевого результата.
Private Sub TestNear(ByVal actual As Double, ByVal expected As Double, ByVal tolerance As Double)
    If Abs(actual - expected) > tolerance * GeomMax(Abs(expected), 0.000000000001) + 0.00000000000001 Then _
        Err.Raise 5, , "Расхождение " & CStr(actual) & " и " & CStr(expected) & "."
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Отклоняет план равновеликого прямоугольника с другими пропорциями и смену интервалов.
Private Sub TestRejectForeignPlan(ByVal query As CSectionGeometryQuery)
    Dim first As CSectionModel, foreign As CSectionModel, basis As New CCoupledSectionQuadrature
    Set first = TestOperatorSection(query.RectangleRegion(0#, 0#, 300#, 500#))
    Set foreign = TestOperatorSection(query.RectangleRegion(0#, 0#, 500#, 300#))
    basis.Initialize first, 1, 1
    Dim plan As CCoupledContourQuadrature: Set plan = basis.CreateContourPlan(2)
    Dim state As New CCoupledElasticState, failure As Long
    On Error Resume Next
    state.PrepareModel foreign, 30000#, 0#, 1, 1, 10, useFullSpanGauss5:=True, contourPlan:=plan
    failure = Err.Number: Err.Clear
    On Error GoTo 0
    If failure <> vbObjectError + 4640 Then Err.Raise 5, , "Подключён план чужой геометрии."
    On Error Resume Next
    state.PrepareModel first, 30000#, 0#, 2, 1, 10, useFullSpanGauss5:=True, contourPlan:=plan
    failure = Err.Number: Err.Clear
    On Error GoTo 0
    If failure <> vbObjectError + 4640 Then Err.Raise 5, , "Подключён план чужого базиса."
End Sub
