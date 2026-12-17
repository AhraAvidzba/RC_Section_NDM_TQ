Attribute VB_Name = "modTestContourQuadrature"
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет координаты и веса на точных контурах. Файлы узлов предназначены
' для независимого вычисления геометрических моментов и принадлежности бетону.

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Готовит представительные сечения через те же запросы геометрии, что использует решатель.
Public Function TestContourQuadrature(ByVal folder As String, Optional ByVal checkCompression As Boolean = False, _
        Optional ByVal target As Long = 0) As String
    On Error GoTo Failed
    Dim query As New CSectionGeometryQuery, region As CConcreteRegion, opening As CConcreteRegion
    Dim summary As String, components As New Collection
    Set region = query.RectangleRegion(0#, 0#, 300#, 500#)
    summary = TestCase(folder, "Rectangle100", region, 1, 1, 2, 100, checkCompression, target)
    Set region = TestAngle(query, 0#)
    summary = summary & TestCase(folder, "Angle", region, 1, 1, 1, 50, checkCompression, target)
    Set region = TestAngle(query, GEOM_PI / 7#)
    summary = summary & TestCase(folder, "RotatedAngle", region, 2, 2, 1, 0, checkCompression, target)
    Set region = query.RectangleRegion(0#, 0#, 300#, 500#)
    Set opening = query.RectangleRegion(0#, 0#, 298#, 498#)
    Set region = query.SubtractContainedRegion(region, opening)
    summary = summary & TestCase(folder, "ThinBox", region, 1, 1, 1, 100, checkCompression, target)
    Set region = query.CircleRegion(0#, 0#, 100#)
    summary = summary & TestCase(folder, "Circle", region, 1, 1, 1, 0, checkCompression, target)
    Set opening = query.CircleRegion(7#, 2#, 89#)
    Set region = query.SubtractContainedRegion(region, opening)
    summary = summary & TestCase(folder, "EccentricRing", region, 1, 1, 1, 0, checkCompression, target)
    Set region = query.RectangleRegion(0#, 0#, 280#, 170#)
    Set opening = query.CircleRegion(-50#, 18#, 40#)
    Set region = query.SubtractContainedRegion(region, opening)
    Set opening = query.CircleRegion(62#, -22#, 40#)
    Set region = query.SubtractContainedRegion(region, opening)
    summary = summary & TestCase(folder, "TwoHoles", region, 2, 2, 1, 0, checkCompression, target)
    Set region = query.RectangleRegion(-35#, 80#, 70#, 60#): components.Add region
    Set region = query.CircleRegion(40#, -50#, 30#): components.Add region
    Set region = query.MergeDisjointRegions(components)
    summary = summary & TestCase(folder, "DisjointGeometry", region, 1, 1, 1, 0, checkCompression, target)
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
        ByVal spansX As Long, ByVal spansY As Long, ByVal subdivisions As Long, ByVal expectedCount As Long, _
        ByVal checkCompression As Boolean, ByVal target As Long) As String
    On Error GoTo Failed
    Dim plan As New CCoupledContourQuadrature, started As Double, seconds As Double
    started = Timer
    plan.Initialize region, spansX, spansY, subdivisions, checkCompression, target
    If target > 0 Then
        If plan.Count < 0.8 * target Or plan.Count > 1.2 * target Then Err.Raise 5, , "Число точек вне диапазона 80–120% от цели."
        expectedCount = 0 ' Точный размер исходной квадратуры проверяется только без заданной цели.
    End If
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
    TestCase = label & " | points=" & CStr(plan.Count) & " | seconds=" & Trim$(Str$(seconds))
    If checkCompression Then
        If Len(plan.CompressionCoverage) = 0 Then Err.Raise 5, , "Покрытие сжатой полосы не проверено при подготовке."
        TestExportCompressionProbes folder & "\" & label & "-Probes.csv", region, points
        TestExportCandidateChords folder & "\" & label & "-Candidates.csv", region
        TestCase = TestCase & " | " & plan.CompressionCoverage
    End If
    TestCase = TestCase & vbCrLf
    Exit Function
Failed:
    Err.Raise Err.Number, "modTestContourQuadrature." & label, Err.Description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет независимую выборку глубин и направлений с точным и дискретным откликом.
Private Sub TestExportCompressionProbes(ByVal path As String, ByVal region As CConcreteRegion, ByRef points() As Double)
    Dim probe As New CCoupledCompressionProbe: probe.Initialize region
    Dim fileNumber As Integer, written As Boolean
    Dim row As String, nx As Double, ny As Double, angle As Double, depth As Variant
    Dim direction As Long, i As Long, exact() As Double, integrated() As Double
    On Error GoTo Failed
    fileNumber = FreeFile
    Open path For Output As #fileNumber
    written = True
    Print #fileNumber, "Nx,Ny,Depth,ExactN,ExactMx,ExactMy,QuadratureN,QuadratureMx,QuadratureMy"
    For direction = 0 To 23
        angle = GEOM_PI * direction / 12#
        If direction Mod 3 <> 0 Then angle = angle + 0.023 ' Часть проб поворачивается относительно направлений подготовки.
        nx = Cos(angle): ny = Sin(angle)
        For Each depth In Array(0.002, 0.01, 0.02, 0.07, 0.23, 0.58, 1#)
            probe.Compare points, nx, ny, CDbl(depth), exact, integrated
            row = Trim$(Str$(nx)) & "," & Trim$(Str$(ny)) & "," & Trim$(Str$(depth))
            For i = 1 To 3: row = row & "," & Trim$(Str$(exact(i))): Next i
            For i = 1 To 3: row = row & "," & Trim$(Str$(integrated(i))): Next i
            Print #fileNumber, row
        Next depth
    Next direction
    Close #fileNumber
    Exit Sub
Failed:
    Dim number As Long, description As String
    number = Err.Number: description = Err.Description
    If written Then Close #fileNumber
    Err.Raise number, "TestExportCompressionProbes", description
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет точки из внутренних интервалов хорд. Нормали прямых участков
' дополняют равномерные направления, чтобы не пропускать повёрнутые грани.
Private Sub TestExportCandidateChords(ByVal path As String, ByVal region As CConcreteRegion)
    Dim query As New CSectionGeometryQuery, fileNumber As Integer, written As Boolean
    Dim angle As Double, direction As Long, edge As Long, loopID As Long
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, cx As Double, cy As Double, sweep As Double
    Dim dx As Double, dy As Double, length As Double, pointCount As Long
    On Error GoTo Failed
    fileNumber = FreeFile
    Open path For Output As #fileNumber
    written = True
    Print #fileNumber, "X,Y,Nx,Ny,Depth"
    For direction = 0 To 47
        angle = GEOM_PI * direction / 24#
        TestWriteCandidateChords fileNumber, query, region, Cos(angle), Sin(angle), pointCount
    Next direction
    For edge = 1 To region.SegmentCount
        region.GetSegment edge, x1, y1, x2, y2, cx, cy, sweep, loopID
        If Abs(sweep) <= GEOM_TOLERANCE Then
            dx = x2 - x1: dy = y2 - y1: length = Sqr(dx * dx + dy * dy)
            If length > GEOM_TOLERANCE Then
                TestWriteCandidateChords fileNumber, query, region, -dy / length, dx / length, pointCount
                TestWriteCandidateChords fileNumber, query, region, dy / length, -dx / length, pointCount
            End If
        End If
    Next edge
    If pointCount = 0 Then Err.Raise 5, , "Через бетонную область не проведены пригодные хорды."
    Close #fileNumber
    Exit Sub
Failed:
    Dim number As Long, description As String
    number = Err.Number: description = Err.Description
    If written Then Close #fileNumber
    Err.Raise number, "TestExportCandidateChords", description
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Для каждой близкой к краю хорды использует все бетонные интервалы до и после отверстий.
Private Sub TestWriteCandidateChords(ByVal fileNumber As Integer, ByVal query As CSectionGeometryQuery, _
        ByVal region As CConcreteRegion, ByVal nx As Double, ByVal ny As Double, ByRef pointCount As Long)
    Dim lower As Double, upper As Double, cut As Double, depth As Variant
    query.ProjectionBounds region, nx, ny, lower, upper
    Dim intervals As Variant, fraction As Variant, interval As Long, t As Double, x As Double, y As Double
    For Each depth In Array(0.001, 0.004, 0.012, 0.032, 0.075)
        cut = upper - CDbl(depth) * (upper - lower)
        intervals = query.LineIntervals(region, nx * cut, ny * cut, -ny, nx)
        If Not IsEmpty(intervals) Then
            For interval = LBound(intervals, 1) To UBound(intervals, 1)
                For Each fraction In Array(0.112701665379258, 0.5, 0.887298334620742)
                    t = intervals(interval, 1) + CDbl(fraction) * (intervals(interval, 2) - intervals(interval, 1))
                    x = nx * cut - ny * t: y = ny * cut + nx * t
                    If query.ContainsPoint(region, x, y, False) Then
                        Print #fileNumber, Trim$(Str$(x)) & "," & Trim$(Str$(y)) & "," & _
                            Trim$(Str$(nx)) & "," & Trim$(Str$(ny)) & "," & Trim$(Str$(depth))
                        pointCount = pointCount + 1
                    End If
                Next fraction
            Next interval
        End If
    Next depth
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Экспортирует кандидатов двух холодных опытов в том же численном начале, что и решатель.
Public Function TestContourASDCandidates(ByVal folder As String) As String
    On Error GoTo Failed
    Dim shape As Variant, query As CSectionGeometryQuery, frame As CSectionNumericalFrame
    Dim section As CSectionModel, layout As CTransverseRebarLayout, region As CConcreteRegion
    For Each shape In Array("Ring", "TwoHoles")
        Set query = New CSectionGeometryQuery: Set frame = New CSectionNumericalFrame
        TestMakeASDSection CStr(shape), section, layout
        query.Initialize section: frame.Initialize section
        Set region = frame.CenterRegion(query.ConcreteDomain)
        TestExportCandidateChords folder & "\" & CStr(shape) & "-ASDCandidates.csv", region
    Next shape
    TestContourASDCandidates = "TOTAL_ASD_CANDIDATES: passed=2; failed=0"
    Exit Function
Failed:
    TestContourASDCandidates = "FAIL " & Err.Source & " | " & Err.Description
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

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выполняет холодный совместный поиск НДС и предела на одном заданном контуре.
' Все входы и срок одинаковы для штатной квадратуры и точных срезов.
Public Function TestContourASD(ByVal shapeName As String, ByVal useSlices As Boolean, ByVal pointTarget As Long, _
        ByVal fullSearch As Boolean, ByVal timeLimit As Double, Optional ByVal loadPath As String = "LambdaAll6") As String
    On Error GoTo Failed
    Dim section As CSectionModel, layout As CTransverseRebarLayout
    TestMakeASDSection shapeName, section, layout
    Dim settings As New CSystemSettingsReader, provider As New CMaterialModelProvider, spec As New CMaterialModelSpec
    settings.LoadFromWorkbook ThisWorkbook
    provider.Initialize settings
    spec.Initialize "ULS(I)", "ThreeLine", "UseDiagram", "TwoLine"
    Dim limits As New CCoupledASDStrainLimits, analysis As New CCoupledSectionAnalysis
    limits.Initialize 0.001, 0#, False
    analysis.Initialize section, layout, provider, 0.2, 0.12, 80#, 125#, 16# / 30#, 0.002, "A400", 45, _
        concreteLaw:="ASD", concreteLimits:=limits
    Dim start As Double, setup As Double
    start = Timer
    analysis.ConfigureNumericalControl 64, False, pointTarget, useContourSlices:=useSlices
    setup = Timer - start
    If setup < 0# Then setup = setup + 86400#
    analysis.ConfigureCapacityTermination Not fullSearch, 5#, timeLimit
    Dim cx As Double, cy As Double, area As Double
    section.ConcreteMeshCentroid cx, cy, area
    Dim loads As New CSectionLoadState
    loads.Initialize -50000#, 2400000#, -1700000#, cx + 15#, cy - 20#
    loads.SetSpatialComponents 280000#, 2500#, -1900#
    Dim budget As CCoupledWallBudget: Set budget = analysis.NewCombinationBudget(includeCapacitySearch:=True)
    Dim result As CCapacityResult, meta As CResultMeta, state As CSectionStateResult
    Dim resultants() As Double, targetTrace As CCoupledLoadTrace, capacityTrace As CCoupledLoadTrace
    Dim targetSeconds As Double
    Set result = analysis.SolveTargetAndCapacity(loads, loadPath, spec, 1#, 300#, 0.0001, 45, 0.02, _
        budget, meta, state, resultants, targetTrace, targetSeconds, capacityTrace)
    Dim text As String
    text = "Shape=" & shapeName & vbCrLf & "Slices=" & CStr(useSlices) & vbCrLf & "Full=" & CStr(fullSearch) & vbCrLf & _
        "ForceTarget=" & CStr(pointTarget) & vbCrLf & "Path=" & result.PathResolved & vbCrLf & _
        "SetupSeconds=" & Trim$(Str$(setup)) & vbCrLf & "ElapsedSeconds=" & Trim$(Str$(budget.ElapsedSeconds)) & vbCrLf & _
        "TargetSeconds=" & Trim$(Str$(targetSeconds)) & vbCrLf & "Direct=" & ResultInternalStatusToText(meta.InternalStatus) & vbCrLf & _
        "Capacity=" & result.Status & vbCrLf & "Reason=" & result.LimitState & vbCrLf
    If Not targetTrace Is Nothing Then text = text & "TargetSteps=" & CStr(targetTrace.Count) & vbCrLf
    If Not capacityTrace Is Nothing Then text = text & "CapacitySteps=" & CStr(capacityTrace.Count) & vbCrLf
    If meta.InternalStatus = rsSuccess And Not state Is Nothing Then text = text & TestExportASDEquilibrium(state, "Direct")
    If result.HasUltimatePoint Then
        text = text & "Lambda=" & Trim$(Str$(result.LambdaCapacity)) & vbCrLf
        text = text & TestExportASDEquilibrium(result.StateResult, "Capacity")
    End If
    text = text & "TargetDiagnostic=" & meta.diagnosticDetails & vbCrLf & _
        "CapacityDiagnostic=" & result.ResultMeta.diagnosticDetails & vbCrLf
    TestContourASD = text
    Exit Function
Failed:
    TestContourASD = "EXCEPTION " & Err.Source & " | " & Err.Description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Готовит круг, эксцентричное кольцо и прямоугольник с двумя круглыми отверстиями.
Private Sub TestMakeASDSection(ByVal shapeName As String, ByRef section As CSectionModel, ByRef layout As CTransverseRebarLayout)
    Dim query As New CSectionGeometryQuery, region As CConcreteRegion, opening As CConcreteRegion
    Dim builder As New CSectionDefinitionBuilder, hoop As CGeometryPath
    builder.Initialize "TestContourASD"
    Dim x As Double, y As Double, i As Long, theta As Double
    Select Case shapeName
        Case "Circle", "Ring"
            Set region = query.CircleRegion(0#, 0#, 150#)
            If shapeName = "Ring" Then
                Set opening = query.CircleRegion(17#, -11#, 80#)
                Set region = query.SubtractContainedRegion(region, opening)
            End If
            Set section = TestOperatorSection(region)
            For i = 0 To 7
                theta = i * GEOM_PI / 4#
                x = 117# * Cos(theta): y = 117# * Sin(theta)
                section.AddRebarElement x, y, 16#, GEOM_PI * 64#, "A400"
            Next i
            Set hoop = builder.CirclePath("Hoop", 0#, 0#, 131#)
        Case "TwoHoles"
            Set region = query.RectangleRegion(0#, 0#, 340#, 270#)
            Set opening = query.CircleRegion(-72#, 15#, 50#)
            Set region = query.SubtractContainedRegion(region, opening)
            Set opening = query.CircleRegion(58#, -21#, 50#)
            Set region = query.SubtractContainedRegion(region, opening)
            Set section = TestOperatorSection(region)
            For i = -1 To 1
                section.AddRebarElement 130# * i, -100#, 16#, GEOM_PI * 64#, "A400"
                section.AddRebarElement 130# * i, 100#, 16#, GEOM_PI * 64#, "A400"
            Next i
            Set hoop = builder.RectanglePath("Hoop", -149#, -114#, 298#, 228#)
        Case Else
            Err.Raise 5, "modTestContourQuadrature", "Неизвестный контрольный контур."
    End Select
    Set layout = New CTransverseRebarLayout
    layout.AddGroup hoop, 8#, 80#, "A400"
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет независимые входы для сверки шести результирующих и приведённой невязки.
Private Function TestExportASDEquilibrium(ByVal state As CSectionStateResult, ByVal tag As String) As String
    If state Is Nothing Then Err.Raise 5, "modTestContourQuadrature", "Отсутствует рассчитанное состояние " & tag & "."
    Dim target() As Double, actual() As Double, area As Double, length As Double, i As Long, text As String
    state.CopyCoupledEquilibrium target, actual, area, length
    text = tag & "Area=" & Trim$(Str$(area)) & vbCrLf & tag & "Length=" & Trim$(Str$(length)) & vbCrLf
    For i = 1 To 6
        text = text & tag & "Target" & CStr(i) & "=" & Trim$(Str$(target(i))) & vbCrLf
        text = text & tag & "Actual" & CStr(i) & "=" & Trim$(Str$(actual(i))) & vbCrLf
    Next i
    TestExportASDEquilibrium = text
End Function
