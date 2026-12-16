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
