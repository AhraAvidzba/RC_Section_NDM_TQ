VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledCompressionProbe"
Option Explicit

' ==========================================================================
' Геометрический контроль силовых узлов по полосам линейного сжатия
' ==========================================================================
' Сравнивает положительную пробную функцию с её точным контурным интегралом.
' Функция относится к подготовке квадратуры и не использует материал или нагрузки.

Private mQuery As CSectionGeometryQuery, mRegion As CConcreteRegion
Private mProperties As TGeometryProperties
Private mWidth As Double, mHeight As Double

' Фиксирует геометрию в численном начале сечения и масштабы двух моментов.
Friend Sub Initialize(ByVal region As CConcreteRegion)
    If region Is Nothing Then ProbeError "Для проверки силовых точек нужна бетонная область."
    Dim query As New CSectionGeometryQuery, properties As TGeometryProperties
    Dim lower As Double, upper As Double, width As Double, height As Double
    query.RegionProperties region, properties
    query.ProjectionBounds region, 1#, 0#, lower, upper: width = upper - lower
    query.ProjectionBounds region, 0#, 1#, lower, upper: height = upper - lower
    If width <= 0# Or height <= 0# Then ProbeError "Габариты области проверки должны быть положительными."
    Set mRegion = region.Clone: Set mQuery = query
    mProperties = properties: mWidth = width: mHeight = height
End Sub

' Возвращает интегралы функции (n*r - c)+/h и двух плеч относительно центра бетона.
' h — доля габарита вдоль n. Сила приведена к площади, моменты дополнительно к своим габаритам.
Friend Sub Compare(ByRef points() As Double, ByVal nx As Double, ByVal ny As Double, ByVal depth As Double, _
        ByRef exact() As Double, ByRef integrated() As Double)
    If mRegion Is Nothing Then ProbeError "Подготовьте бетонную область перед проверкой силовых точек."
    If depth <= 0# Or depth > 1# Then ProbeError "Доля глубины сжатой полосы должна быть больше нуля и не больше единицы."
    Dim normalSize As Double, norm As Double
    normalSize = GeomMax(Abs(nx), Abs(ny))
    If normalSize = 0# Then ProbeError "Задайте направление сжатой полосы."
    nx = nx / normalSize: ny = ny / normalSize
    norm = Sqr(nx * nx + ny * ny): nx = nx / norm: ny = ny / norm

    Dim lower As Double, upper As Double, strip As Double, cut As Double, measure As Double
    mQuery.ProjectionBounds mRegion, nx, ny, lower, upper
    strip = (upper - lower) * depth: cut = upper - strip
    measure = mProperties.Area * strip
    If measure <= 0# Or cut >= upper Then ProbeError "Глубина пробной полосы меньше численного разрешения контура."
    ReDim exact(1 To 3): ReDim integrated(1 To 3)
    ExactResultants nx, ny, cut, measure, exact

    Dim point As Long, x As Double, y As Double, force As Double
    For point = LBound(points, 2) To UBound(points, 2)
        x = points(1, point): y = points(2, point)
        force = (nx * x + ny * y - cut) * points(3, point) / measure
        If force > 0# Then
            integrated(1) = integrated(1) + force
            integrated(2) = integrated(2) + force * (y - mProperties.CentroidY)
            integrated(3) = integrated(3) + force * (x - mProperties.CentroidX)
        End If
    Next point
    integrated(2) = integrated(2) / mHeight: integrated(3) = integrated(3) / mWidth
End Sub

' Интегрирует аффинную функцию и её первые моменты на точном отсечённом контуре.
Private Sub ExactResultants(ByVal nx As Double, ByVal ny As Double, ByVal cut As Double, ByVal measure As Double, _
        ByRef resultants() As Double)
    Dim clipped As CConcreteRegion, properties As TGeometryProperties
    Set clipped = mQuery.ClipHalfPlane(mRegion, nx, ny, cut)
    If clipped.SegmentCount = 0 Then ProbeError "При отсечении потеряна ненулевая пробная полоса бетона."
    mQuery.RegionProperties clipped, properties
    Dim force As Double, cx As Double, cy As Double
    cx = properties.CentroidX: cy = properties.CentroidY
    force = properties.Area * (nx * cx + ny * cy - cut)
    If force <= 0# Then ProbeError "Точный интеграл в непустой пробной полосе должен быть положительным."
    resultants(1) = force / measure
    resultants(2) = ((cy - mProperties.CentroidY) * force + nx * properties.Ixyc + ny * properties.Ixc) / (measure * mHeight)
    resultants(3) = ((cx - mProperties.CentroidX) * force + nx * properties.Iyc + ny * properties.Ixyc) / (measure * mWidth)
End Sub

' Измеряет ошибки на конечном наборе направлений и глубин в диагностике подготовки срезов.
' Относительное нормирование ограничено 0,005 площади для почти пустых полос.
Friend Function CoverageDetails(ByRef points() As Double) As String
    Const DIRECTION_COUNT As Long = 24, FORCE_FLOOR As Double = 0.005
    Dim depths As Variant: depths = Array(0.002, 0.005, 0.01, 0.02, 0.035, 0.06, 0.12, 0.24, 0.55, 0.85)
    Dim direction As Long, depthIndex As Long, angle As Double, nx As Double, ny As Double
    Dim exact() As Double, integrated() As Double, forceError As Double, errorScale As Double
    Dim maxForce As Double, maxMoment As Double, maxAbsoluteForce As Double
    For direction = 0 To DIRECTION_COUNT - 1
        angle = 2# * GEOM_PI * direction / DIRECTION_COUNT
        nx = Cos(angle): ny = Sin(angle)
        For depthIndex = LBound(depths) To UBound(depths)
            Compare points, nx, ny, CDbl(depths(depthIndex)), exact, integrated
            forceError = Abs(integrated(1) - exact(1))
            maxAbsoluteForce = GeomMax(maxAbsoluteForce, forceError)
            errorScale = GeomMax(exact(1), FORCE_FLOOR)
            maxForce = GeomMax(maxForce, forceError / errorScale)
            maxMoment = GeomMax(maxMoment, GeomMax(Abs(integrated(2) - exact(2)), Abs(integrated(3) - exact(3))) / errorScale)
        Next depthIndex
    Next direction
    CoverageDetails = "пробных полос " & CStr(DIRECTION_COUNT * (UBound(depths) - LBound(depths) + 1)) & _
        "; max ошибки N/M " & CStr(Round(100# * maxForce, 2)) & "/" & CStr(Round(100# * maxMoment, 2)) & "%" & _
        "; max абсолютная ошибка N от площади " & CStr(Round(100# * maxAbsoluteForce, 4)) & "%"
End Function

' Сообщает причину невозможности проверки квадратуры на заданной области.
Private Sub ProbeError(ByVal message As String)
    Err.Raise vbObjectError + 4641, "CCoupledCompressionProbe", message
End Sub
