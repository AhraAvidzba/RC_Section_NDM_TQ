VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledContourQuadrature"
Option Explicit

' ==========================================================================
' Положительная силовая квадратура на точных срезах бетонной области
' ==========================================================================
' Использует локальные координаты сечения. Узлы фиксируются до подготовки материала.
' Контроль геометрии не заменяет оценку нелинейных интегралов напряжений.

Private Const INNER_ORDER As Long = 5
Private Const MOMENT_TOLERANCE As Double = 0.00000001
Private Const MAX_SPLIT_DEPTH As Long = 10

Private mQuery As CSectionGeometryQuery
Private mRules(1 To 15) As CCoupledGaussianRule
Private mPoints() As Double, mCount As Long, mRoom As Long
Private mReady As Boolean
Private mBoundary() As TRegionEdge, mBoundaryCount As Long, mHole() As Boolean, mArea As Double
Private mSpansX As Long, mSpansY As Long, mSubdivisions As Long
Private mCompressionCoverage As String
Private mBudget As CCoupledWallBudget

' Пересекает каждый исходный прямоугольник с геометрией, не смешивая интервалы базиса.
' subdivisions задаёт композицию квадратуры внутри интервала, одинаковую для полных блоков.
Friend Sub Initialize(ByVal region As CConcreteRegion, ByVal spansX As Long, ByVal spansY As Long, _
        Optional ByVal subdivisions As Long = 1, Optional ByVal checkCompression As Boolean = False, _
        Optional ByVal target As Long = 0, Optional ByVal budget As CCoupledWallBudget = Nothing)
    If mReady Then GeometryError "Подготовленные силовые точки неизменяемы."
    If region Is Nothing Then GeometryError "Передайте точную бетонную область."
    If spansX < 1 Or spansY < 1 Or subdivisions < 1 Then GeometryError "Задайте положительное число интервалов и делений."
    Erase mPoints: mCount = 0: mRoom = 0
    Set mBudget = budget
    Set mQuery = New CSectionGeometryQuery
    Dim geometry As New CGeometryRegion: geometry.Initialize region
    Dim divisions As Long: divisions = subdivisions
    Do
        mCount = 0
        PrepareGrid geometry, spansX * divisions, spansY * divisions
        If mCount = 0 Then GeometryError "В бетонной области не получено силовых точек."
        If target = 0 Or mCount >= 0.8 * target Then Exit Do
        divisions = GeomMax(divisions + 1, -Int(-divisions * Sqr(CDbl(target) / mCount)))
    Loop
    If target > 0 And mCount > target Then
        Dim reducer As New CCoupledQuadratureReducer
        reducer.Reduce mPoints, mCount, target, spansX, spansY, geometry.minX, geometry.minY, geometry.width, geometry.height, mBudget
        If mCount < 0.8 * target Then GeometryError "Задано " & CStr(target) & " силовых точек. После сокращения осталось " & CStr(mCount) & "."
    End If
    If Not MomentsAgree(region, 1) Then GeometryError "Силовые точки не сохраняют площадь и моменты бетонной области."
    Dim ix As Long
    For ix = 1 To mCount
        If ix Mod 256 = 0 Then
            If Not mBudget Is Nothing Then mBudget.RequireAvailable
        End If
        If Not geometry.ContainsPoint(mPoints(1, ix), mPoints(2, ix)) Then _
            GeometryError "Силовая точка оказалась вне точного контура бетона."
    Next ix
    ReDim Preserve mPoints(1 To 3, 1 To mCount)
    mRoom = mCount
    mSpansX = spansX: mSpansY = spansY: mSubdivisions = subdivisions: mArea = region.Area
    region.CopyEdges mBoundary, mBoundaryCount
    ReDim mHole(1 To region.LoopCount)
    For ix = 1 To region.LoopCount: mHole(ix) = region.LoopIsOpening(ix): Next ix
    If checkCompression Then
        Dim probe As New CCoupledCompressionProbe
        probe.Initialize region
        mCompressionCoverage = probe.CoverageDetails(mPoints)
    End If
    If Not mBudget Is Nothing Then mBudget.RequireAvailable
    Set mBudget = Nothing
    mReady = True
End Sub

' Строит исходный материал для сокращения, сохраняя интервалы B-сплайнов.
Private Sub PrepareGrid(ByVal geometry As CGeometryRegion, ByVal nx As Long, ByVal ny As Long)
    Dim ix As Long, iy As Long, ax As Double, ay As Double, bx As Double, by As Double
    For iy = 1 To ny
        ay = geometry.minY + geometry.height * ((iy - 1) / ny)
        by = geometry.minY + geometry.height * (iy / ny)
        For ix = 1 To nx
            If ix Mod 16 = 1 Then
                If Not mBudget Is Nothing Then mBudget.RequireAvailable
            End If
            ax = geometry.minX + geometry.width * ((ix - 1) / nx)
            bx = geometry.minX + geometry.width * (ix / nx)
            PrepareCell geometry, ax, ay, bx, by
        Next ix
    Next iy
End Sub

' Исключает перенос плана на другой контур, порядок интервалов или численное начало.
' Координаты сравниваются в том виде, в котором они переданы при подготовке поля.
Friend Sub RequireCompatible(ByVal region As CConcreteRegion, ByVal spansX As Long, ByVal spansY As Long, _
        ByVal subdivisions As Long)
    If Not mReady Or region Is Nothing Then GeometryError "Передайте подготовленные силовые точки и бетонную область."
    If spansX <> mSpansX Or spansY <> mSpansY Or subdivisions <> mSubdivisions Then _
        GeometryError "Интервалы базиса или деления не совпадают с подготовленным планом."
    If region.Area <> mArea Or region.LoopCount <> UBound(mHole) Then _
        GeometryError "Бетонная область не совпадает с подготовленным планом."
    Dim edges() As TRegionEdge, count As Long, i As Long
    region.CopyEdges edges, count
    If count <> mBoundaryCount Then GeometryError "Контур не совпадает с подготовленным планом."
    For i = 1 To region.LoopCount
        If region.LoopIsOpening(i) <> mHole(i) Then GeometryError "Расположение отверстий не совпадает с подготовленным планом."
    Next i
    For i = 1 To count
        If Not SameBoundaryEdge(edges(i), mBoundary(i)) Then _
            GeometryError "Контур или численное начало не совпадают с подготовленным планом."
    Next i
End Sub

' Сравнивает все данные ребра, влияющие на контур и интерпретацию дуги.
Private Function SameBoundaryEdge(ByRef a As TRegionEdge, ByRef b As TRegionEdge) As Boolean
    SameBoundaryEdge = (a.LoopID = b.LoopID And a.X1 = b.X1 And a.Y1 = b.Y1 And a.X2 = b.X2 And a.Y2 = b.Y2 _
        And a.CenterX = b.CenterX And a.CenterY = b.CenterY And a.Sweep = b.Sweep)
End Function

' Возвращает число принятых силовых узлов с положительными весами.
Friend Property Get Count() As Long
    If Not mReady Then GeometryError "Силовая квадратура не подготовлена."
    Count = mCount
End Property

' Передаёт копию: строки X, Y, площадь, столбцы по узлам.
Friend Sub CopyPoints(ByRef points() As Double)
    If Not mReady Then GeometryError "Силовая квадратура не подготовлена."
    points = mPoints
End Sub

' Возвращает результат геометрического контроля, выполненного при подготовке плана.
Friend Property Get CompressionCoverage() As String
    If Not mReady Then GeometryError "Силовая квадратура не подготовлена."
    CompressionCoverage = mCompressionCoverage
End Property

' Обрабатывает полную ячейку прежним тензорным правилом. Пересечённые части вычисляются отдельно.
Private Sub PrepareCell(ByVal geometry As CGeometryRegion, ByVal ax As Double, ByVal ay As Double, _
        ByVal bx As Double, ByVal by As Double)
    If Not geometry.MeshBoundaryCrossesCell(ax, ay, bx, by) Then
        If geometry.ContainsPoint(ax + (bx - ax) / 2#, ay + (by - ay) / 2#) Then _
            AppendRectangle ax, ay, bx, by
        Exit Sub
    End If
    Dim pieces As Collection, piece As CConcreteRegion
    Set pieces = geometry.ClipCell(ax, ay, bx, by)
    For Each piece In pieces
        PreparePiece piece, 0
    Next piece
End Sub

' Сохраняет порядок обхода по Y, затем по X внутри полного блока.
Private Sub AppendRectangle(ByVal ax As Double, ByVal ay As Double, ByVal bx As Double, ByVal by As Double)
    Dim rule As CCoupledGaussianRule: Set rule = GaussianRule(INNER_ORDER)
    Dim node() As Double, weight() As Double, i As Long, j As Long
    rule.CopyUnitRule node, weight
    For j = 1 To INNER_ORDER
        For i = 1 To INNER_ORDER
            AppendPoint ax + node(i) * (bx - ax), ay + node(j) * (by - ay), _
                (bx - ax) * (by - ay) * weight(i) * weight(j)
        Next i
    Next j
End Sub

' Повышает внешний порядок только для связной части, которая не прошла проверку моментов.
' Если порядок 15 недостаточен, повторяет опыт на точных подобластях без переноса состояний.
Private Sub PreparePiece(ByVal region As CConcreteRegion, ByVal depth As Long)
    If Not mBudget Is Nothing Then mBudget.RequireAvailable
    Dim cuts() As Double, tangentX() As Double, count As Long, tangentCount As Long, curved As Boolean, oblique As Boolean
    ProjectEvents region, cuts, count, tangentX, tangentCount, curved, oblique
    If count < 2 Then GeometryError "Не удалось выделить полосы ненулевой ширины для бетонной части."
    Dim first As Long: first = mCount + 1
    Dim orders As Variant
    If curved Then
        orders = Array(5, 8, 12, 15)
    ElseIf oblique Then
        orders = Array(8)
    Else
        orders = Array(5)
    End If
    Dim order As Variant
    For Each order In orders
        mCount = first - 1
        AppendStrips region, cuts, count, tangentX, tangentCount, CLng(order)
        If mCount >= first Then
            If MomentsAgree(region, first) Then Exit Sub
        End If
    Next order
    mCount = first - 1
    If depth >= MAX_SPLIT_DEPTH Then GeometryError "Не удалось сохранить площадь и моменты бетонной части при локальном уточнении срезов."
    Dim divider As Double: divider = cuts(1) + (cuts(count) - cuts(1)) / 2#
    If divider - cuts(1) <= GEOM_BOUNDARY_TOLERANCE Or cuts(count) - divider <= GEOM_BOUNDARY_TOLERANCE Then _
        GeometryError "Ширина бетонной части ниже разрешения точного построителя срезов."
    Dim half As CConcreteRegion, pieces As Collection, piece As CConcreteRegion, side As Long
    For side = -1 To 1 Step 2
        Set half = mQuery.ClipHalfPlane(region, CDbl(side), 0#, side * divider)
        If half.SegmentCount = 0 Then GeometryError "При делении области потеряна часть контура."
        Set pieces = mQuery.ConnectedRegions(half)
        For Each piece In pieces
            PreparePiece piece, depth + 1
        Next piece
    Next side
    If mCount < first Then GeometryError "Локальное уточнение не дало силовых точек."
    If Not MomentsAgree(region, first) Then GeometryError "Сумма квадратур подобластей не сохраняет моменты исходной части."
End Sub

' Выделяет все проекции стыков и экстремумов дуг. Внутри интервала порядок пересечений постоянен.
Private Sub ProjectEvents(ByVal region As CConcreteRegion, ByRef cuts() As Double, ByRef count As Long, _
        ByRef tangentX() As Double, ByRef tangentCount As Long, ByRef curved As Boolean, ByRef oblique As Boolean)
    Dim edges() As TRegionEdge, edgeCount As Long, i As Long, minimum As Double, maximum As Double, radius As Double
    region.CopyEdges edges, edgeCount
    For i = 1 To edgeCount
        modGeometryPrimitives.AddScalar cuts, count, edges(i).X1
        modGeometryPrimitives.AddScalar cuts, count, edges(i).X2
        If edges(i).Sweep <> 0# Then
            curved = True
            minimum = 1E+100: maximum = -1E+100
            modGeometryPrimitives.AccumulateEdgeProjection edges(i), 1#, 0#, minimum, maximum
            modGeometryPrimitives.AddScalar cuts, count, minimum
            modGeometryPrimitives.AddScalar cuts, count, maximum
            radius = Sqr((edges(i).X1 - edges(i).CenterX) ^ 2 + (edges(i).Y1 - edges(i).CenterY) ^ 2)
            If Abs(minimum - (edges(i).CenterX - radius)) <= GEOM_BOUNDARY_TOLERANCE Then _
                modGeometryPrimitives.AddScalar tangentX, tangentCount, minimum
            If Abs(maximum - (edges(i).CenterX + radius)) <= GEOM_BOUNDARY_TOLERANCE Then _
                modGeometryPrimitives.AddScalar tangentX, tangentCount, maximum
        ElseIf edges(i).X1 <> edges(i).X2 And edges(i).Y1 <> edges(i).Y2 Then
            oblique = True
        End If
    Next i
    modGeometryPrimitives.SortScalars cuts, count
End Sub

' Интегрирует каждый отрезок бетона внутри среза. Сглаживает только те концы полосы, где имеется касательная.
Private Sub AppendStrips(ByVal region As CConcreteRegion, ByRef cuts() As Double, ByVal count As Long, _
        ByRef tangentX() As Double, ByVal tangentCount As Long, ByVal order As Long)
    Dim externalRule As CCoupledGaussianRule, internalRule As CCoupledGaussianRule
    Set externalRule = GaussianRule(order): Set internalRule = GaussianRule(INNER_ORDER)
    Dim nodeX() As Double, nodeY() As Double, weightX() As Double, weightY() As Double
    externalRule.CopyUnitRule nodeX, weightX: internalRule.CopyUnitRule nodeY, weightY
    Dim i As Long, j As Long, k As Long, l As Long, intervals As Variant, transform As Long
    Dim a As Double, width As Double, angle As Double, x As Double, wx As Double, bottom As Double, height As Double
    For i = 1 To count - 1
        a = cuts(i): width = cuts(i + 1) - a
        If width > GEOM_BOUNDARY_TOLERANCE Then
            transform = EndpointTransform(a, cuts(i + 1), tangentX, tangentCount)
            For j = 1 To order
                MapAbscissa transform, nodeX(j), a, width, x, wx
                wx = wx * weightX(j)
                intervals = mQuery.LineIntervals(region, x, 0#, 0#, 1#)
                If Not IsEmpty(intervals) Then
                    For k = LBound(intervals, 1) To UBound(intervals, 1)
                        bottom = intervals(k, 1): height = intervals(k, 2) - bottom
                        For l = 1 To INNER_ORDER
                            AppendPoint x, bottom + height * nodeY(l), wx * height * weightY(l)
                        Next l
                    Next k
                End If
            Next j
        End If
    Next i
End Sub

' Выбирает замену переменной по наличию вертикальной касательной у одного или обоих концов.
Private Function EndpointTransform(ByVal a As Double, ByVal b As Double, _
        ByRef tangentX() As Double, ByVal tangentCount As Long) As Long
    Dim i As Long, nearLeft As Boolean, nearRight As Boolean
    For i = 1 To tangentCount
        If Abs(tangentX(i) - a) <= GEOM_BOUNDARY_TOLERANCE Then nearLeft = True
        If Abs(tangentX(i) - b) <= GEOM_BOUNDARY_TOLERANCE Then nearRight = True
    Next i
    If nearLeft Then EndpointTransform = 1
    If nearRight Then EndpointTransform = EndpointTransform + 2
End Function

' Возвращает координату и положительный якобиан. Квадратичная замена снимает один корневой конец, синусная — оба.
Private Sub MapAbscissa(ByVal transform As Long, ByVal t As Double, ByVal a As Double, ByVal width As Double, _
        ByRef x As Double, ByRef jacobian As Double)
    Select Case transform
        Case 1
            x = a + width * t * t: jacobian = 2# * width * t
        Case 2
            x = a + width * (1# - (1# - t) ^ 2): jacobian = 2# * width * (1# - t)
        Case 3
            Dim angle As Double: angle = GEOM_PI * (t - 0.5)
            x = a + width * (0.5 + 0.5 * Sin(angle)): jacobian = width * 0.5 * GEOM_PI * Cos(angle)
        Case Else
            x = a + width * t: jacobian = width
    End Select
End Sub

' Сверяет площадь и пять моментов в масштабе подобласти, без вычитания больших координат WCS.
Private Function MomentsAgree(ByVal region As CConcreteRegion, ByVal first As Long) As Boolean
    Dim exact As TGeometryProperties: mQuery.RegionProperties region, exact
    Dim bx As Double, by As Double, ax As Double, ay As Double, width As Double, height As Double
    mQuery.ProjectionBounds region, 1#, 0#, ax, bx
    mQuery.ProjectionBounds region, 0#, 1#, ay, by
    width = bx - ax: height = by - ay
    If width <= 0# Or height <= 0# Then GeometryError "Нулевой габарит бетонной части."
    Dim a As Double, x As Double, y As Double, w As Double, mx As Double, my As Double, i As Long
    Dim xx As Double, yy As Double, xy As Double, tolerance As Double
    For i = first To mCount
        x = (mPoints(1, i) - exact.CentroidX) / width: y = (mPoints(2, i) - exact.CentroidY) / height
        w = mPoints(3, i)
        a = a + w: mx = mx + w * x: my = my + w * y
        xx = xx + w * x * x: yy = yy + w * y * y: xy = xy + w * x * y
    Next i
    tolerance = MOMENT_TOLERANCE * exact.Area
    MomentsAgree = (Abs(a - exact.Area) <= tolerance And Abs(mx) <= tolerance And Abs(my) <= tolerance And _
        Abs(xx - exact.Iyc / width ^ 2) <= tolerance And Abs(yy - exact.Ixc / height ^ 2) <= tolerance And _
        Abs(xy - exact.Ixyc / (width * height)) <= tolerance)
End Function

' Увеличивает буфер геометрически, сохраняя порядок точек и положительность веса.
Private Sub AppendPoint(ByVal x As Double, ByVal y As Double, ByVal weight As Double)
    If weight <= 0# Or weight <> weight Then GeometryError "У силовой точки неположительный или неопределённый вес."
    If mCount = mRoom Then
        If mRoom = 0 Then
            mRoom = 64: ReDim mPoints(1 To 3, 1 To mRoom)
        Else
            mRoom = 2 * mRoom: ReDim Preserve mPoints(1 To 3, 1 To mRoom)
        End If
    End If
    mCount = mCount + 1
    mPoints(1, mCount) = x: mPoints(2, mCount) = y: mPoints(3, mCount) = weight
End Sub

' Повторно использует подготовленные узлы Гаусса независимо от геометрии и материала.
Private Function GaussianRule(ByVal order As Long) As CCoupledGaussianRule
    If mRules(order) Is Nothing Then
        Set mRules(order) = New CCoupledGaussianRule
        mRules(order).Initialize order
    End If
    Set GaussianRule = mRules(order)
End Function

' Возвращает определённую причину отказа подготовки вместо непроверенной квадратуры.
Private Sub GeometryError(ByVal message As String)
    Err.Raise vbObjectError + 4640, "CCoupledContourQuadrature", message
End Sub
