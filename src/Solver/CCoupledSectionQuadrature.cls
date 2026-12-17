VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledSectionQuadrature"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Квадратура связанного расчёта и локальные операторы сплайнов
' ==========================================================================
' Использует общую бетонную область и точные площади пересечений ячеек.
' Одноточечная квадратура по частям ячеек уточняется независимо от базиса.
' Данные создаются один раз на ревизию сечения и используются только на чтение.

Private Const GAUSS_ORDER As Long = 5
Private mGaussianRules As Object
Private mSplineX As CCubicSplineBasis
Private mSplineY As CCubicSplineBasis
Private mRegion As CConcreteRegion
Private mLocalRegion As CConcreteRegion
Private mGeometry As CGeometryRegion
Private mFrame As CSectionNumericalFrame

' Подготавливает область и численное начало из геометрии без повторного чтения Excel.
' Достоверные дуги и отверстия сохраняются в общих геометрических классах.
Friend Sub Initialize(ByVal section As CSectionModel, ByVal spansX As Long, ByVal spansY As Long)
    If section Is Nothing Then GeometryError "Сформируйте сечение перед связанным расчётом."
    If section.concreteCount = 0 Then GeometryError "В сформированном сечении нет бетона."

    Dim query As New CSectionGeometryQuery
    query.Initialize section
    Dim region As CConcreteRegion
    Set region = query.ConcreteDomain
    Dim components As Collection
    Set components = query.ConnectedRegions(region)
    If components.count <> 1 Then
        GeometryError "Для передачи поперечных сил требуется одна связная бетонная область. Найдено частей: " & CStr(components.count) & "."
    End If

    Dim geometry As New CGeometryRegion, frame As New CSectionNumericalFrame
    frame.Initialize section
    Dim localRegion As CConcreteRegion: Set localRegion = frame.CenterRegion(region)
    geometry.Initialize localRegion
    Dim splineX As New CCubicSplineBasis, splineY As New CCubicSplineBasis
    splineX.Initialize geometry.minX, geometry.maxX, spansX
    splineY.Initialize geometry.minY, geometry.maxY, spansY

    Set mGeometry = geometry
    Set mRegion = region: Set mLocalRegion = localRegion
    Set mFrame = frame
    Set mSplineX = splineX
    Set mSplineY = splineY
End Sub

' Готовит передаваемый между материальными профилями план в координатах численного начала.
Friend Function CreateContourPlan(ByVal subdivisions As Long) As CCoupledContourQuadrature
    If mLocalRegion Is Nothing Then GeometryError "Подготовьте геометрию и интервалы сплайнов."
    Dim plan As New CCoupledContourQuadrature
    plan.Initialize mLocalRegion, mSplineX.count - 3, mSplineY.count - 3, subdivisions, checkCompression:=True
    Set CreateContourPlan = plan
End Function

' Сохраняет прежние узлы Гаусса для полного прямоугольника, когда их число близко к заданному.
' Для остальных контуров тип сечения не используется: план формируется по фактической бетонной области.
Friend Function CreateUserContourPlan(ByVal subdivisions As Long, ByVal target As Long, _
        ByVal budget As CCoupledWallBudget) As CCoupledContourQuadrature
    If mLocalRegion Is Nothing Then GeometryError "Подготовьте геометрию и интервалы сплайнов."
    Dim spansX As Long, spansY As Long, regularCount As Double
    spansX = mSplineX.count - 3: spansY = mSplineY.count - 3
    regularCount = CDbl(spansX) * spansY * (GAUSS_ORDER * subdivisions) ^ 2
    If regularCount >= 0.8 * target And regularCount <= 1.2 * target Then
        If IsAxisAlignedRectangle() Then Exit Function
    End If
    Dim plan As New CCoupledContourQuadrature
    plan.Initialize mLocalRegion, spansX, spansY, subdivisions, target:=target, budget:=budget
    Set CreateUserContourPlan = plan
End Function

Private Function IsAxisAlignedRectangle() As Boolean
    If mLocalRegion.LoopCount <> 1 Or mLocalRegion.SegmentCount <> 4 Then Exit Function
    Dim edges() As TRegionEdge, count As Long, i As Long
    mLocalRegion.CopyEdges edges, count
    For i = 1 To count
        If Abs(edges(i).Sweep) > 0# Or (edges(i).X1 <> edges(i).X2 And edges(i).Y1 <> edges(i).Y2) Then Exit Function
    Next i
    IsAxisAlignedRectangle = True
End Function

' Создаёт точные площади и центры квадратуры, затем раскрывает только 16
' ненулевых функций и их производные. x/y приведены к численному началу.
' Формирует квадратуру с локальным уточнением частей, чей центр тяжести оказался вне собственной бетонной области.
' Точные площади и первые моменты сохраняет общий контурный построитель; базис не меняется.
Friend Sub Prepare(ByVal pointsPerSpan As Long, ByRef x() As Double, ByRef y() As Double, _
        ByRef area() As Double, ByRef indices() As Long, ByRef values() As Double, _
        ByRef gradientX() As Double, ByRef gradientY() As Double, Optional ByVal useFullSpanGauss5 As Boolean = False, Optional ByVal includeBoundaryPoints As Boolean = False, _
        Optional ByVal integrationGuide As CCoupledIntegrationGuide = Nothing, Optional ByVal boundaryPointTarget As Long = 0, _
        Optional ByVal contourPlan As CCoupledContourQuadrature = Nothing)
    If mGeometry Is Nothing Then GeometryError "Бетонная область связанного расчёта не подготовлена."
    If pointsPerSpan < 4 Then GeometryError "Требуется не менее четырёх делений на интервал кубического базиса."
    If useFullSpanGauss5 And pointsPerSpan Mod GAUSS_ORDER <> 0 Then _
        GeometryError "Для составной квадратуры Гаусса5 задайте число делений на интервал, кратное пяти."
    If includeBoundaryPoints Then
        If boundaryPointTarget <> 0 And (boundaryPointTarget < 4 Or boundaryPointTarget > 100000) Then _
            GeometryError "Целевое число граничных точек должно быть от 4 до 100000; ноль задаёт шаг 1/64 интервала сплайна."
    End If
    Dim mesh As New CFiberMeshBuilder, stepX As Double, stepY As Double
    stepX = mGeometry.width / ((mSplineX.count - 3) * CDbl(pointsPerSpan))
    stepY = mGeometry.height / ((mSplineY.count - 3) * CDbl(pointsPerSpan))
    Dim prepared As New Collection, query As New CSectionGeometryQuery, piece As CConcreteRegion
    Dim i As Long, worldX As Double, worldY As Double, weight As Double, isGauss As Boolean
    If Not contourPlan Is Nothing Then
        If Not useFullSpanGauss5 Or Not integrationGuide Is Nothing Then _
            GeometryError "План точных срезов поддерживает фиксированное составное правило Гаусса."
        contourPlan.RequireCompatible mLocalRegion, mSplineX.count - 3, mSplineY.count - 3, pointsPerSpan \ GAUSS_ORDER
        Dim nodes() As Double
        contourPlan.CopyPoints nodes
        For i = 1 To contourPlan.Count
            prepared.Add Array(nodes(1, i), nodes(2, i), nodes(3, i))
        Next i
    ElseIf integrationGuide Is Nothing Then
        mesh.BuildMesh mGeometry, stepX, stepY, cellGeometry:="Contour"
        Dim gaussX() As Double, gaussY() As Double, gaussArea() As Double
        If useFullSpanGauss5 Then PrepareFullSpanGauss mesh, stepX, stepY, pointsPerSpan \ GAUSS_ORDER, gaussX, gaussY, gaussArea
        For i = 1 To mesh.fiberCount
            worldX = mesh.FiberX(i): worldY = mesh.FiberY(i): weight = mesh.fiberArea(i): isGauss = False
            If useFullSpanGauss5 Then
                If gaussArea(i) > 0# Then
                    worldX = gaussX(i): worldY = gaussY(i): weight = gaussArea(i): isGauss = True
                End If
            End If
            If isGauss Then
                If Not mGeometry.ContainsPoint(worldX, worldY) Then GeometryError "Узел Гаусса оказался вне бетонной области."
                prepared.Add Array(worldX, worldY, weight)
            Else
                Set piece = mesh.FiberGeometry(i)
                If query.ContainsPoint(piece, worldX, worldY) And mGeometry.ContainsPoint(worldX, worldY) Then
                    prepared.Add Array(worldX, worldY, weight)
                Else
                    AppendContourIntegrationPoints piece, stepX, stepY, 0, prepared ' Центр невыпуклой части может лежать внутри её выреза.
                End If
            End If
        Next i
    Else
        If Not useFullSpanGauss5 Then GeometryError "Направленное интегрирование требует правила Гаусса5."
        PrepareGuidedPoints pointsPerSpan \ GAUSS_ORDER, integrationGuide, prepared
    End If
    If includeBoundaryPoints Then AppendBoundaryMaterialPoints stepX, stepY, prepared, boundaryPointTarget
    Dim count As Long: count = prepared.count
    ReDim x(1 To count): ReDim y(1 To count): ReDim area(1 To count)
    ReDim indices(1 To 16, 1 To count): ReDim values(1 To 16, 1 To count)
    ReDim gradientX(1 To 16, 1 To count): ReDim gradientY(1 To 16, 1 To count)
    Dim k As Long, localIndex(1 To 16) As Long, record As Variant, totalArea As Double
    Dim shape(1 To 16) As Double, dx(1 To 16) As Double, dy(1 To 16) As Double
    For i = 1 To count
        record = prepared(i): x(i) = CDbl(record(0)): y(i) = CDbl(record(1)): area(i) = CDbl(record(2))
        totalArea = totalArea + area(i)
        EvaluateShape x(i), y(i), localIndex, shape, dx, dy
        For k = 1 To 16
            indices(k, i) = localIndex(k): values(k, i) = shape(k): gradientX(k, i) = dx(k): gradientY(k, i) = dy(k)
        Next k
    Next i
    If Abs(totalArea - mRegion.area) > 0.0000001 * mRegion.area Then _
        GeometryError "Суммарная площадь ячеек связанного расчёта не совпадает с площадью бетонной области. Проверьте контуры и разрешение квадратуры."
End Sub

' Делит только непригодную контурную часть через общий построитель, сохраняя отверстия и точные площади.
' Ограничение глубины исключает бесконечное уточнение геометрии у предела численной представимости.
Private Sub AppendContourIntegrationPoints(ByVal region As CConcreteRegion, ByVal stepX As Double, ByVal stepY As Double, _
        ByVal depth As Long, ByVal prepared As Collection)
    Dim query As New CSectionGeometryQuery, properties As TGeometryProperties
    query.RegionProperties region, properties
    If query.ContainsPoint(region, properties.centroidX, properties.centroidY) And _
            mGeometry.ContainsPoint(properties.centroidX, properties.centroidY) Then
        prepared.Add Array(properties.centroidX, properties.centroidY, properties.area)
        Exit Sub
    End If
    If depth >= 12 Or stepX <= GEOM_TOLERANCE * 4# Or stepY <= GEOM_TOLERANCE * 4# Then _
        GeometryError "Не удалось разместить узлы квадратуры внутри контурной части бетона. Проверьте малые детали и точность геометрии."
    Dim geometry As New CGeometryRegion, mesh As New CFiberMeshBuilder, child As CConcreteRegion, i As Long
    geometry.Initialize region
    mesh.BuildMesh geometry, stepX / 2#, stepY / 2#, cellGeometry:="Contour"
    If mesh.fiberCount = 0 Then GeometryError "При уточнении контурной части потеряна бетонная область."
    For i = 1 To mesh.fiberCount
        Set child = mesh.FiberGeometry(i)
        AppendContourIntegrationPoints child, stepX / 2#, stepY / 2#, depth + 1, prepared
    Next i
End Sub


' Заменяет квадратуру каждого полного интеграционного подынтервала после проверки исходных ячеек и новых узлов.
' Пересечение любой границы, включая отверстие, сохраняет фактические контурные ячейки.
Private Sub PrepareFullSpanGauss(ByVal mesh As CFiberMeshBuilder, ByVal stepX As Double, ByVal stepY As Double, ByVal subdivisions As Long, _
        ByRef gx() As Double, ByRef gy() As Double, ByRef weight() As Double)
    Const GRID_MATCH As Double = 0.0000001
    Const AREA_MATCH As Double = 0.00000001
    Dim spansX As Long, spansY As Long, ix As Long, iy As Long, minX As Double, minY As Double
    Dim intervalX As Double, intervalY As Double, startX As Double, startY As Double
    spansX = (mSplineX.count - 3) * subdivisions: spansY = (mSplineY.count - 3) * subdivisions
    minX = mGeometry.minX: minY = mGeometry.minY
    intervalX = mGeometry.width / spansX: intervalY = mGeometry.height / spansY
    Dim fullSpan() As Boolean, sourcePoint() As Long
    ReDim fullSpan(1 To spansX, 1 To spansY)
    ReDim sourcePoint(1 To GAUSS_ORDER, 1 To GAUSS_ORDER, 1 To spansX, 1 To spansY)
    Dim slotX As Long, slotY As Long, count As Long
    For iy = 1 To spansY
        startY = minY + (iy - 1) * intervalY
        For ix = 1 To spansX
            startX = minX + (ix - 1) * intervalX
            If Not mGeometry.MeshBoundaryCrossesCell(startX, startY, startX + intervalX, startY + intervalY) Then
                fullSpan(ix, iy) = mGeometry.ContainsPoint(startX + 0.5 * intervalX, startY + 0.5 * intervalY)
            End If
        Next ix
    Next iy

    Dim i As Long, gridX As Double, gridY As Double, cellX As Long, cellY As Long, cellArea As Double
    count = mesh.fiberCount: cellArea = stepX * stepY
    ReDim gx(1 To count): ReDim gy(1 To count): ReDim weight(1 To count)
    For i = 1 To count
        gridX = (mesh.FiberX(i) - minX) / stepX: gridY = (mesh.FiberY(i) - minY) / stepY
        cellX = CLng(Fix(gridX)): cellY = CLng(Fix(gridY))
        If cellX >= 0 And cellX < GAUSS_ORDER * spansX And cellY >= 0 And cellY < GAUSS_ORDER * spansY Then
            ix = 1 + cellX \ GAUSS_ORDER: iy = 1 + cellY \ GAUSS_ORDER
            If fullSpan(ix, iy) Then
                slotX = 1 + cellX Mod GAUSS_ORDER: slotY = 1 + cellY Mod GAUSS_ORDER
                If Abs(gridX - cellX - 0.5) > GRID_MATCH Or Abs(gridY - cellY - 0.5) > GRID_MATCH Or _
                        Abs(mesh.fiberArea(i) / cellArea - 1#) > AREA_MATCH Or sourcePoint(slotX, slotY, ix, iy) <> 0 Then
                    fullSpan(ix, iy) = False
                Else
                    sourcePoint(slotX, slotY, ix, iy) = i
                End If
            End If
        End If
    Next i

    Dim node(1 To GAUSS_ORDER) As Double, gaussWeight(1 To GAUSS_ORDER) As Double
    Dim spanX(1 To GAUSS_ORDER) As Double, spanY(1 To GAUSS_ORDER) As Double, intervalArea As Double
    GaussUnitRule node, gaussWeight
    intervalArea = intervalX * intervalY
    For iy = 1 To spansY
        startY = minY + (iy - 1) * intervalY
        For slotY = 1 To GAUSS_ORDER: spanY(slotY) = startY + node(slotY) * intervalY: Next slotY
        For ix = 1 To spansX
            If fullSpan(ix, iy) Then
                startX = minX + (ix - 1) * intervalX
                For slotX = 1 To GAUSS_ORDER: spanX(slotX) = startX + node(slotX) * intervalX: Next slotX
                For slotY = 1 To GAUSS_ORDER
                    For slotX = 1 To GAUSS_ORDER
                        If sourcePoint(slotX, slotY, ix, iy) = 0 Or _
                                Not mGeometry.ContainsPoint(spanX(slotX), spanY(slotY)) Then fullSpan(ix, iy) = False
                    Next slotX
                Next slotY
                If fullSpan(ix, iy) Then
                    For slotY = 1 To GAUSS_ORDER
                        For slotX = 1 To GAUSS_ORDER
                            i = sourcePoint(slotX, slotY, ix, iy)
                            gx(i) = spanX(slotX): gy(i) = spanY(slotY)
                            weight(i) = intervalArea * gaussWeight(slotX) * gaussWeight(slotY)
                        Next slotX
                    Next slotY
                End If
            End If
        Next ix
    Next iy
End Sub

' Строит пять узлов и весов на единичном интервале по точной формуле Гаусса–Лежандра.
Private Sub GaussUnitRule(ByRef node() As Double, ByRef weight() As Double)
    Dim rule As CCoupledGaussianRule: Set rule = GaussianRule(5)
    Dim i As Long
    For i = 1 To 5
        node(i) = rule.UnitNode(i): weight(i) = rule.UnitWeight(i)
    Next i
End Sub

' Вычисляет локальный тензорный базис в координатах численного начала.
' Индексы нумеруют функции по X, затем по Y; градиенты даны в 1/мм.
Friend Sub EvaluateShape(ByVal x As Double, ByVal y As Double, ByRef indices() As Long, _
        ByRef value() As Double, ByRef derivativeX() As Double, ByRef derivativeY() As Double)
    Dim shapeX(1 To 4) As Double, shapeY(1 To 4) As Double
    Dim dx(1 To 4) As Double, dy(1 To 4) As Double
    Dim firstX As Long, firstY As Long
    mSplineX.Evaluate x, firstX, shapeX, dx
    mSplineY.Evaluate y, firstY, shapeY, dy

    Dim ix As Long, iy As Long, i As Long, rowOffset As Long, countX As Long
    countX = mSplineX.count
    For iy = 1 To 4
        rowOffset = (firstY + iy - 2) * countX + firstX - 1
        For ix = 1 To 4
            i = i + 1
            indices(i) = rowOffset + ix
            value(i) = shapeX(ix) * shapeY(iy)
            derivativeX(i) = dx(ix) * shapeY(iy)
            derivativeY(i) = shapeX(ix) * dy(iy)
        Next ix
    Next iy
End Sub

' Возвращает коэффициенты x/L и y/L в полном базисе численного начала.
' Порядок функций совпадает с EvaluateShape до исключения неактивных опор.
Friend Sub CopyCoordinateCoefficients(ByRef alongX() As Double, ByRef alongY() As Double)
    ReDim alongX(1 To BasisCount), alongY(1 To BasisCount)
    Dim ix As Long, iy As Long, index As Long
    Dim lengthScale As Double, ordinate As Double, abscissae() As Double
    lengthScale = mFrame.lengthScale
    ReDim abscissae(1 To mSplineX.count)
    For ix = 1 To mSplineX.count
        abscissae(ix) = mSplineX.CoordinateCoefficient(ix) / lengthScale
    Next ix
    For iy = 1 To mSplineY.count
        ordinate = mSplineY.CoordinateCoefficient(iy) / lengthScale
        For ix = 1 To mSplineX.count
            index = index + 1
            alongX(index) = abscissae(ix)
            alongY(index) = ordinate
        Next ix
    Next iy
End Sub

' Выражает девять тензорных квадратичных полиномов в полном кубическом
' базисе. Геометрическое исключение неактивных опор выполняет потребитель.
Friend Sub CopyQuadraticCoefficients(ByRef coefficients() As Double)
    ReDim coefficients(1 To 9, 1 To BasisCount)
    Dim ix As Long, iy As Long, a As Long, b As Long, index As Long
    Dim alongX() As Double, alongY() As Double
    For iy = 1 To mSplineY.count
        mSplineY.QuadraticCoefficients iy, alongY
        For ix = 1 To mSplineX.count
            index = index + 1: mSplineX.QuadraticCoefficients ix, alongX
            For b = 1 To 3
                For a = 1 To 3
                    coefficients(3 * (b - 1) + a, index) = alongX(a) * alongY(b)
                Next a
            Next b
        Next ix
    Next iy
End Sub

' Возвращает отсортированные параметры деления аналитического сегмента
' линиями внутренних узлов обеих осей квадратуры.
Friend Sub PathCuts(ByRef edge As TRegionEdge, ByRef cuts() As Double, ByRef count As Long)
    Dim localEdge As TRegionEdge: LSet localEdge = edge
    mFrame.CenterEdge localEdge
    Erase cuts: count = 0
    modGeometryPrimitives.AddScalar cuts, count, 0#
    modGeometryPrimitives.AddScalar cuts, count, 1#
    Dim i As Long, spans As Long, minimum As Double, stepValue As Double
    spans = mSplineX.count - 3
    minimum = mGeometry.minX: stepValue = mGeometry.width / spans
    For i = 1 To spans - 1
        modGeometryPrimitives.HalfPlaneCuts localEdge, 1#, 0#, minimum + stepValue * i, cuts, count
    Next i
    spans = mSplineY.count - 3
    minimum = mGeometry.minY: stepValue = mGeometry.height / spans
    For i = 1 To spans - 1
        modGeometryPrimitives.HalfPlaneCuts localEdge, 0#, 1#, minimum + stepValue * i, cuts, count
    Next i
    modGeometryPrimitives.SortScalars cuts, count
End Sub

' Возвращает число функций до исключения неактивной опоры вне бетона.
Friend Property Get BasisCount() As Long
    BasisCount = mSplineX.count * mSplineY.count
End Property

' Возвращает численную систему координат исходной модели сечения.
Friend Property Get frame() As CSectionNumericalFrame
    Set frame = mFrame
End Property

' Даёт независимую копию бетонной области для проверки ветвей арматуры.
Friend Property Get region() As CConcreteRegion
    Set region = mRegion.clone
End Property

' Сообщает о входной геометрии, по которой нельзя сформировать квадратуру.
Private Sub GeometryError(ByVal message As String)
    Err.Raise vbObjectError + 1774, "CCoupledSectionQuadrature", message
End Sub





' Добавляет материальные точки всех контуров без веса в силовых интегралах.
' Положительная цель задаёт шаг по суммарному периметру; ноль задаёт шаг не крупнее 1/64 интервала сплайна.
Private Sub AppendBoundaryMaterialPoints(ByVal stepX As Double, ByVal stepY As Double, ByVal prepared As Collection, _
        Optional ByVal boundaryPointTarget As Long = 0)
    Dim edges() As TRegionEdge, edgeCount As Long, i As Long, j As Long, divisions As Long
    Dim spacing As Double, length As Double, x As Double, y As Double, parameter As Double, perimeter As Double
    Dim cuts() As Double, cutCount As Long, radius As Double, angle As Double
    mLocalRegion.CopyEdges edges, edgeCount
    If boundaryPointTarget > 0 Then
        For i = 1 To edgeCount: perimeter = perimeter + modGeometryPrimitives.EdgeLength(edges(i)): Next i
        spacing = perimeter / CDbl(boundaryPointTarget) ' Одно значение относится ко всем наружным контурам и отверстиям.
    Else
        Dim spanSpacingX As Double, spanSpacingY As Double
        spanSpacingX = mGeometry.width / (mSplineX.count - 3) / 64#
        spanSpacingY = mGeometry.height / (mSplineY.count - 3) / 64#
        spacing = GeomMin(GeomMin(stepX, stepY), GeomMin(spanSpacingX, spanSpacingY))
    End If
    If spacing <= 0# Or edgeCount = 0 Then GeometryError "Не удалось подготовить материальные точки бетонной границы."
    For i = 1 To edgeCount
        length = modGeometryPrimitives.EdgeLength(edges(i))
        If length / spacing > 2147483646# Then GeometryError "Слишком мелкий шаг контрольных точек бетонной границы."
        divisions = CLng(-Int(-length / spacing))
        If divisions < 1 Then divisions = 1 ' Начало каждой геометрической грани сохраняется при любой цели.
        Erase cuts: cutCount = 0
        For j = 0 To divisions - 1
            modGeometryPrimitives.AddScalar cuts, cutCount, CDbl(j) / divisions
        Next j
        If Abs(edges(i).sweep) > 0# Then
            radius = Sqr((edges(i).x1 - edges(i).centerX) ^ 2 + (edges(i).y1 - edges(i).centerY) ^ 2)
            For j = 0 To 3
                angle = CDbl(j) * GEOM_PI / 2#
                x = edges(i).centerX + radius * Cos(angle): y = edges(i).centerY + radius * Sin(angle)
                If modGeometryPrimitives.PointParameter(edges(i), x, y, parameter) Then
                    If parameter < 1# Then modGeometryPrimitives.AddScalar cuts, cutCount, parameter
                End If
            Next j
        End If
        modGeometryPrimitives.SortScalars cuts, cutCount
        For j = 1 To cutCount
            modGeometryPrimitives.EdgePoint edges(i), cuts(j), x, y
            prepared.Add Array(x, y, 0#) ' Округление делений и обязательные точки могут увеличить фактическое число относительно цели.
        Next j
    Next i
End Sub






' Размещает квадратуру внутри каждого полиномиального интервала базиса.
' Разбиение подсказкой не меняет функции сплайнов, численное начало или бетонную область.
Private Sub PrepareGuidedPoints(ByVal subdivisions As Long, ByVal guide As CCoupledIntegrationGuide, ByVal prepared As Collection)
    If Not guide.IsReady Then GeometryError "Поле направленного интегрирования не подготовлено."
    If guide.HasPartition Then
        PreparePartitionPoints subdivisions, guide, prepared
        Exit Sub
    End If
    Dim ix As Long, iy As Long, spansX As Long, spansY As Long, width As Double, height As Double
    spansX = mSplineX.count - 3: spansY = mSplineY.count - 3
    width = mGeometry.width / spansX: height = mGeometry.height / spansY
    Dim minX As Double, minY As Double
    For iy = 1 To spansY
        minY = mGeometry.minY + (iy - 1) * height
        For ix = 1 To spansX
            minX = mGeometry.minX + (ix - 1) * width
            AppendGuidedCell minX, minY, minX + width, minY + height, 0, subdivisions, guide, prepared
        Next ix
    Next iy
End Sub

' Разбивает только смешанный по знаку поля участок, затем применяет заданное уточнение к каждой полученной части.
Private Sub AppendGuidedCell(ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, ByVal maxY As Double, _
        ByVal depth As Long, ByVal subdivisions As Long, ByVal guide As CCoupledIntegrationGuide, ByVal prepared As Collection, _
        Optional ByVal orderX As Long = 5, Optional ByVal orderY As Long = 5)
    Dim splitX As Boolean, cut As Double
    If guide.TrySplitCell(minX + mFrame.OriginX, minY + mFrame.OriginY, maxX + mFrame.OriginX, maxY + mFrame.OriginY, depth, splitX, cut) Then
        If splitX Then cut = cut - mFrame.OriginX Else cut = cut - mFrame.OriginY
        If splitX Then
            AppendGuidedCell minX, minY, cut, maxY, depth + 1, subdivisions, guide, prepared, orderX, orderY
            AppendGuidedCell cut, minY, maxX, maxY, depth + 1, subdivisions, guide, prepared, orderX, orderY
        Else
            AppendGuidedCell minX, minY, maxX, cut, depth + 1, subdivisions, guide, prepared, orderX, orderY
            AppendGuidedCell minX, cut, maxX, maxY, depth + 1, subdivisions, guide, prepared, orderX, orderY
        End If
        Exit Sub
    End If
    Dim ix As Long, iy As Long, width As Double, height As Double, startX As Double, startY As Double
    width = (maxX - minX) / subdivisions: height = (maxY - minY) / subdivisions
    For iy = 1 To subdivisions
        startY = minY + (iy - 1) * height
        For ix = 1 To subdivisions
            startX = minX + (ix - 1) * width
            AppendIntegrationCell startX, startY, startX + width, startY + height, prepared, orderX, orderY
        Next ix
    Next iy
End Sub

' Полный участок получает25 точекGauss5. Пересечение с наружной границей или отверстием
' обрабатывает общий ClipCell; каждая связная контурная часть сохраняет точную площадь.
Private Sub AppendIntegrationCell(ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, ByVal maxY As Double, _
        ByVal prepared As Collection, ByVal orderX As Long, ByVal orderY As Long)
    Dim width As Double, height As Double: width = maxX - minX: height = maxY - minY
    If Not mGeometry.MeshBoundaryCrossesCell(minX, minY, maxX, maxY) Then
        If Not mGeometry.ContainsPoint(minX + 0.5 * width, minY + 0.5 * height) Then Exit Sub
        Dim nodeX() As Double, nodeY() As Double, weightX() As Double, weightY() As Double, ix As Long, iy As Long
        Dim ruleX As CCoupledGaussianRule, ruleY As CCoupledGaussianRule
        Set ruleX = GaussianRule(orderX): Set ruleY = GaussianRule(orderY)
        ruleX.CopyUnitRule nodeX, weightX: ruleY.CopyUnitRule nodeY, weightY
        For iy = 1 To orderY
            For ix = 1 To orderX
                prepared.Add Array(minX + nodeX(ix) * width, minY + nodeY(iy) * height, width * height * weightX(ix) * weightY(iy))
            Next ix
        Next iy
        Exit Sub
    End If
    Dim pieces As Collection, piece As CConcreteRegion
    Set pieces = mGeometry.ClipCell(minX, minY, maxX, maxY)
    Dim localGeometry As CGeometryRegion, mesh As CFiberMeshBuilder, child As CConcreteRegion, i As Long
    For Each piece In pieces
        Set localGeometry = New CGeometryRegion: localGeometry.Initialize piece
        Set mesh = New CFiberMeshBuilder
        mesh.BuildMesh localGeometry, width / orderX, height / orderY, cellGeometry:="Contour"
        For i = 1 To mesh.fiberCount
            Set child = mesh.FiberGeometry(i)
            AppendContourIntegrationPoints child, width / orderX, height / orderY, 0, prepared
        Next i
    Next piece
End Sub



' Пересекает заданные прямоугольники с интервалами базиса, чтобы не интегрировать одним правилом через узел сплайна.
Private Sub PreparePartitionPoints(ByVal subdivisions As Long, ByVal guide As CCoupledIntegrationGuide, ByVal prepared As Collection)
    guide.ValidateRegionBounds mFrame.OriginX + mGeometry.minX, mFrame.OriginY + mGeometry.minY, _
            mFrame.OriginX + mGeometry.maxX, mFrame.OriginY + mGeometry.maxY
    Dim bounds() As Double: guide.CopyPartition bounds
    Dim orderX As Long, orderY As Long
    Dim ix As Long, iy As Long, i As Long, spansX As Long, spansY As Long, width As Double, height As Double
    spansX = mSplineX.count - 3: spansY = mSplineY.count - 3
    width = mGeometry.width / spansX: height = mGeometry.height / spansY
    Dim startX As Double, startY As Double, minX As Double, minY As Double, maxX As Double, maxY As Double
    For i = 1 To UBound(bounds, 1)
        bounds(i, 1) = bounds(i, 1) - mFrame.OriginX: bounds(i, 3) = bounds(i, 3) - mFrame.OriginX
        bounds(i, 2) = bounds(i, 2) - mFrame.OriginY: bounds(i, 4) = bounds(i, 4) - mFrame.OriginY
    Next i
    For iy = 1 To spansY
        startY = mGeometry.minY + (iy - 1) * height
        For ix = 1 To spansX
            startX = mGeometry.minX + (ix - 1) * width
            For i = 1 To UBound(bounds, 1)
                minX = GeomMax(startX, bounds(i, 1)): minY = GeomMax(startY, bounds(i, 2))
                maxX = GeomMin(startX + width, bounds(i, 3)): maxY = GeomMin(startY + height, bounds(i, 4))
                If maxX - minX > GEOM_TOLERANCE And maxY - minY > GEOM_TOLERANCE Then
                    guide.PartitionOrders i, orderX, orderY
                    AppendGuidedCell minX, minY, maxX, maxY, 0, subdivisions, guide, prepared, orderX, orderY
                End If
            Next i
        Next ix
    Next iy
End Sub




' Готовит правило один раз на выбранный целый порядок; его неизменяемые узлы не зависят от материалов и истории.
Private Function GaussianRule(ByVal order As Long) As CCoupledGaussianRule
    If mGaussianRules Is Nothing Then Set mGaussianRules = CreateObject("Scripting.Dictionary")
    Dim key As String: key = CStr(order)
    If Not mGaussianRules.Exists(key) Then
        Dim prepared As New CCoupledGaussianRule: prepared.Initialize order
        mGaussianRules.Add key, prepared
    End If
    Set GaussianRule = mGaussianRules(key)
End Function



' Возвращает исходные прямоугольники интервалов сплайнов в WCS; их объединение покрывает габарит фактического бетона.
' Полностью пустые прямоугольники допустимы: геометрия исключается при подготовке контрольных точек.
Friend Sub CopyIntegrationCells(ByRef bounds() As Double)
    If mGeometry Is Nothing Then GeometryError "Подготовьте геометрию контрольной квадратуры."
    Dim spansX As Long, spansY As Long, ix As Long, iy As Long, index As Long
    Dim width As Double, height As Double
    spansX = mSplineX.count - 3: spansY = mSplineY.count - 3
    width = mGeometry.width / spansX: height = mGeometry.height / spansY
    ReDim bounds(1 To spansX * spansY, 1 To 4)
    For iy = 1 To spansY
        For ix = 1 To spansX
            index = index + 1
            bounds(index, 1) = mFrame.OriginX + mGeometry.minX + (ix - 1) * width
            bounds(index, 2) = mFrame.OriginY + mGeometry.minY + (iy - 1) * height
            bounds(index, 3) = mFrame.OriginX + mGeometry.minX + ix * width
            bounds(index, 4) = mFrame.OriginY + mGeometry.minY + iy * height
        Next ix
    Next iy
End Sub

' Готовит точки одного участка тем же контурным построителем и правилом, что используется при окончательной сборке.
' Разделение по интервалам базиса обязательно; полностью пустая область возвращает ноль точек без вымышленного бетона.
Friend Sub PrepareIntegrationCell(ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, ByVal maxY As Double, _
        ByVal orderX As Long, ByVal orderY As Long, ByRef coordinates() As Double, ByRef pointCount As Long)
    If mGeometry Is Nothing Then GeometryError "Подготовьте геометрию контрольной квадратуры."
    Erase coordinates: pointCount = 0
    RequireFiniteCellBound minX: RequireFiniteCellBound minY: RequireFiniteCellBound maxX: RequireFiniteCellBound maxY
    minX = minX - mFrame.OriginX: maxX = maxX - mFrame.OriginX
    minY = minY - mFrame.OriginY: maxY = maxY - mFrame.OriginY
    If maxX - minX <= GEOM_TOLERANCE Or maxY - minY <= GEOM_TOLERANCE Then GeometryError "Контрольный участок имеет неположительный размер."
    If minX < mGeometry.minX - GEOM_TOLERANCE Or minY < mGeometry.minY - GEOM_TOLERANCE Or _
            maxX > mGeometry.minX + mGeometry.width + GEOM_TOLERANCE Or maxY > mGeometry.minY + mGeometry.height + GEOM_TOLERANCE Then _
        GeometryError "Контрольный участок выходит за габарит бетонной области."
    If orderX < 1 Or orderX > 15 Or orderY < 1 Or orderY > 15 Then GeometryError "Контрольный порядок Гаусса должен находиться от 1 до 15."
    Dim spansX As Long, spansY As Long, ix As Long, iy As Long, width As Double, height As Double
    spansX = mSplineX.count - 3: spansY = mSplineY.count - 3
    width = mGeometry.width / spansX: height = mGeometry.height / spansY
    Dim prepared As New Collection, startX As Double, startY As Double, ax As Double, ay As Double, bx As Double, by As Double
    For iy = 1 To spansY
        startY = mGeometry.minY + (iy - 1) * height
        For ix = 1 To spansX
            startX = mGeometry.minX + (ix - 1) * width
            ax = GeomMax(startX, minX): ay = GeomMax(startY, minY)
            bx = GeomMin(startX + width, maxX): by = GeomMin(startY + height, maxY)
            If bx - ax > GEOM_TOLERANCE And by - ay > GEOM_TOLERANCE Then _
                AppendIntegrationCell ax, ay, bx, by, prepared, orderX, orderY
        Next ix
    Next iy
    pointCount = prepared.count
    If pointCount = 0 Then Exit Sub
    ReDim coordinates(1 To pointCount, 1 To 3)
    Dim index As Long, item As Variant
    For index = 1 To pointCount
        item = prepared(index)
        coordinates(index, 1) = mFrame.OriginX + CDbl(item(0)): coordinates(index, 2) = mFrame.OriginY + CDbl(item(1)): coordinates(index, 3) = CDbl(item(2))
    Next index
End Sub

' Отсекает неопределённые границы до пересечения с геометрией и вычисления базиса.
Private Sub RequireFiniteCellBound(ByVal value As Double)
    Dim zero As Double
    If value <> value Then GeometryError "Граница контрольной квадратуры содержит неопределённое число."
    zero = value - value
    If zero <> 0# Then GeometryError "Граница контрольной квадратуры содержит неконечное число."
End Sub






