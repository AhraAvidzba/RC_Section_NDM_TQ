VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledQuadratureReducer"
Option Explicit

' Сокращает положительное правило на его же внутренних узлах с сохранением локальных моментов.
Private Const MINIMUM_MOMENTS As Long = 6
Private Const MAXIMUM_DEGREE As Long = 5
Private Const LEAF_TARGET As Long = 24
Private Const RANK_TOLERANCE As Double = 0.000000000001
Private Const WEIGHT_ROUNDOFF As Double = 0.00000000000001
Private Const MIRROR_TOLERANCE As Double = 0.0000000001
Private mBudget As CCoupledWallBudget

' Сокращает целые группы зеркальных узлов при наличии симметрии исходной квадратуры.
Friend Sub Reduce(ByRef points() As Double, ByRef count As Long, ByVal target As Long, ByVal spansX As Long, _
        ByVal spansY As Long, ByVal minX As Double, ByVal minY As Double, ByVal width As Double, ByVal height As Double, _
        Optional ByVal budget As CCoupledWallBudget = Nothing)
    If count <= target Then Exit Sub
    Set mBudget = budget
    If Not ReduceMirrored(points, count, target, spansX, spansY, minX, minY, width, height) Then _
        ReducePlan points, count, target, spansX, spansY, minX, minY, width, height
    Set mBudget = Nothing
End Sub

' Ключ служит только для поиска кандидата. Координаты и вес пары проверяются с полной точностью.
Private Function NodeKey(ByVal x As Double, ByVal y As Double) As String
    NodeKey = CStr(CLng(x * 100000000#)) & "|" & CStr(CLng(y * 100000000#))
End Function

' Сверяет отражение всех узлов относительно одной оси в нормированных координатах.
Private Function HasReflection(ByRef points() As Double, ByRef x() As Double, ByRef y() As Double, _
        ByVal lookup As Object, ByVal signX As Long, ByVal signY As Long) As Boolean
    Dim i As Long, j As Long, key As String
    For i = 1 To UBound(x)
        key = NodeKey(signX * x(i), signY * y(i))
        If Not lookup.Exists(key) Then Exit Function
        j = lookup(key)
        If Abs(x(j) - signX * x(i)) > MIRROR_TOLERANCE Or Abs(y(j) - signY * y(i)) > MIRROR_TOLERANCE Then Exit Function
        If Abs(points(3, j) - points(3, i)) > MIRROR_TOLERANCE * points(3, i) Then Exit Function
    Next i
    HasReflection = True
End Function

' Суммирует веса пары или четвёрки в её представителе. Узлы на оси учитываются один раз.
' При неоднозначном сопоставлении или нехватке узлов исходный массив остаётся доступен общему правилу.
Private Function ReduceMirrored(ByRef points() As Double, ByRef count As Long, ByVal target As Long, _
        ByVal spansX As Long, ByVal spansY As Long, ByVal minX As Double, ByVal minY As Double, _
        ByVal width As Double, ByVal height As Double) As Boolean
    Dim centerX As Double, centerY As Double, x() As Double, y() As Double, i As Long, key As String
    centerX = minX + width / 2#: centerY = minY + height / 2#
    ReDim x(1 To count), y(1 To count)
    Dim lookup As Object: Set lookup = CreateObject("Scripting.Dictionary")
    For i = 1 To count
        If i Mod 256 = 0 Then
            If Not mBudget Is Nothing Then mBudget.RequireAvailable
        End If
        x(i) = (points(1, i) - centerX) / width: y(i) = (points(2, i) - centerY) / height
        key = NodeKey(x(i), y(i))
        If lookup.Exists(key) Then Exit Function
        lookup.Add key, i
    Next i
    Dim mirrorX As Boolean, mirrorY As Boolean, copiesX As Long, copiesY As Long
    mirrorX = HasReflection(points, x, y, lookup, -1, 1)
    mirrorY = HasReflection(points, x, y, lookup, 1, -1)
    If Not mirrorX And Not mirrorY Then Exit Function
    copiesX = 1: copiesY = 1
    If mirrorX Then copiesX = 2
    If mirrorY Then copiesY = 2
    Dim goal As Long: goal = CLng(target / (copiesX * copiesY))
    If goal < MINIMUM_MOMENTS * ((spansX + copiesX - 1) \ copiesX) * ((spansY + copiesY - 1) \ copiesY) Then Exit Function

    Dim sector() As Double, owner() As Long, multiplicity() As Long, reducedWeight() As Double
    Dim group As Long, groups As Long, kept As Long, original As Long
    ReDim sector(1 To 3, 1 To count), owner(1 To count), multiplicity(1 To count), reducedWeight(1 To count)
    For i = 1 To count
        If mirrorX Then x(i) = Abs(x(i))
        If mirrorY Then y(i) = Abs(y(i))
        owner(i) = lookup(NodeKey(x(i), y(i)))
        multiplicity(owner(i)) = multiplicity(owner(i)) + 1
        reducedWeight(owner(i)) = reducedWeight(owner(i)) + points(3, i)
    Next i
    For i = 1 To count
        If owner(i) = i Then
            groups = groups + 1
            sector(1, groups) = points(1, i): sector(2, groups) = points(2, i)
            sector(3, groups) = reducedWeight(i)
            reducedWeight(i) = 0#
        End If
    Next i
    If groups <= goal Then
        ReduceMirrored = (count <= 1.2 * target) ' При округлении до целой группы все исходные точки уже подходят.
        Exit Function
    End If
    ReducePlan sector, groups, goal, spansX, spansY, minX, minY, width, height
    For group = 1 To groups
        key = NodeKey((sector(1, group) - centerX) / width, (sector(2, group) - centerY) / height)
        original = lookup(key)
        reducedWeight(original) = sector(3, group) / multiplicity(original)
        kept = kept + multiplicity(original)
    Next group
    If kept < 0.8 * target Or kept > 1.2 * target Then Exit Function
    For i = 1 To count
        points(3, i) = reducedWeight(owner(i))
    Next i
    CompactPlan points, count
    ReduceMirrored = True
End Function

' Разделяет исходные узлы по интервалам сплайнов. Перераспределение весов не пересекает границы интервалов.
Private Sub ReducePlan(ByRef points() As Double, ByRef count As Long, ByVal target As Long, ByVal spansX As Long, _
        ByVal spansY As Long, ByVal minX As Double, ByVal minY As Double, ByVal width As Double, ByVal height As Double)
    Dim blocks As Long: blocks = spansX * spansY
    Dim block() As Long, size() As Long, first() As Long, nextPoint() As Long, order() As Long, area() As Double
    ReDim block(1 To count), size(1 To blocks), first(1 To blocks + 1), nextPoint(1 To blocks)
    ReDim order(1 To count), area(1 To blocks + 1)
    Dim point As Long, cell As Long, ix As Long, iy As Long, minimum As Long, required As Long
    For point = 1 To count
        ix = GeomMax(0, GeomMin(spansX - 1, Int((points(1, point) - minX) * spansX / width)))
        iy = GeomMax(0, GeomMin(spansY - 1, Int((points(2, point) - minY) * spansY / height)))
        cell = iy * spansX + ix + 1: block(point) = cell
        size(cell) = size(cell) + 1: area(cell) = area(cell) + points(3, point)
    Next point
    first(1) = 1
    For cell = 1 To blocks
        first(cell + 1) = first(cell) + size(cell): nextPoint(cell) = first(cell)
        required = required + GeomMin(MINIMUM_MOMENTS, size(cell))
    Next cell
    For cell = blocks To 1 Step -1: area(cell) = area(cell) + area(cell + 1): Next cell
    If required > 1.2 * target Then Err.Raise vbObjectError + 4640, "CCoupledQuadratureReducer", _
        "Задано " & CStr(target) & " силовых точек. Для сохранения площади и моментов интервалов выбранного базиса требуется не менее " & CStr(required) & "."
    target = GeomMax(target, required)
    For point = 1 To count
        cell = block(point)
        order(nextPoint(cell)) = point: nextPoint(cell) = nextPoint(cell) + 1
    Next point

    Dim free As Long, available As Long, reserve As Long, lower As Long, extra As Long
    free = target - required: available = count - required
    For cell = 1 To blocks
        If size(cell) > 0 Then
            minimum = GeomMin(MINIMUM_MOMENTS, size(cell))
            reserve = size(cell) - minimum: available = available - reserve
            lower = GeomMax(0, free - available)
            extra = CLng(free * ((area(cell) - area(cell + 1)) / area(cell)))
            extra = GeomMax(lower, GeomMin(extra, GeomMin(reserve, free)))
            ReduceGroup points, order, first(cell), first(cell + 1) - 1, minimum + extra
            free = free - extra
        End If
    Next cell

    CompactPlan points, count
End Sub

' Сохраняет порядок исходных узлов с положительным весом.
Private Sub CompactPlan(ByRef points() As Double, ByRef count As Long)
    Dim kept As Long, point As Long
    For point = 1 To count
        If points(3, point) > 0# Then
            kept = kept + 1
            points(1, kept) = points(1, point): points(2, kept) = points(2, point): points(3, kept) = points(3, point)
        End If
    Next point
    count = kept
End Sub

' Делит группу вдоль длинной оси примерно пополам по площади, оставляя узлы по обе стороны.
Private Sub ReduceGroup(ByRef points() As Double, ByRef order() As Long, ByVal first As Long, ByVal last As Long, ByVal target As Long)
    If last - first + 1 <= target Then Exit Sub
    If Not mBudget Is Nothing Then mBudget.RequireAvailable
    Dim minX As Double, maxX As Double, minY As Double, maxY As Double, area As Double
    Dim i As Long, node As Long, axis As Long, split As Long, leftTarget As Long, leftArea As Double
    node = order(first)
    minX = points(1, node): maxX = minX: minY = points(2, node): maxY = minY
    For i = first To last
        node = order(i): area = area + points(3, node)
        minX = GeomMin(minX, points(1, node)): maxX = GeomMax(maxX, points(1, node))
        minY = GeomMin(minY, points(2, node)): maxY = GeomMax(maxY, points(2, node))
    Next i
    If target >= 2 * LEAF_TARGET Then
        axis = 1: If maxY - minY > maxX - minX Then axis = 2
        SortIndices points, order, first, last, axis
        leftTarget = target \ 2
        For split = first To last - 1
            leftArea = leftArea + points(3, order(split))
            If leftArea >= area * leftTarget / target Then Exit For
        Next split
        split = GeomMax(first + leftTarget - 1, GeomMin(split, last - (target - leftTarget)))
        ReduceGroup points, order, first, split, leftTarget
        ReduceGroup points, order, split + 1, last, target - leftTarget
    Else
        ReduceLeaf points, order, first, last, target, minX, minY, maxX - minX, maxY - minY
    End If
End Sub

Private Sub SortIndices(ByRef points() As Double, ByRef order() As Long, ByVal first As Long, ByVal last As Long, ByVal axis As Long)
    Dim i As Long, j As Long, swap As Long, pivot As Double
    i = first: j = last: pivot = points(axis, order(first + (last - first) \ 2))
    Do While i <= j
        Do While points(axis, order(i)) < pivot: i = i + 1: Loop
        Do While points(axis, order(j)) > pivot: j = j - 1: Loop
        If i <= j Then
            swap = order(i): order(i) = order(j): order(j) = swap
            i = i + 1: j = j - 1
        End If
    Loop
    If first < j Then SortIndices points, order, first, j, axis
    If i < last Then SortIndices points, order, i, last, axis
End Sub

' Поддерживает положительную комбинацию исходных узлов. После добавления нового узла
' движение в ядре матрицы моментов исключает хотя бы один вес и сохраняет интегралы.
Private Sub ReduceLeaf(ByRef points() As Double, ByRef order() As Long, ByVal first As Long, ByVal last As Long, _
        ByVal target As Long, ByVal minX As Double, ByVal minY As Double, ByVal width As Double, ByVal height As Double)
    Dim degree As Long, moments As Long, sampleSize As Long
    degree = 2
    Do While degree < MAXIMUM_DEGREE
        If (degree + 2) * (degree + 3) \ 2 > target Then Exit Do
        degree = degree + 1
    Loop
    moments = (degree + 1) * (degree + 2) \ 2: sampleSize = moments + 1
    Dim active() As Long, selected() As Long, phi() As Double, direction() As Double, orthogonal() As Double
    ReDim active(1 To target), selected(1 To sampleSize), phi(1 To sampleSize, 1 To moments)
    ReDim direction(1 To sampleSize), orthogonal(1 To sampleSize, 1 To moments)
    Dim i As Long, j As Long, nextNode As Long, used As Long, start As Long, at As Long, n As Long
    Dim positiveStep As Double, negativeStep As Double, weight As Double, t As Double, weightScale As Double
    For nextNode = first To last
        If nextNode Mod 64 = 0 Then
            If Not mBudget Is Nothing Then mBudget.RequireAvailable
        End If
        If used < target Then
            used = used + 1: active(used) = order(nextNode)
        Else
            For j = 1 To moments
                at = (start + j - 1) Mod used + 1
                selected(j) = active(at)
            Next j
            selected(sampleSize) = order(nextNode)
            PrepareMoments points, selected, phi, degree, minX, minY, width, height
            NullDirection phi, direction, orthogonal
            positiveStep = 1E+100: negativeStep = 1E+100
            For j = 1 To sampleSize
                weight = points(3, selected(j))
                If direction(j) > 0# Then positiveStep = GeomMin(positiveStep, weight / direction(j))
                If direction(j) < 0# Then negativeStep = GeomMin(negativeStep, -weight / direction(j))
            Next j
            t = -positiveStep: If negativeStep < positiveStep Then t = negativeStep
            For j = 1 To sampleSize
                i = selected(j): weightScale = points(3, i) + Abs(t * direction(j))
                weight = points(3, i) + t * direction(j)
                If weight < -WEIGHT_ROUNDOFF * weightScale Then Err.Raise vbObjectError + 4640, "CCoupledQuadratureReducer", _
                    "Не удалось сохранить положительные веса при сокращении числа силовых точек."
                If weight <= WEIGHT_ROUNDOFF * weightScale Then weight = 0#
                points(3, i) = weight
            Next j
            n = 0
            For j = 1 To used
                If points(3, active(j)) > 0# Then n = n + 1: active(n) = active(j)
            Next j
            i = selected(sampleSize)
            If points(3, i) > 0# Then n = n + 1: active(n) = i
            used = n: start = start + 1
        End If
    Next nextNode
End Sub

Private Sub PrepareMoments(ByRef points() As Double, ByRef selected() As Long, ByRef phi() As Double, _
        ByVal degree As Long, ByVal minX As Double, ByVal minY As Double, ByVal width As Double, ByVal height As Double)
    Dim i As Long, row As Long, ix As Long, iy As Long, point As Long, x As Double, y As Double
    Dim px(0 To MAXIMUM_DEGREE) As Double, py(0 To MAXIMUM_DEGREE) As Double
    px(0) = 1#: py(0) = 1#
    For i = 1 To UBound(selected)
        point = selected(i)
        x = 0#: If width > 0# Then x = 2# * (points(1, point) - minX) / width - 1#
        y = 0#: If height > 0# Then y = 2# * (points(2, point) - minY) / height - 1#
        For ix = 1 To degree: px(ix) = px(ix - 1) * x: py(ix) = py(ix - 1) * y: Next ix
        row = 0
        For iy = 0 To degree
            For ix = 0 To degree - iy
                row = row + 1: phi(i, row) = px(ix) * py(iy)
            Next ix
        Next iy
    Next i
End Sub

' Двукратная ортогонализация выделяет численный ранг. Проекция координатного вектора
' с наибольшей длиной в ортогональном дополнении даёт направление исключения веса.
Private Sub NullDirection(ByRef phi() As Double, ByRef direction() As Double, ByRef basis() As Double)
    Dim i As Long, j As Long, k As Long, pass As Long, rank As Long, count As Long, chosen As Long
    Dim dot As Double, norm As Double, best As Double, residual As Double
    count = UBound(direction)
    For j = 1 To UBound(phi, 2)
        For i = 1 To count: direction(i) = phi(i, j): Next i
        For pass = 1 To 2
            For k = 1 To rank
                dot = 0#
                For i = 1 To count: dot = dot + basis(i, k) * direction(i): Next i
                For i = 1 To count: direction(i) = direction(i) - dot * basis(i, k): Next i
            Next k
        Next pass
        norm = 0#
        For i = 1 To count: norm = norm + direction(i) ^ 2: Next i
        norm = Sqr(norm)
        If norm > RANK_TOLERANCE Then
            rank = rank + 1
            For i = 1 To count: basis(i, rank) = direction(i) / norm: Next i
        End If
    Next j
    For i = 1 To count
        norm = 1#
        For k = 1 To rank: norm = norm - basis(i, k) ^ 2: Next k
        If norm > best Then best = norm: chosen = i
    Next i
    If chosen = 0 Then Err.Raise vbObjectError + 4640, "CCoupledQuadratureReducer", "Нет направления сокращения квадратуры."
    For i = 1 To count
        dot = 0#
        For k = 1 To rank: dot = dot + basis(chosen, k) * basis(i, k): Next k
        direction(i) = -dot
    Next i
    direction(chosen) = direction(chosen) + 1#
    For j = 1 To UBound(phi, 2)
        residual = 0#
        For i = 1 To count: residual = residual + phi(i, j) * direction(i): Next i
        If Abs(residual) > 16# * RANK_TOLERANCE Then Err.Raise vbObjectError + 4640, "CCoupledQuadratureReducer", _
            "Не удалось сохранить геометрические моменты при сокращении числа силовых точек."
    Next j
End Sub
