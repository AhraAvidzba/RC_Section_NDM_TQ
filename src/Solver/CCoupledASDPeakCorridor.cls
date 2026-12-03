VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDPeakCorridor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Сопоставляет две ломаные равновесий с сохранением направления и расстояния в тензорной метрике.
' До вызова проверяются общая история материала, скобки и расстояние между вершинами.
Private Type TReachableInterval
    valid As Boolean
    low As Double
    high As Double
End Type

Private Const PARAMETER_ROUNDOFF As Double = 0.000000000000007105427357601

' Находит монотонный проход по согласованным участкам до положительного продвижения после обеих вершин.
Friend Function Matches(ByVal solver As CCoupledNewtonSolver, ByVal coarse As Collection, ByVal fine As Collection, _
        ByVal anchor As Long, ByVal coarsePeak As Long, ByVal finePeak As Long, ByVal epsilon As Double) As Boolean
    If anchor < 1 Or coarsePeak <= anchor Or finePeak <= anchor Then Exit Function
    If coarsePeak >= coarse.Count Or finePeak >= fine.Count Or epsilon < 0# Then Exit Function
    Dim coarseDirection() As Variant, fineDirection() As Variant, ds() As Double, dt() As Double
    If Not PrepareSegments(solver, coarse, anchor, coarsePeak, epsilon, coarseDirection, ds) Then Exit Function
    If Not PrepareSegments(solver, fine, anchor, finePeak, epsilon, fineDirection, dt) Then Exit Function
    Dim right() As TReachableInterval, top() As TReachableInterval, reached() As Boolean
    ReDim right(anchor - 1 To coarsePeak, anchor To finePeak)
    ReDim top(anchor To coarsePeak, anchor - 1 To finePeak)
    ReDim reached(anchor To coarsePeak + 1, anchor To finePeak + 1)
    reached(anchor, anchor) = True
    Dim i As Long, j As Long, a() As Double, b() As Double, c() As Double, d() As Double
    Dim u() As Double, v() As Double, gap As Double, width As Double, vertex As Boolean
    Dim fromLeft As TReachableInterval, fromBottom As TReachableInterval, admissible As TReachableInterval
    For i = anchor To coarsePeak
        If solver.WallTimeExpired Then Exit Function
        a = coarse(i): b = coarse(i + 1): u = coarseDirection(i)
        For j = anchor To finePeak
            vertex = reached(i, j)
            If vertex Or right(i - 1, j).valid Or top(i, j - 1).valid Then
                width = 0.5 * GeomMin(ds(i), dt(j)) - epsilon
                If width > 0# Then
                    v = fineDirection(j): gap = solver.SpatialFieldDistance(u, v)
                    If 1# - 0.5 * gap * gap > epsilon / width Then
                        c = fine(j): d = fine(j + 1)
                        EdgeInterval solver, a, c, d, dt(j), width, admissible
                        EnterInterval admissible, right(i - 1, j), vertex, fromLeft
                        EdgeInterval solver, c, a, b, ds(i), width, admissible
                        EnterInterval admissible, top(i, j - 1), vertex, fromBottom
                        If fromLeft.valid Or fromBottom.valid Then
                            EdgeInterval solver, b, c, d, dt(j), width, right(i, j)
                            If Not fromBottom.valid Then ClipFrom right(i, j), fromLeft.low
                            EdgeInterval solver, d, a, b, ds(i), width, top(i, j)
                            If Not fromLeft.valid Then ClipFrom top(i, j), fromBottom.low
                            If right(i, j).valid Then
                                If right(i, j).low <= PARAMETER_ROUNDOFF Then reached(i + 1, j) = True
                                If right(i, j).high >= 1# - PARAMETER_ROUNDOFF Then reached(i + 1, j + 1) = True
                            End If
                            If top(i, j).valid Then
                                If top(i, j).low <= PARAMETER_ROUNDOFF Then reached(i, j + 1) = True
                                If top(i, j).high >= 1# - PARAMETER_ROUNDOFF Then reached(i + 1, j + 1) = True
                            End If
                        End If
                    End If
                End If
            End If
        Next j
    Next i
    Matches = (right(coarsePeak, finePeak).valid And right(coarsePeak, finePeak).high > PARAMETER_ROUNDOFF) Or _
        (top(coarsePeak, finePeak).valid And top(coarsePeak, finePeak).high > PARAMETER_ROUNDOFF)
End Function

' Подготавливает единичные тензорные направления для каждого отрезка физического поля.
Private Function PrepareSegments(ByVal solver As CCoupledNewtonSolver, ByVal fields As Collection, _
        ByVal anchor As Long, ByVal peak As Long, ByVal epsilon As Double, _
        ByRef directions() As Variant, ByRef lengths() As Double) As Boolean
    ReDim directions(anchor To peak), lengths(anchor To peak)
    Dim a() As Double, b() As Double, segment() As Double, i As Long, degree As Long
    a = fields(anchor)
    For i = anchor To peak
        b = fields(i + 1): lengths(i) = solver.SpatialFieldDistance(b, a)
        If lengths(i) <= epsilon Then Exit Function
        segment = a
        For degree = 1 To solver.PhysicalDegreeCount: segment(degree) = (b(degree) - a(degree)) / lengths(i): Next degree
        directions(i) = segment: a = b
    Next i
    PrepareSegments = True
End Function

' Находит отрезок параметра внутри шара. Квадратичная форма восстанавливается по трём расстояниям.
Private Sub EdgeInterval(ByVal solver As CCoupledNewtonSolver, ByRef center() As Double, ByRef a() As Double, _
        ByRef b() As Double, ByVal length As Double, ByVal width As Double, ByRef result As TReachableInterval)
    result.valid = False
    Dim d0 As Double, d1 As Double, square As Double
    d0 = solver.SpatialFieldDistance(center, a): d1 = solver.SpatialFieldDistance(center, b)
    If GeomMax(d0, d1) > length + width Then Exit Sub ' Ни одна точка отрезка не попадает в шар.
    square = length * length
    Dim linear As Double, constant As Double, discriminant As Double, root As Double
    linear = 0.5 * (d1 * d1 - d0 * d0 - square)
    constant = d0 * d0 - width * width
    discriminant = linear * linear - square * constant
    If discriminant <= 0# Then Exit Sub
    root = Sqr(discriminant)
    result.low = GeomMax(0#, (-linear - root) / square): result.high = GeomMin(1#, (-linear + root) / square)
    result.valid = (result.low <= result.high)
End Sub

' Пересекает входящую достижимую грань с текущей областью и учитывает достижение нижней вершины.
Private Sub EnterInterval(ByRef admissible As TReachableInterval, ByRef previous As TReachableInterval, _
        ByVal vertex As Boolean, ByRef result As TReachableInterval)
    result.valid = False
    If Not admissible.valid Then Exit Sub
    If previous.valid Then
        result.low = GeomMax(admissible.low, previous.low): result.high = GeomMin(admissible.high, previous.high)
        result.valid = (result.low <= result.high)
    End If
    If vertex And admissible.low <= PARAMETER_ROUNDOFF Then
        If Not result.valid Then result.high = 0#
        result.low = 0#: result.valid = True
    End If
End Sub

' Монотонный путь по выпуклой ячейке допускает только неубывающий параметр противоположной грани.
Private Sub ClipFrom(ByRef interval As TReachableInterval, ByVal lower As Double)
    If Not interval.valid Then Exit Sub
    interval.low = GeomMax(interval.low, lower)
    interval.valid = (interval.low <= interval.high)
End Sub
