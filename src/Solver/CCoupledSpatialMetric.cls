VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledSpatialMetric"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Квадрат тензорной нормы приращения деформаций на трёх станциях и её линейная проекция.
' Подготовленные строки содержат ненулевые коэффициенты исходных кинематических операторов в порядке степеней свободы.
Private Const ROWS_PER_POINT As Long = 9
Private mArea() As Double, mFirst() As Long, mDegree() As Long, mCoefficient() As Double
Private mPoints As Long, mSize As Long, mAreaSum As Double

' Геометрия и продольный интервал относятся к одному контексту решателя.
Friend Sub Initialize(ByVal section As CCoupledElasticState, ByVal halfStep As Double, ByVal physicalDofs As Long)
    Dim source() As Double, pointID() As Long, point As Long, index As Long, row As Long, i As Long, base As Long
    Dim x As Double, y As Double, area As Double, rows As Long, entries As Long
    section.CopySpatialStrainCoefficients halfStep, source
    mSize = section.DegreeCount: mPoints = 0: mAreaSum = 0#
    ReDim mArea(1 To section.pointCount), pointID(1 To section.pointCount)
    For point = 1 To section.pointCount
        section.point point, x, y, area
        If area <> 0# Then
            mPoints = mPoints + 1: pointID(mPoints) = point: mArea(mPoints) = area
            mAreaSum = mAreaSum + 3# * area
        End If
    Next point
    If mAreaSum <= 0# Then Err.Raise 5, "CCoupledSpatialMetric", "Для метрики поля требуется положительная суммарная площадь."
    rows = ROWS_PER_POINT * mPoints
    ReDim mFirst(1 To rows + 1)
    For index = 1 To mPoints
        base = ROWS_PER_POINT * (pointID(index) - 1)
        For row = 1 To ROWS_PER_POINT
            mFirst(ROWS_PER_POINT * (index - 1) + row) = entries + 1
            For i = 1 To physicalDofs
                If source(i, base + row) <> 0# Then entries = entries + 1
            Next i
        Next row
    Next index
    mFirst(rows + 1) = entries + 1
    If entries = 0 Then Err.Raise 5, "CCoupledSpatialMetric", "Кинематические операторы точек интегрирования пусты."
    ReDim mDegree(1 To entries), mCoefficient(1 To entries)
    entries = 0
    For index = 1 To mPoints
        base = ROWS_PER_POINT * (pointID(index) - 1)
        For row = 1 To ROWS_PER_POINT
            For i = 1 To physicalDofs
                If source(i, base + row) <> 0# Then
                    entries = entries + 1: mDegree(entries) = i: mCoefficient(entries) = source(i, base + row)
                End If
            Next i
        Next row
    Next index
End Sub

' Три неизменные компоненты и три пары крайних значений дают девять строк на точку.
' Среднее пары даёт значение на средней станции. Для инженерного сдвига вес в тензорной норме равен 1/2.
Friend Function Square(ByRef movement() As Double, ByRef projection() As Double, Optional ByVal project As Boolean = False) As Double
    Dim strain(1 To ROWS_PER_POINT) As Double, dual(1 To ROWS_PER_POINT) As Double
    Dim point As Long, row As Long, base As Long, i As Long, entry As Long, value As Double, middle As Double, weight As Double
    If project Then ReDim projection(1 To mSize)
    For point = 1 To mPoints
        base = ROWS_PER_POINT * (point - 1)
        For row = 1 To ROWS_PER_POINT
            value = 0#
            For entry = mFirst(base + row) To mFirst(base + row + 1) - 1
                value = value + mCoefficient(entry) * movement(mDegree(entry))
            Next entry
            strain(row) = value
        Next row
        dual(1) = 3# * strain(1): dual(2) = 3# * strain(2): dual(3) = 1.5 * strain(3)
        For row = 4 To 8 Step 2
            weight = 0.5
            If row = 4 Then weight = 1#
            middle = 0.25 * (strain(row) + strain(row + 1))
            dual(row) = weight * (strain(row) + middle)
            dual(row + 1) = weight * (strain(row + 1) + middle)
        Next row
        For row = 1 To ROWS_PER_POINT
            value = mArea(point) * dual(row)
            Square = Square + strain(row) * value
            If project Then
                For entry = mFirst(base + row) To mFirst(base + row + 1) - 1
                    i = mDegree(entry): projection(i) = projection(i) + mCoefficient(entry) * value
                Next entry
            End If
        Next row
    Next point
    Square = Square / mAreaSum
    If project Then
        For i = 1 To mSize: projection(i) = projection(i) / mAreaSum: Next i
    End If
End Function
