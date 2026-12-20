VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledLoadMinimaxProjection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Исключает одну аффинную координату нагрузки из минимакса силовых невязок.
' Каждая активная строка задаёт интервал допустимой поправки к lambda.
' Попарные пересечения интервалов эквивалентны их общему пересечению.
Private Const RELATIVE_LOAD_FLOOR As Double = 0.0000000000000143
Private Const INTERVAL_ROUNDOFF As Double = 0.00000000001
Private mLoad() As Double, mLoadSquare As Double
Private mActive() As Long, mActiveCount As Long
Private mFirst() As Long, mSecond() As Long
Private mFirstWeight() As Double, mSecondWeight() As Double
Private mRows As Long, mDegrees As Long, mCount As Long, mFixedCount As Long

' Готовит постоянные строки проекции. Последний столбец исходной касательной относится к нагрузке.
Friend Function Prepare(ByRef loadSlope() As Double, ByVal fieldDegrees As Long) As Boolean
    If LBound(loadSlope) <> 1 Or fieldDegrees < 1 Then _
        Err.Raise 5, "CCoupledLoadMinimaxProjection", "Не заданы независимые полевые координаты или строки нагрузки."
    mCount = 0: mFixedCount = 0: mActiveCount = 0: mLoadSquare = 0#
    mRows = UBound(loadSlope): mDegrees = fieldDegrees: mLoad = loadSlope
    Dim peak As Double, i As Long, j As Long, row As Long, first As Long, second As Long, weight As Double
    ReDim mActive(1 To mRows), mFirst(1 To mRows)
    For i = 1 To mRows
        If Not IsFiniteDouble(mLoad(i)) Then Exit Function
        peak = GeomMax(peak, Abs(mLoad(i)))
        mLoadSquare = mLoadSquare + mLoad(i) ^ 2
    Next i
    If mLoadSquare <= 0# Then Exit Function
    For i = 1 To mRows
        If Abs(mLoad(i)) <= RELATIVE_LOAD_FLOOR * peak Then
            mFixedCount = mFixedCount + 1: mFirst(mFixedCount) = i
        Else
            mActiveCount = mActiveCount + 1: mActive(mActiveCount) = i
        End If
    Next i
    mCount = mFixedCount + mActiveCount * (mActiveCount - 1) \ 2
    If mCount = 0 Then Exit Function
    ReDim Preserve mFirst(1 To mCount)
    ReDim mSecond(1 To mCount), mFirstWeight(1 To mCount), mSecondWeight(1 To mCount)
    row = mFixedCount
    For i = 1 To mActiveCount
        first = mActive(i)
        For j = i + 1 To mActiveCount
            second = mActive(j)
            weight = Abs(mLoad(first)) + Abs(mLoad(second))
            row = row + 1: mFirst(row) = first: mSecond(row) = second
            mFirstWeight(row) = Sgn(mLoad(first)) * Abs(mLoad(second)) / weight
            mSecondWeight(row) = -Sgn(mLoad(second)) * Abs(mLoad(first)) / weight
        Next j
    Next i
    Prepare = True
End Function

' Число силовых строк после исключения координаты нагрузки.
Friend Property Get ResidualCount() As Long
    ResidualCount = mCount
End Property

' Вычисляет проецированные невязки и касательную при замороженной истории материала.
' Из общего интервала нагрузки берёт ближайшую к оценке по сумме квадратов поправку.
Friend Function TryReduce(ByRef raw() As Double, ByVal withMatrix As Boolean, ByRef matrix() As Double, _
        ByRef residual() As Double, ByRef jacobian() As Double, ByRef loadShift As Double) As Boolean
    If mCount = 0 Then Exit Function
    If LBound(raw) <> 1 Or UBound(raw) <> mRows Then _
        Err.Raise 5, "CCoupledLoadMinimaxProjection", "Число строк невязки отличается от подготовленной проекции."
    If withMatrix Then
        If LBound(matrix, 1) <> 1 Or LBound(matrix, 2) <> 1 Or _
                UBound(matrix, 1) <> mDegrees + 1 Or UBound(matrix, 2) <> mRows Then _
            Err.Raise 5, "CCoupledLoadMinimaxProjection", "Размер касательной отличается от подготовленной проекции."
        ReDim jacobian(1 To mDegrees, 1 To mCount)
    Else
        Erase jacobian
    End If
    ReDim residual(1 To mCount)
    Dim row As Long, j As Long, first As Long, second As Long, a As Double, b As Double, peak As Double
    For row = 1 To mFixedCount
        first = mFirst(row): residual(row) = raw(first)
        If withMatrix Then
            For j = 1 To mDegrees: jacobian(j, row) = matrix(j, first): Next j
        End If
    Next row
    For row = mFixedCount + 1 To mCount
        first = mFirst(row): second = mSecond(row): a = mFirstWeight(row): b = mSecondWeight(row)
        residual(row) = a * raw(first) + b * raw(second)
        If withMatrix Then
            For j = 1 To mDegrees: jacobian(j, row) = a * matrix(j, first) + b * matrix(j, second): Next j
        End If
    Next row
    For row = 1 To mCount: peak = GeomMax(peak, Abs(residual(row))): Next row
    TryReduce = TryFitLoad(raw, peak, loadShift)
End Function

' Восстанавливает нагрузку из пересечения интервалов активных строк.
Private Function TryFitLoad(ByRef raw() As Double, ByVal peak As Double, ByRef loadShift As Double) As Boolean
    Dim lower As Double, upper As Double, center As Double, width As Double, i As Long, row As Long, best As Double
    For i = 1 To mRows: best = best - mLoad(i) * raw(i) / mLoadSquare: Next i
    row = mActive(1)
    center = -raw(row) / mLoad(row): width = peak / Abs(mLoad(row))
    lower = center - width: upper = center + width
    For i = 2 To mActiveCount
        row = mActive(i)
        center = -raw(row) / mLoad(row): width = peak / Abs(mLoad(row))
        lower = GeomMax(lower, center - width): upper = GeomMin(upper, center + width)
    Next i
    If lower > upper + INTERVAL_ROUNDOFF * GeomMax(1#, GeomMax(Abs(upper), Abs(lower))) Then Exit Function
    loadShift = GeomMax(lower, GeomMin(upper, best))
    TryFitLoad = True
End Function
