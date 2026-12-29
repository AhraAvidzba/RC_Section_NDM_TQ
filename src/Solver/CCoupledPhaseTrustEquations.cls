VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledPhaseTrustEquations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICoupledEquationSystem

' Строит численный прогноз на точной фазе в тензорных координатах.
' Штраф за радиус меняет начальное приближение, физическую приёмку выполняет основной корректор.
Private mExact As CCoupledReducedEquations, mSource As ICoupledEquationSystem
Private mColumns As Long, mWidth As Double, mLoadScale As Double
Private mFieldOrigin() As Double, mFieldColumns() As Double

Friend Sub Initialize(ByVal exact As CCoupledReducedEquations, ByRef initial() As Double, ByVal width As Double, _
        ByVal loadScale As Double, ByRef scaled() As Double, ByRef radius As Double)
    Set mExact = exact: Set mSource = exact
    mColumns = UBound(initial): mWidth = width: mLoadScale = loadScale
    Dim zero() As Double, base() As Double, full() As Double, i As Long, j As Long
    ReDim zero(1 To mColumns), scaled(1 To mColumns), mFieldColumns(1 To mColumns, 1 To mColumns - 1)
    mExact.Unpack zero, full: base = full
    mExact.Unpack initial, full
    radius = Abs(full(mColumns + 1) * loadScale)
    If radius = 0# Then radius = 1#
    For j = 1 To mColumns - 1
        zero(j) = 1#: mExact.Unpack zero, full: zero(j) = 0#
        For i = 1 To mColumns: mFieldColumns(i, j) = full(i) - base(i): Next i
        scaled(j) = initial(j) * mWidth
    Next j
    scaled(mColumns) = initial(mColumns) * mLoadScale
    mFieldOrigin = base
    For i = 1 To mColumns: mFieldOrigin(i) = base(i) * mWidth: Next i
End Sub

Friend Sub Unpack(ByRef scaled() As Double, ByRef coordinates() As Double)
    Dim i As Long
    ReDim coordinates(1 To mColumns)
    For i = 1 To mColumns - 1: coordinates(i) = scaled(i) / mWidth: Next i
    coordinates(mColumns) = scaled(mColumns) / mLoadScale
End Sub

Private Function ICoupledEquationSystem_TryEvaluate(ByRef scaled() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef matrix() As Double) As Boolean
    Dim coordinates() As Double, field() As Double, i As Long, j As Long, row As Long, count As Long
    Dim span As Double, product As Double, coordinateScale As Double
    Unpack scaled, coordinates
    If Not mSource.TryEvaluate(coordinates, withMatrix, residual, matrix) Then Exit Function
    count = UBound(residual): field = mFieldOrigin
    For i = 1 To mColumns
        For j = 1 To mColumns - 1: field(i) = field(i) + mFieldColumns(i, j) * scaled(j): Next j
        span = span + field(i) ^ 2
    Next i
    span = Sqr(span)
    ReDim Preserve residual(1 To count + 1)
    residual(count + 1) = 20# * GeomMax(0#, span / mWidth - 1.99)
    If withMatrix Then
        ReDim Preserve matrix(1 To mColumns, 1 To count + 1)
        For j = 1 To mColumns
            coordinateScale = mWidth: If j = mColumns Then coordinateScale = mLoadScale
            For row = 1 To count: matrix(j, row) = matrix(j, row) / coordinateScale: Next row
        Next j
        If span > 1.99 * mWidth Then
            For j = 1 To mColumns - 1
                product = 0#
                For i = 1 To mColumns: product = product + field(i) * mFieldColumns(i, j): Next i
                matrix(j, count + 1) = 20# * product / (mWidth * span)
            Next j
        End If
    End If
    ICoupledEquationSystem_TryEvaluate = True
End Function
