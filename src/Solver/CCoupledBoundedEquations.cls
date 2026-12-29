VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledBoundedEquations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICoupledEquationSystem
Implements ICoupledEquationAcceptance

' Центрирует поправку в прогнозе. Поле и множитель нормированы на свои полуширины.
Private mSource As CCoupledProjectedEquations, mSeed() As Double, mColumns As Long
Private mLoadUnit As Double, mPhaseWeight As Double

Friend Sub Initialize(ByVal source As CCoupledProjectedEquations, ByRef seed() As Double, _
        ByVal loadRadius As Double, ByVal phaseWeight As Double, ByRef origin() As Double)
    Set mSource = source: mSeed = seed: mColumns = UBound(seed)
    mLoadUnit = loadRadius: mPhaseWeight = phaseWeight
    ReDim origin(1 To mColumns)
End Sub

' Восстанавливает координаты полного прямоугольного оператора для окончательной проверки.
Friend Sub Unpack(ByRef move() As Double, ByRef projected() As Double)
    Dim i As Long: projected = mSeed
    For i = 1 To mColumns - 1: projected(i) = projected(i) + move(i): Next i
    projected(mColumns) = projected(mColumns) + move(mColumns) * mLoadUnit
End Sub

' Масштаб строки численного управления меняется только внутри задачи минимизации.
Private Function ICoupledEquationSystem_TryEvaluate(ByRef move() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef matrix() As Double) As Boolean
    Dim i As Long, row As Long, projected() As Double
    For i = 1 To mColumns
        If Abs(move(i)) > 1# Then Exit Function
    Next i
    Unpack move, projected
    If Not mSource.TryEvaluate(projected, withMatrix, residual, matrix) Then Exit Function
    row = UBound(residual): residual(row) = residual(row) * mPhaseWeight
    If withMatrix Then
        For i = 1 To row: matrix(mColumns, i) = matrix(mColumns, i) * mLoadUnit: Next i
        For i = 1 To mColumns: matrix(i, row) = matrix(i, row) * mPhaseWeight: Next i
    End If
    ICoupledEquationSystem_TryEvaluate = True
End Function

' Проверяет исходные уравнения на их собственных масштабах.
Private Function ICoupledEquationAcceptance_IsConverged(ByRef move() As Double) As Boolean
    Dim projected() As Double, acceptance As ICoupledEquationAcceptance
    Unpack move, projected: Set acceptance = mSource
    ICoupledEquationAcceptance_IsConverged = acceptance.IsConverged(projected)
End Function
