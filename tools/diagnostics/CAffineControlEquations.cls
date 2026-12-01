VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CAffineControlEquations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Уравнения равновесия при точно заданной линейной координате поля
' ==========================================================================
' Координата с наибольшим масштабированным коэффициентом выражается через
' остальные. Последняя свободная переменная сохраняет множитель нагрузки.
Implements ICoupledEquationSystem

Private mFull As ICoupledEquationSystem
Private mOrigin() As Double, mColumn() As Long, mRatio() As Double
Private mCount As Long, mPivot As Long

Friend Function Prepare(ByVal full As ICoupledEquationSystem, ByRef seed() As Double, _
        ByRef weights() As Double, ByVal target As Double, ByRef reduced() As Double) As Boolean
    If Not mFull Is Nothing Then Err.Raise 5, "CAffineControlEquations", "Повторная подготовка системы."
    Dim n As Long, i As Long, j As Long, largest As Double, value As Double
    n = UBound(seed)
    If full Is Nothing Or n < 2 Or UBound(weights) <> n Then Exit Function
    If weights(n) <> 0# Then Exit Function
    For i = 1 To n - 1
        If Abs(weights(i)) > largest Then largest = Abs(weights(i)): mPivot = i
        value = value + weights(i) * seed(i)
    Next i
    If mPivot = 0 Then Exit Function
    mCount = n - 1: mOrigin = seed
    mOrigin(mPivot) = mOrigin(mPivot) + (target - value) / weights(mPivot)
    ReDim mColumn(1 To mCount), mRatio(1 To mCount), reduced(1 To mCount)
    For i = 1 To n
        If i <> mPivot Then
            j = j + 1: mColumn(j) = i: mRatio(j) = weights(i) / weights(mPivot): reduced(j) = seed(i)
        End If
    Next i
    Set mFull = full: Prepare = True
End Function

Friend Sub Expand(ByRef reduced() As Double, ByRef coordinates() As Double)
    Dim i As Long, j As Long, adjustment As Double
    coordinates = mOrigin
    For i = 1 To mCount
        j = mColumn(i): coordinates(j) = reduced(i)
        adjustment = adjustment + mRatio(i) * (reduced(i) - mOrigin(j))
    Next i
    coordinates(mPivot) = coordinates(mPivot) - adjustment
End Sub

Private Function ICoupledEquationSystem_TryEvaluate(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    Dim mapped() As Double, raw() As Double, complete() As Double
    Expand coordinates, mapped
    If Not mFull.TryEvaluate(mapped, withJacobian, raw, complete) Then Exit Function
    Dim i As Long, j As Long
    ReDim residual(1 To mCount)
    For i = 1 To mCount: residual(i) = raw(i): Next i
    If withJacobian Then
        ReDim jacobian(1 To mCount, 1 To mCount)
        For i = 1 To mCount
            For j = 1 To mCount
                jacobian(j, i) = complete(mColumn(j), i) - complete(mPivot, i) * mRatio(j)
            Next j
        Next i
    End If
    ICoupledEquationSystem_TryEvaluate = True
End Function
