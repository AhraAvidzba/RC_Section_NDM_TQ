VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "CTestCoupledSquareEquations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICoupledEquationSystem

' ==========================================================================
' ДЛЯ ТЕСТОВ. Квадратный адаптер независимых уравнений для штатного HYBRJ
' ==========================================================================
Private mSource As ITestCoupledLeastSquaresSystem, mBudget As CCoupledWallBudget
Private mLeft() As Double, mScales() As Double, mForceScale As Double, mControlScale As Double
Private mCount As Long, mPhysical As Long, mFree As Long

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет постоянную проекцию и масштабирует столбцы по одной фактической касательной.
Friend Sub TestInitialize(ByVal source As ITestCoupledLeastSquaresSystem, ByRef left() As Double, _
        ByVal forceScale As Double, ByVal controlScale As Double, ByRef initial() As Double, ByVal budget As CCoupledWallBudget)
    Set mSource = source: Set mBudget = budget
    mLeft = left: mFree = UBound(left, 1): mPhysical = UBound(left, 2): mCount = mFree + 1
    mForceScale = forceScale: mControlScale = controlScale
    Dim residual() As Double, matrix() As Double, i As Long, j As Long, value As Double
    If Not TestReadRaw(initial, True, residual, matrix) Then Err.Raise 5, , "Не прочитана исходная квадратная задача."
    ReDim mScales(1 To mCount)
    For j = 1 To mCount
        value = 0#
        For i = 1 To mCount: value = value + matrix(j, i) ^ 2: Next i
        If value <= 0# Then Err.Raise 5, , "Нулевой столбец квадратной касательной."
        mScales(j) = 1# / Sqr(value)
    Next j
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Переводит исходные координаты в постоянный нормированный масштаб столбцов.
Friend Sub TestPack(ByRef original() As Double, ByRef normalized() As Double)
    Dim i As Long: ReDim normalized(1 To mCount)
    For i = 1 To mCount: normalized(i) = original(i) / mScales(i): Next i
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Восстанавливает исходные координаты перед вызовом физического оператора.
Friend Sub TestUnpack(ByRef normalized() As Double, ByRef original() As Double)
    Dim i As Long: ReDim original(1 To mCount)
    For i = 1 To mCount: original(i) = normalized(i) * mScales(i): Next i
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Уравнения имеют единицы МПа. Шесть сил остаются в окончательной физической приёмке владельца.
Private Function TestReadRaw(ByRef coordinates() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef matrix() As Double) As Boolean
    mBudget.RequireAvailable
    Dim raw() As Double, sourceMatrix() As Double, rows As Long, i As Long, j As Long, k As Long
    If Not mSource.TestEvaluate(coordinates, withMatrix, raw, sourceMatrix) Then Exit Function
    rows = UBound(raw)
    If rows <> mPhysical + 7 Or UBound(coordinates) <> mCount Then Err.Raise 5, , "Размеры квадратного адаптера не согласованы."
    ReDim residual(1 To mCount)
    For i = 1 To mFree
        For k = 1 To mPhysical: residual(i) = residual(i) + mLeft(i, k) * raw(k) * mForceScale: Next k
    Next i
    residual(mCount) = raw(rows) * mControlScale
    If withMatrix Then
        ReDim matrix(1 To mCount, 1 To mCount)
        For j = 1 To mCount
            For i = 1 To mFree
                For k = 1 To mPhysical: matrix(j, i) = matrix(j, i) + mLeft(i, k) * sourceMatrix(j, k) * mForceScale: Next k
            Next i
            matrix(j, mCount) = sourceMatrix(j, rows) * mControlScale
        Next j
    End If
    TestReadRaw = True
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Передаёт штатному HYBRJ квадратный остаток и согласованную касательную.
Private Function ICoupledEquationSystem_TryEvaluate(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    Dim original() As Double, i As Long, j As Long
    TestUnpack coordinates, original
    If Not TestReadRaw(original, withJacobian, residual, jacobian) Then Exit Function
    If withJacobian Then
        For j = 1 To mCount
            For i = 1 To mCount: jacobian(j, i) = jacobian(j, i) * mScales(j): Next i
        Next j
    End If
    ICoupledEquationSystem_TryEvaluate = True
End Function
