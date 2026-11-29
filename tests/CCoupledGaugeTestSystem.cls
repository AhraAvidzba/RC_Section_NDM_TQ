VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledGaugeTestSystem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ: независимый читающий отклик для проверки исключения связей
' ==========================================================================
' Полная заданная матрица дополняется диагональным квадратичным откликом
' физических координат. История и изменяемые материальные буферы отсутствуют.
Implements ICoupledEquationSystem
Private mMatrix() As Double, mResidual() As Double, mCurvature() As Double
Private mCount As Long, mPhysical As Long

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Копирует исходные численные данные, включая неспряжённые блоки связей.
Friend Sub TestInitialize(ByRef matrix() As Double, ByRef residual() As Double, ByRef curvature() As Double, ByVal physicalCount As Long)
    mMatrix = matrix: mResidual = residual: mCurvature = curvature
    mCount = UBound(residual): mPhysical = physicalCount
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает явную функцию и её аналитическую производную без изменения переданных координат.
Private Function ICoupledEquationSystem_TryEvaluate(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    Dim i As Long, j As Long
    residual = mResidual
    For j = 1 To mCount
        For i = 1 To mCount: residual(i) = residual(i) + mMatrix(j, i) * coordinates(j): Next i
    Next j
    For i = 1 To mPhysical: residual(i) = residual(i) + mCurvature(i) * coordinates(i) * coordinates(i): Next i
    If withJacobian Then
        jacobian = mMatrix
        For i = 1 To mPhysical: jacobian(i, i) = jacobian(i, i) + 2# * mCurvature(i) * coordinates(i): Next i
    End If
    ICoupledEquationSystem_TryEvaluate = True
End Function
