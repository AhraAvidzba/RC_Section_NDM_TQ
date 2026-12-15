VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CRectangularEquationsTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICoupledEquationSystem

' ==========================================================================
' ДЛЯ ТЕСТОВ. Переопределённые системы с известным корнем и ненулевым минимумом
' ==========================================================================
Private mMode As String, mCalls As Long

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выбирает аналитический контракт и обнуляет независимый счётчик интерфейса.
Friend Sub InitializeTest(ByVal mode As String)
    mMode = mode: mCalls = 0
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает число реальных чтений функции и её касательной.
Friend Property Get CallsTest() As Long
    CallsTest = mCalls
End Property

' Реализует читающий тестовый отклик: две координаты и три существенные строки.
Private Function ICoupledEquationSystem_TryEvaluate(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    mCalls = mCalls + 1
    ReDim residual(1 To 3)
    If mMode = "WrongShape" Or (mMode = "RowDrift" And coordinates(1) <> 0#) Then
        ReDim residual(1 To 4)
        ICoupledEquationSystem_TryEvaluate = True
        Exit Function
    End If
    If withJacobian Then ReDim jacobian(1 To 2, 1 To 3)
    If mMode = "LastOnly" Then
        residual(3) = coordinates(1) - 3#
        If withJacobian Then jacobian(1, 3) = 1#
    Else
        residual(1) = coordinates(1) - 1#: residual(2) = coordinates(2) - 2#
        residual(3) = coordinates(1) + coordinates(2) - 3#
        If mMode = "Inconsistent" Then residual(3) = residual(3) - 1#
        If withJacobian Then
            jacobian(1, 1) = 1#: jacobian(2, 2) = 1#: jacobian(1, 3) = 1#: jacobian(2, 3) = 1#
        End If
    End If
    ICoupledEquationSystem_TryEvaluate = True
End Function
