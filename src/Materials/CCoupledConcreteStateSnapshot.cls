VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledConcreteStateSnapshot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Неизменяемый снимок принятой истории одного подготовленного массива бетона
' ==========================================================================
' Хранит собственные копии всех33 значений каждой точки ASD/CDP.
' Не переносится между владельцами, редакциями параметров или наборами точек.
Private mOwner As Object, mRevision As Long, mPoints As Long, mValues() As Double
Private mReady As Boolean

' Проверяет и копирует полный числовой снимок; повторная инициализация запрещена.
Friend Sub Initialize(ByVal owner As Object, ByVal revision As Long, ByRef values() As Double)
    If mReady Then Err.Raise 5, "CCoupledConcreteStateSnapshot", "Снимок истории неизменяем. Создайте новый снимок."
    If owner Is Nothing Or revision < 1 Then Err.Raise 5, "CCoupledConcreteStateSnapshot", "Не задан подготовленный владелец истории."
    If LBound(values, 1) <> 1 Or LBound(values, 2) <> 1 Or UBound(values, 1) < 1 Or UBound(values, 2) <> 33 Then _
        Err.Raise 5, "CCoupledConcreteStateSnapshot", "Нужны все33 значения каждой бетонной точки."
    Dim point As Long, component As Long, value As Double
    For point = 1 To UBound(values, 1)
        For component = 1 To 33
            value = values(point, component)
            If value <> value Or Abs(value) > 1E+100 Then Err.Raise 5, "CCoupledConcreteStateSnapshot", "История содержит неконечное значение."
        Next component
        If values(point, 27) <> 0# And values(point, 27) <> -1# Then _
            Err.Raise 5, "CCoupledConcreteStateSnapshot", "Повреждён признак упругой касательной принятой точки."
    Next point
    mValues = values: mPoints = UBound(values, 1): mRevision = revision: Set mOwner = owner
    mReady = True
End Sub

' Проверяет идентичность владельца, редакции и размера до изменения какого-либо материального буфера.
Friend Function IsFor(ByVal owner As Object, ByVal revision As Long, ByVal points As Long) As Boolean
    If Not mReady Then Exit Function
    IsFor = (owner Is mOwner) And revision = mRevision And points = mPoints
End Function

' Возвращает собственную числовую копию; изменение выданного массива не изменяет снимок.
Friend Sub CopyValues(ByVal owner As Object, ByVal revision As Long, ByVal points As Long, ByRef values() As Double)
    If Not IsFor(owner, revision, points) Then Err.Raise 5, "CCoupledConcreteStateSnapshot", "Снимок принадлежит другому массиву точек или редакции параметров."
    values = mValues
End Sub


