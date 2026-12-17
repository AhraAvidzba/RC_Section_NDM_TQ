VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledForcePointSnapshot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Координаты силовых точек принятого плана интегрирования бетона
' ==========================================================================
' Снимок разделяется между результатами одного подготовленного оператора.
' Координаты хранятся в осях сечения и мм. Контрольные точки нулевого веса
' и точки армирования в снимок не входят.

Private mCoordinates() As Double
Private mCount As Long

' Снимает координаты только после подготовки оператора равновесия.
Friend Sub Capture(ByVal operators As CCoupledElasticState)
    If mCount > 0 Then Err.Raise 5, "CCoupledForcePointSnapshot", "Координаты силовых точек уже сохранены."
    Dim point As Long, x As Double, y As Double, area As Double
    ReDim mCoordinates(1 To 2, 1 To operators.ConcretePointCount)
    For point = 1 To operators.ConcretePointCount
        operators.Point point, x, y, area
        If area > 0# Then
            mCount = mCount + 1
            mCoordinates(1, mCount) = x: mCoordinates(2, mCount) = y
        End If
    Next point
    If mCount = 0 Then Err.Raise 5, "CCoupledForcePointSnapshot", "Подготовленный оператор не содержит силовых точек бетона."
    ReDim Preserve mCoordinates(1 To 2, 1 To mCount)
End Sub

' Возвращает число сохранённых силовых точек.
Friend Property Get Count() As Long
    Count = mCount
End Property

' Возвращает координаты одной силовой точки в мм.
Friend Sub Point(ByVal index As Long, ByRef x As Double, ByRef y As Double)
    x = mCoordinates(1, index): y = mCoordinates(2, index)
End Sub
