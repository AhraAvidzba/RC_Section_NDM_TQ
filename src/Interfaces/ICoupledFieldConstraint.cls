VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ICoupledFieldConstraint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Дополнительное уравнение для физических степеней свободы сечения на неизменной истории.
' Невязка и её градиент выражены в одних и тех же единицах относительной деформации.
Public Function Residual(ByRef field() As Double) As Double
End Function

' Заполняет градиент дополнительного уравнения по физическим степеням свободы.
Public Sub CopyGradient(ByRef field() As Double, ByRef gradient() As Double)
End Sub