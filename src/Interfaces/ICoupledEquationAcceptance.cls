VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ICoupledEquationAcceptance"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Физическая приёмка полной пробы нелинейного равновесия
' ==========================================================================
' Координаты принадлежат неизменному контексту исходных уравнений.
' Реализация проверяет фактическое равновесие и применимые условия приёмки;
' численный допуск вспомогательных уравнений не заменяет эту проверку.

' Проверяет пробу без принятия материальной истории и без изменения координат.
Public Function IsConverged(ByRef coordinates() As Double) As Boolean
End Function
