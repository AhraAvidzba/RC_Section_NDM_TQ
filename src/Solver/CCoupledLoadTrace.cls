VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledLoadTrace"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Параметры принятых шагов связанного расчёта
' ==========================================================================
' Порядок совпадает с принятой историей материалов. Каждая точка хранит
' долю постоянной нагрузки и множитель переменной части.

Private mPoints As Collection

' Подготавливает пустую последовательность одной ветви.
Private Sub Class_Initialize()
    Set mPoints = New Collection
End Sub

' Дописывает подтверждённое состояние при известном параметре нагружения.
Friend Sub Add(ByVal offsetFraction As Double, ByVal lambda As Double)
    mPoints.Add Array(offsetFraction, lambda)
End Sub

' Возвращает число подтверждённых точек текущей последовательности.
Friend Property Get Count() As Long
    Count = mPoints.Count
End Property

' Читает параметры одной подтверждённой точки по порядку нагружения.
Friend Sub ReadPoint(ByVal index As Long, ByRef offsetFraction As Double, ByRef lambda As Double)
    Dim data As Variant: data = mPoints.Item(index)
    offsetFraction = data(0): lambda = data(1)
End Sub

' Считывает достигнутую нагрузку и стадию её изменения после приложения постоянной части.
Friend Sub ReadAcceptedStage(ByVal relativeTolerance As Double, ByRef maximum As Double, _
        ByRef decline As Boolean, ByRef descending As Boolean)
    Dim index As Long, previous As Double, fraction As Double, factor As Double
    maximum = -1#: previous = -1#: decline = False: descending = False
    For index = 1 To mPoints.Count
        ReadPoint index, fraction, factor
        If fraction = 1# Then
            If factor < maximum - 8# * relativeTolerance * (1# + Abs(maximum)) Then decline = True
            descending = (previous >= 0# And factor < previous - 8# * relativeTolerance * (1# + Abs(previous)))
            previous = factor: maximum = GeomMax(maximum, factor)
        End If
    Next index
End Sub

' Обнаруживает восстановление нагрузки после спада, превышающего допуск поиска пика.
Friend Function HasRecoveredTurn(ByVal accuracy As CCoupledSearchAccuracy, Optional ByVal first As Long = 1, _
        Optional ByVal currentOnly As Boolean = True) As Boolean
    Dim index As Long, rises As Long, peak As Double, previous As Double, fraction As Double, factor As Double, declined As Boolean
    For index = first To mPoints.Count
        ReadPoint index, fraction, factor
        If fraction = 1# And factor > 0# Then
            If Not declined And factor > peak Then peak = factor
            If peak - factor > accuracy.PeakTolerance(peak) Then declined = True
            If declined And factor > previous Then rises = rises + 1 Else rises = 0
            If rises >= 2 And Not currentOnly Then HasRecoveredTurn = True: Exit Function
        Else
            rises = 0
        End If
        previous = factor
    Next index
    HasRecoveredTurn = (rises >= 2)
End Function

' Создаёт независимую ветвь из принятого префикса истории.
Friend Function CopyPrefix(ByVal count As Long) As CCoupledLoadTrace
    Dim result As New CCoupledLoadTrace, i As Long, offsetFraction As Double, lambda As Double
    For i = 1 To count
        ReadPoint i, offsetFraction, lambda
        result.Add offsetFraction, lambda
    Next i
    Set CopyPrefix = result
End Function
