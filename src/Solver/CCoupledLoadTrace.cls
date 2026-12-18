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
Private mStrainPath() As Double ' Накопленная тензорная норма, безразмерная. Ноль соответствует ненагруженному полю.
Private mMeasured As Long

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

' Интегрирует только принятую историю. Новые испытания материалов и хранение полей не требуются.
Friend Sub MeasureStrainPath(ByVal solver As CCoupledNewtonSolver, ByVal fields As Collection)
    If fields Is Nothing Or solver Is Nothing Then Exit Sub
    If fields.Count = 0 Or fields.Count <> mPoints.Count Then Exit Sub
    Dim i As Long, previous() As Double, current() As Double
    current = fields.Item(1)
    ReDim previous(1 To UBound(current)), mStrainPath(0 To fields.Count)
    mMeasured = 0
    For i = 1 To fields.Count
        current = fields.Item(i)
        mStrainPath(i) = mStrainPath(i - 1) + solver.SpatialFieldDistance(previous, current)
        previous = current
    Next i
    mMeasured = fields.Count
End Sub

' Неполная последовательность остаётся доступной по номерам, без вымышленных приращений.
Friend Property Get HasStrainPath() As Boolean
    HasStrainPath = (mMeasured > 0 And mMeasured = mPoints.Count)
End Property

' Возвращает накопленную длину пути в пространстве деформаций от нуля до данной точки.
Friend Function StrainPathAt(ByVal index As Long) As Double
    If Not HasStrainPath Or index < 1 Or index > mMeasured Then Err.Raise 5, "CCoupledLoadTrace", "Нет деформаций для этой точки графика."
    StrainPathAt = mStrainPath(index)
End Function

' Считывает достигнутую нагрузку и стадию её изменения после приложения постоянной части.
' При росте выше предшествующего максимума завершившийся спад больше не определяет стадию остановки.
Friend Sub ReadAcceptedStage(ByVal relativeTolerance As Double, ByRef maximum As Double, _
        ByRef decline As Boolean, ByRef descending As Boolean)
    Dim index As Long, previous As Double, fraction As Double, factor As Double, declinePeak As Double
    maximum = -1#: previous = -1#: decline = False: descending = False
    For index = 1 To mPoints.Count
        ReadPoint index, fraction, factor
        If fraction = 1# Then
            If decline Then
                If factor > declinePeak + 8# * relativeTolerance * (1# + Abs(declinePeak)) Then decline = False
            ElseIf factor < maximum - 8# * relativeTolerance * (1# + Abs(maximum)) Then
                decline = True: declinePeak = maximum
            End If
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
    If HasStrainPath And count > 0 Then result.CopyMeasuredPath Me
    Set CopyPrefix = result
End Function

' Копирует только скалярные координаты уже подтверждённых точек.
Friend Sub CopyMeasuredPath(ByVal source As CCoupledLoadTrace)
    Dim i As Long
    ReDim mStrainPath(0 To mPoints.Count)
    For i = 1 To mPoints.Count: mStrainPath(i) = source.StrainPathAt(i): Next i
    mMeasured = mPoints.Count
End Sub
