VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledFieldPredictor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Неизменяемый прогноз поля при повторном равновесии на другой квадратуре
' ==========================================================================
' Хранит только копии кинематических полей, параметров нагрузки и точной
' сигнатуры координат. Материальные состояния не копирует и не принимает.
' Интерполяция ограничена сохранёнными отрезками; равновесие проверяет вызывающий решатель.
Private Type TDoubleValue
    value As Double
End Type
Private Type TDoubleParts
    low As Long
    high As Long
End Type
Private mFields As Collection, mFractions() As Double, mFactors() As Double
Private mOffset() As Double, mDirection() As Double, mSignature() As Double
Private mSize As Long, mCount As Long, mArea As Double, mLength As Double
Private mUses As Long, mCompatibilityReason As String
Private mMaximumAmplitude As Double

' Копирует все данные одной принятой ветви; изменяемые объекты материала не получает.
Friend Sub Initialize(ByVal source As CCoupledElasticState, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal path As CLoadPathVector)
    If Not mFields Is Nothing Then Err.Raise 5, "CCoupledFieldPredictor", "Прогноз относится к одной неизменяемой ветви."
    If source Is Nothing Or fields Is Nothing Or trace Is Nothing Or path Is Nothing Then Err.Raise 5, "CCoupledFieldPredictor", "Передайте координаты, поля и параметры принятой ветви."
    If fields.count < 2 Or fields.count <> trace.count Then Err.Raise 5, "CCoupledFieldPredictor", "Для прогноза нужны согласованные принятые состояния."
    mSize = source.DegreeCount: mCount = fields.count
    source.CopyFieldCoordinateSignature mSignature
    source.CopyResultantResidualScales mArea, mLength
    path.components mOffset, mDirection
    Set mFields = New Collection
    ReDim mFractions(1 To mCount): ReDim mFactors(1 To mCount)
    Dim index As Long, field() As Double, degree As Long
    For index = 1 To mCount
        field = fields(index)
        If LBound(field) <> 1 Or UBound(field) <> mSize Then Err.Raise 5, "CCoupledFieldPredictor", "Размер принятого поля не совпадает с координатами."
        For degree = 1 To mSize
            If Not IsFinite(field(degree)) Then Err.Raise 5, "CCoupledFieldPredictor", "Принятое поле содержит неконечное значение."
            If degree <= mSize - 4 Then mMaximumAmplitude = GeomMax(mMaximumAmplitude, Abs(field(degree)))
        Next degree
        mFields.Add field
        trace.ReadPoint index, mFractions(index), mFactors(index)
    Next index
End Sub

' Разрешает прогноз только при побитовом совпадении базиса, опор, численного начала и масштабов.
Friend Function IsCompatible(ByVal source As CCoupledElasticState) As Boolean
    mCompatibilityReason = vbNullString
    If mFields Is Nothing Or source Is Nothing Then Exit Function
    Dim actual() As Double, index As Long: source.CopyFieldCoordinateSignature actual
    If UBound(actual) <> UBound(mSignature) Then
        mCompatibilityReason = "Другая размерность сигнатуры координат.": Exit Function
    End If
    For index = 1 To UBound(actual)
        If DoubleKey(actual(index)) <> DoubleKey(mSignature(index)) Then
            mCompatibilityReason = "Различается координатный параметр " & CStr(index) & ": " & DoubleKey(mSignature(index)) & "/" & DoubleKey(actual(index))
            Exit Function
        End If
    Next index
    IsCompatible = True
End Function

' Возвращает конкретное различие координат, не округляя проверяемые значения.
Friend Property Get CompatibilityReason() As String
    CompatibilityReason = mCompatibilityReason
End Property

' Ищет ближайший к штатному прогнозу отрезок с теми же шестью заданными усилиями; экстраполяция запрещена.
Friend Function TryForce(ByRef load() As Double, ByRef referenceField() As Double, ByRef prediction() As Double) As Boolean
    Dim index As Long, component As Long, first(1 To 6) As Double, delta(1 To 6) As Double
    Dim numerator As Double, denominator As Double, fraction As Double, difference As Double, forceScale As Double, maximum As Double, magnitude As Double
    Dim found As Boolean, bestDistance As Double, ignored As Double
    For index = 1 To mCount - 1
        numerator = 0#: denominator = 0#: magnitude = 0#
        For component = 1 To 6
            forceScale = mArea: If component >= 2 And component <= 4 Then forceScale = forceScale * mLength
            first(component) = (mFractions(index) * mOffset(component) + mFactors(index) * mDirection(component)) / forceScale
            delta(component) = ((mFractions(index + 1) - mFractions(index)) * mOffset(component) + (mFactors(index + 1) - mFactors(index)) * mDirection(component)) / forceScale
            difference = load(component) / forceScale - first(component)
            numerator = numerator + difference * delta(component): denominator = denominator + delta(component) * delta(component)
            magnitude = GeomMax(magnitude, Abs(load(component) / forceScale))
        Next component
        If denominator > 0# Then
            fraction = numerator / denominator
            If fraction >= 0# And fraction <= 1# Then
                maximum = 0#
                For component = 1 To 6
                    forceScale = mArea: If component >= 2 And component <= 4 Then forceScale = forceScale * mLength
                    maximum = GeomMax(maximum, Abs(first(component) + fraction * delta(component) - load(component) / forceScale))
                Next component
                If maximum <= 0.000000000001 * GeomMax(1#, magnitude) Then Consider index, fraction, referenceField, found, bestDistance, prediction, ignored
            End If
        End If
    Next index
    TryForce = found
    If found Then mUses = mUses + 1
End Function

' Интерполирует по текущей линейной мере и множителю псевдодуги только при полностью приложенной постоянной части.
Friend Function TryControl(ByRef projection() As Double, ByVal target As Double, ByVal loadProjection As Double, ByRef referenceField() As Double, _
        ByRef prediction() As Double, ByRef factor As Double) As Boolean
    Dim index As Long, degree As Long, first As Double, last As Double, fraction As Double
    Dim left() As Double, right() As Double, found As Boolean, bestDistance As Double
    For index = 1 To mCount - 1
        If mFractions(index) = 1# And mFractions(index + 1) = 1# Then
            left = mFields(index): right = mFields(index + 1)
            first = loadProjection * mFactors(index): last = loadProjection * mFactors(index + 1)
            For degree = 1 To mSize - 4
                first = first + projection(degree) * left(degree): last = last + projection(degree) * right(degree)
            Next degree
            If last <> first Then
                fraction = (target - first) / (last - first)
                If fraction >= 0# And fraction <= 1# Then Consider index, fraction, referenceField, found, bestDistance, prediction, factor
            End If
        End If
    Next index
    TryControl = found
    If found Then mUses = mUses + 1
End Function

' Возвращает число выданных начальных приближений, не называя их подтверждёнными решениями.
Friend Property Get UseCount() As Long
    UseCount = mUses
End Property

' Возвращает достигнутую физическую амплитуду только для расписания промежуточных проверок; окончательный контроль обязателен.
Friend Property Get MaximumPhysicalAmplitude() As Double
    MaximumPhysicalAmplitude = mMaximumAmplitude
End Property

' Выбирает ближайшее физическое поле среди допустимых отрезков, сохраняя раздельно служебные множители связей.
Private Sub Consider(ByVal index As Long, ByVal fraction As Double, ByRef referenceField() As Double, ByRef found As Boolean, ByRef bestDistance As Double, _
        ByRef prediction() As Double, ByRef factor As Double)
    Dim left() As Double, right() As Double, candidate() As Double, degree As Long, distance As Double, difference As Double
    left = mFields(index): right = mFields(index + 1): candidate = left
    For degree = 1 To mSize
        candidate(degree) = left(degree) + fraction * (right(degree) - left(degree))
        If degree <= mSize - 4 Then
            difference = candidate(degree) - referenceField(degree): distance = distance + difference * difference
        End If
    Next degree
    If Not found Or distance < bestDistance Then
        prediction = candidate: factor = mFactors(index) + fraction * (mFactors(index + 1) - mFactors(index))
        bestDistance = distance: found = True
    End If
End Sub

' Исключает значения, непригодные для конечной интерполяции; физические пределы здесь не задаются.
Private Function IsFinite(ByVal value As Double) As Boolean
    IsFinite = (value = value)
    If IsFinite Then IsFinite = (Abs(value) <= 1E+100)
End Function

' Возвращает все биты координаты без округления, включая знак нуля.
Private Function DoubleKey(ByVal value As Double) As String
    Dim original As TDoubleValue, parts As TDoubleParts
    original.value = value: LSet parts = original
    DoubleKey = right$("00000000" & Hex$(parts.high), 8) & right$("00000000" & Hex$(parts.low), 8)
End Function




