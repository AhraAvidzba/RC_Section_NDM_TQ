VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDPeakGuide"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Сохраняет принятые поля первого разбиения для начального приближения повторного расчёта.
Private mCoordinate() As Double, mFactor() As Double, mCount As Long, mWidth As Long, mCapacity As Long
Private mFields As New Collection

' Сохраняет равновесное поле и множитель нагрузки в порядке роста управляющей деформации.
Friend Sub AddPoint(ByVal coordinate As Double, ByVal factor As Double, ByRef field() As Double)
    If mCount = 0 Then
        mWidth = UBound(field)
    Else
        If coordinate <= mCoordinate(mCount) Or UBound(field) <> mWidth Then Err.Raise 5, , "Нарушена последовательность полей первого разбиения."
    End If
    If mCount = mCapacity Then
        If mCapacity = 0 Then mCapacity = 16 Else mCapacity = mCapacity * 2
        ReDim Preserve mCoordinate(1 To mCapacity): ReDim Preserve mFactor(1 To mCapacity)
    End If
    mCount = mCount + 1: mCoordinate(mCount) = coordinate: mFactor(mCount) = factor
    mFields.Add field
End Sub

' Между принятыми состояниями использует линейную интерполяцию, включая обе конечные точки.
Private Function TryInterpolate(ByVal value As Double, ByRef field() As Double, ByRef factor As Double) As Boolean
    If mCount < 2 Then Exit Function
    If value < mCoordinate(1) Or value > mCoordinate(mCount) Then Exit Function
    Dim lo As Long, hi As Long, mid As Long
    lo = 1: hi = mCount
    Do While hi - lo > 1
        mid = (lo + hi) \ 2
        If mCoordinate(mid) < value Then lo = mid Else hi = mid
    Loop
    Dim weight As Double, a() As Double, b() As Double, i As Long
    weight = (value - mCoordinate(lo)) / (mCoordinate(hi) - mCoordinate(lo))
    a = mFields(lo): b = mFields(hi): ReDim field(1 To mWidth)
    For i = 1 To mWidth: field(i) = a(i) + weight * (b(i) - a(i)): Next i
    factor = mFactor(lo) + weight * (mFactor(hi) - mFactor(lo))
    TryInterpolate = True
End Function

' Переносит приращение интерполированного поля и нагрузки между двумя значениями управляющей деформации.
Friend Function TryPredict(ByVal fromValue As Double, ByVal target As Double, ByRef anchor() As Double, _
        ByVal anchorFactor As Double, ByRef prediction() As Double, ByRef trialFactor As Double) As Boolean
    Dim left() As Double, right() As Double, leftFactor As Double, rightFactor As Double, i As Long
    If Not TryInterpolate(fromValue, left, leftFactor) Then Exit Function
    If Not TryInterpolate(target, right, rightFactor) Then Exit Function
    ReDim prediction(1 To mWidth)
    For i = 1 To mWidth: prediction(i) = anchor(i) + (right(i) - left(i)): Next i
    trialFactor = anchorFactor + (rightFactor - leftFactor)
    TryPredict = True
End Function
' Возвращает общий префикс двух разбиений на восходящем плече. Сохраняет два номинальных приращения до вершины.
Friend Function RefineFromRisingShoulder(ByVal nominal As Double, ByVal history As Collection, ByVal trace As CCoupledLoadTrace, _
        ByRef prefixPeak As Double) As Long
    If nominal <= 0# Or history.Count <> trace.Count Or mCount < 4 Then Exit Function
    Dim i As Long, peak As Long, anchor As Long
    peak = 1
    For i = 2 To mCount
        If mFactor(i) > mFactor(peak) Then peak = i
    Next i
    If peak < 4 Or peak = mCount Then Exit Function
    For i = 2 To peak - 2
        If mCoordinate(i) <= mCoordinate(peak) - 2# * nominal Then anchor = i
    Next i
    If anchor = 0 Then Exit Function
    Dim field() As Double
    For i = 2 To anchor
        field = mFields(i): history.Add field: trace.Add 1#, mFactor(i)
        prefixPeak = GeomMax(prefixPeak, mFactor(i))
    Next i
    RefineFromRisingShoulder = anchor - 1
End Function

' До возобновления первого прохода уточнение запрашивает ориентир только в построенной части.
Friend Function CoversTarget(ByVal target As Double) As Boolean
    If mCount < 2 Then Exit Function
    CoversTarget = (target >= mCoordinate(1) And target <= mCoordinate(mCount))
End Function

' Использует само интерполированное поле только как начальное приближение для исходного равновесия.
Friend Function TryPredictTarget(ByVal target As Double, ByRef prediction() As Double, ByRef factor As Double) As Boolean
    TryPredictTarget = TryInterpolate(target, prediction, factor)
End Function

' Возвращает фактический шаг перед выбранным состоянием подготовленной ветви.
Friend Function IncomingStep(ByVal index As Long) As Double
    If index < 2 Or index > mCount Then Exit Function
    IncomingStep = mCoordinate(index) - mCoordinate(index - 1)
End Function

' Определяет фактическое расстояние между принятыми уровнями деформации в окрестности значения.
Friend Function LocalStep(ByVal value As Double) As Double
    If Not CoversTarget(value) Then Exit Function
    Dim lo As Long, hi As Long, mid As Long
    lo = 1: hi = mCount
    Do While hi - lo > 1
        mid = (lo + hi) \ 2
        If mCoordinate(mid) <= value Then lo = mid Else hi = mid
    Loop
    LocalStep = mCoordinate(hi) - mCoordinate(lo)
End Function
