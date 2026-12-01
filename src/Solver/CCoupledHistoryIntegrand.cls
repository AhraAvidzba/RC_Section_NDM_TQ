VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledHistoryIntegrand"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Полная история бетонного интегранта для контроля квадратуры
' ==========================================================================
' Новые точки получают собственные три материальные станции и весь заданный путь.
' Закон материала предоставляется через общий интерфейс ASD/CDP. Стальные точки
' остаются в исходном сечении и не входят в разность бетонных квадратур.
' Не ищет равновесие, не подтверждает прочность и не заменяет повторное решение после уточнения.

Private Const HALF_STEP As Double = 0.001
Private mSample As CCoupledElasticState
Private mCenter As ICoupledPointResponse, mPlus As ICoupledPointResponse, mMinus As ICoupledPointResponse
Private mReady As Boolean
Private Type THistoryDoubleValue
    value As Double
End Type
Private Type THistoryDoubleParts
    low As Long
    high As Long
End Type
Private mCachePrefix As Boolean, mCachedFields As Collection, mCachedValues() As Double
Private mNativeCenter As CCoupledConcreteResponse, mNativePlus As CCoupledConcreteResponse, mNativeMinus As CCoupledConcreteResponse
Private mCenterSnapshot As CCoupledConcreteStateSnapshot, mPlusSnapshot As CCoupledConcreteStateSnapshot, mMinusSnapshot As CCoupledConcreteStateSnapshot
Private mReplayedStates As Long, mRestoredStates As Long
Private Const MAXIMUM_CACHED_STATES As Long = 128


' Закрепляет контрольную проекцию и выделенные ей материальные станции; совместное использование с решателем запрещено.
Friend Sub Initialize(ByVal sample As CCoupledElasticState, ByVal center As ICoupledPointResponse, _
        ByVal plus As ICoupledPointResponse, ByVal minus As ICoupledPointResponse, _
        Optional ByVal cacheExactPrefix As Boolean = False)
    If mReady Then Err.Raise 5, "CCoupledHistoryIntegrand", "Для другой контрольной проекции создайте новый интегрант."
    If sample Is Nothing Then Err.Raise 5, "CCoupledHistoryIntegrand", "Подготовьте контрольные точки интегрирования."
    If Not sample.IsIntegrationProbe Then Err.Raise 5, "CCoupledHistoryIntegrand", "Передайте выделенную контрольную проекцию интегрирования."
    If center Is Nothing Then Err.Raise 5, "CCoupledHistoryIntegrand", "Не задан центральный закон контрольных точек."
    If plus Is Nothing Then Err.Raise 5, "CCoupledHistoryIntegrand", "Не задан закон положительной материальной станции."
    If minus Is Nothing Then Err.Raise 5, "CCoupledHistoryIntegrand", "Не задан закон отрицательной материальной станции."
    If center Is plus Or center Is minus Or plus Is minus Then _
        Err.Raise 5, "CCoupledHistoryIntegrand", "Материальные станции должны иметь независимые истории."
    Set mSample = sample: Set mCenter = center: Set mPlus = plus: Set mMinus = minus
    If cacheExactPrefix And TypeOf center Is CCoupledConcreteResponse And TypeOf plus Is CCoupledConcreteResponse And TypeOf minus Is CCoupledConcreteResponse Then
        Set mNativeCenter = center: Set mNativePlus = plus: Set mNativeMinus = minus: mCachePrefix = True
    End If
    mReady = True
End Sub

' Возвращает матрицу «состояние ? уравнения и шесть усилий» в МПа для всей ненагруженной предыстории.
' При отказе точки результат не выдаётся; кэш сбрасывается. Совпавший префикс восстанавливается только из собственных снимков.
Friend Function EvaluateHistory(ByVal history As Collection, Optional ByVal budget As CCoupledWallBudget = Nothing) As Double()
    If Not mReady Then Err.Raise 5, "CCoupledHistoryIntegrand", "Подготовьте интегрант контрольных точек."
    If history Is Nothing Then Err.Raise 5, "CCoupledHistoryIntegrand", "Передайте полную историю полей."
    If history.count = 0 Then Err.Raise 5, "CCoupledHistoryIntegrand", "История полей не может быть пустой."
    On Error GoTo Failed
    Dim state As Long, point As Long, component As Long, field() As Double
    Dim output() As Double, residual() As Double, values() As Double
    Dim external() As Double, unusedMatrix() As Double, resultants(1 To 6) As Double
    Dim strain(1 To 6) As Double, slope(1 To 6) As Double
    Dim positive(1 To 6) As Double, negative(1 To 6) As Double
    Dim stress(1 To 6) As Double, plusStress(1 To 6) As Double, minusStress(1 To 6) As Double, gradient(1 To 6) As Double
    Dim unusedTangent(1 To 6, 1 To 6) As Double
    If Not budget Is Nothing Then budget.RequireAvailable
    ReDim external(1 To mSample.DegreeCount)
    ReDim output(1 To history.count, 1 To mSample.DegreeCount + 6)
    Dim prefix As Long: prefix = RestoreExactPrefix(history, output)
    If prefix = 0 Then mCenter.ClearHistory: mPlus.ClearHistory: mMinus.ClearHistory
    For state = prefix + 1 To history.count
        If Not budget Is Nothing Then budget.RequireAvailable
        field = history(state)
        If LBound(field) <> 1 Or UBound(field) <> mSample.DegreeCount Then _
            Err.Raise 5, "CCoupledHistoryIntegrand", "Число компонент поля не совпадает с исходным базисом. Состояние: " & CStr(state) & "."
        mSample.StartEquations field, external, residual, unusedMatrix, False
        For component = 1 To 6: resultants(component) = 0#: Next component
        For point = 1 To mSample.pointCount
            If point Mod 32 = 1 Then
                If Not budget Is Nothing Then budget.RequireAvailable
            End If
            mSample.PointStrain point, field, strain
            mSample.AxialGradientAtPoint point, field, slope
            For component = 1 To 6
                positive(component) = strain(component) + HALF_STEP * slope(component)
                negative(component) = strain(component) - HALF_STEP * slope(component)
            Next component
            EvaluateStation mCenter, point, strain, stress, unusedTangent, state
            EvaluateStation mPlus, point, positive, plusStress, unusedTangent, state
            EvaluateStation mMinus, point, negative, minusStress, unusedTangent, state
            For component = 1 To 6
                gradient(component) = (plusStress(component) - minusStress(component)) / (2# * HALF_STEP)
            Next component
            mSample.AddSpatialPointEquilibrium point, stress, unusedTangent, gradient, unusedTangent, unusedTangent, _
                residual, unusedMatrix, False, resultants
        Next point
        mCenter.AcceptTrial: mPlus.AcceptTrial: mMinus.AcceptTrial
        mSample.CopyNormalizedIntegrationValues residual, resultants, values
        For component = 1 To UBound(values): output(state, component) = values(component): Next component
        mReplayedStates = mReplayedStates + 1
    Next state
    RememberExactPrefix history, output
    If Not budget Is Nothing Then budget.RequireAvailable
    EvaluateHistory = output
    Exit Function
Failed:
    Dim number As Long, sourceName As String, reason As String
    number = Err.number: sourceName = Err.source: reason = Err.description
    InvalidateExactPrefix
    Err.Raise number, sourceName, reason
End Function

' Проверяет материальную пробу до общего принятия всех точек и сохраняет конкретную причину отказа.
Private Sub EvaluateStation(ByVal response As ICoupledPointResponse, ByVal point As Long, ByRef strain() As Double, _
        ByRef stress() As Double, ByRef tangent() As Double, ByVal state As Long)
    Dim failure As ESolverFailureCode
    failure = response.EvaluatePoint(point, strain, stress, tangent, ctmStressOnly, True)
    If failure <> sfcNone Then Err.Raise vbObjectError + 1871, "CCoupledHistoryIntegrand", _
        "Не удалось воспроизвести материал контрольной точки. Состояние: " & CStr(state) & _
        "; точка: " & CStr(point) & "; код: " & CStr(failure) & "."
End Sub



' Восстанавливает только целый побитово совпадающий префикс той же истории и той же подготовки.
' Смена раннего поля, обрезание истории или редакции любого материала требуют полного повторного расчёта.
Private Function RestoreExactPrefix(ByVal history As Collection, ByRef output() As Double) As Long
    If Not mCachePrefix Or mCachedFields Is Nothing Then Exit Function
    If history.count < mCachedFields.count Then InvalidateExactPrefix: Exit Function
    If Not mNativeCenter.CanRestoreAcceptedHistory(mCenterSnapshot) Or _
            Not mNativePlus.CanRestoreAcceptedHistory(mPlusSnapshot) Or _
            Not mNativeMinus.CanRestoreAcceptedHistory(mMinusSnapshot) Then InvalidateExactPrefix: Exit Function
    Dim state As Long, degree As Long, a() As Double, b() As Double
    For state = 1 To mCachedFields.count
        a = history(state): b = mCachedFields(state)
        If LBound(a) <> 1 Or UBound(a) <> mSample.DegreeCount Then InvalidateExactPrefix: Exit Function
        For degree = 1 To mSample.DegreeCount
            If Not SameHistoryValue(a(degree), b(degree)) Then InvalidateExactPrefix: Exit Function
        Next degree
    Next state
    mNativeCenter.RestoreAcceptedHistory mCenterSnapshot
    mNativePlus.RestoreAcceptedHistory mPlusSnapshot
    mNativeMinus.RestoreAcceptedHistory mMinusSnapshot
    For state = 1 To mCachedFields.count
        For degree = 1 To mSample.DegreeCount + 6: output(state, degree) = mCachedValues(state, degree): Next degree
    Next state
    RestoreExactPrefix = mCachedFields.count: mRestoredStates = mRestoredStates + mCachedFields.count
End Function

' Публикует снимки, поля и интегралы только после полного успешного воспроизведения всего запрошенного пути.
Private Sub RememberExactPrefix(ByVal history As Collection, ByRef output() As Double)
    If Not mCachePrefix Then Exit Sub
    If history.count > MAXIMUM_CACHED_STATES Then InvalidateExactPrefix: Exit Sub
    Dim center As CCoupledConcreteStateSnapshot, plus As CCoupledConcreteStateSnapshot, minus As CCoupledConcreteStateSnapshot
    Set center = mNativeCenter.CaptureAcceptedHistory
    Set plus = mNativePlus.CaptureAcceptedHistory: Set minus = mNativeMinus.CaptureAcceptedHistory
    Dim fields As New Collection, state As Long, field() As Double
    For state = 1 To history.count: field = history(state): fields.Add field: Next state
    Dim values() As Double: values = output
    Set mCenterSnapshot = center: Set mPlusSnapshot = plus: Set mMinusSnapshot = minus
    Set mCachedFields = fields: mCachedValues = values
End Sub

' Освобождает только копии кэша; следующий вызов начинает материальные станции с нуля.
Private Sub InvalidateExactPrefix()
    Set mCachedFields = Nothing: Erase mCachedValues
    Set mCenterSnapshot = Nothing: Set mPlusSnapshot = Nothing: Set mMinusSnapshot = Nothing
End Sub

' Возвращает число действительно воспроизведённых состояний, включая завершённую часть последующего отказавшего вызова.
Friend Property Get ReplayedStateCount() As Long
    ReplayedStateCount = mReplayedStates
End Property

' Возвращает число состояний восстановленного точного префикса, а не число пропущенных контрольных проверок.
Friend Property Get RestoredStateCount() As Long
    RestoredStateCount = mRestoredStates
End Property

' Сравнивает все биты компонент поля, включая знак нуля, без округления и численного допуска.
Private Function SameHistoryValue(ByVal first As Double, ByVal second As Double) As Boolean
    Dim a As THistoryDoubleValue, b As THistoryDoubleValue, pa As THistoryDoubleParts, pb As THistoryDoubleParts
    a.value = first: b.value = second: LSet pa = a: LSet pb = b
    SameHistoryValue = (pa.low = pb.low And pa.high = pb.high)
End Function


