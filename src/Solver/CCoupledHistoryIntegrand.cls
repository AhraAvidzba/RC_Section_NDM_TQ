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
Private Const CHECKPOINT_COUNT As Long = 8
Private Const CHECKPOINT_STRIDE As Long = 4
Private mCachePrefix As Boolean, mCheckpointFields(1 To CHECKPOINT_COUNT) As Collection
Private mCheckpointValues(1 To CHECKPOINT_COUNT) As Variant, mCheckpointCursor As Long
Private mNativeCenter As CCoupledConcreteResponse, mNativePlus As CCoupledConcreteResponse, mNativeMinus As CCoupledConcreteResponse
Private mCenterSnapshot(1 To CHECKPOINT_COUNT) As CCoupledConcreteStateSnapshot
Private mPlusSnapshot(1 To CHECKPOINT_COUNT) As CCoupledConcreteStateSnapshot
Private mMinusSnapshot(1 To CHECKPOINT_COUNT) As CCoupledConcreteStateSnapshot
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
' При отказе точки кэш сбрасывается. Совпавший префикс берётся только из собственных снимков.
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
        If state < history.count And state Mod CHECKPOINT_STRIDE = 0 Then RememberExactPrefix history, output, state
    Next state
    If prefix < history.count Then RememberExactPrefix history, output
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



' Ищет самый длинный сохранённый побитово совпадающий префикс той же подготовки.
Private Function RestoreExactPrefix(ByVal history As Collection, ByRef output() As Double) As Long
    If Not mCachePrefix Then Exit Function
    Dim slot As Long, selected As Long, known As Long, count As Long
    For slot = 1 To CHECKPOINT_COUNT
        If Not mCheckpointFields(slot) Is Nothing Then
            count = mCheckpointFields(slot).count
            If count > history.count Then count = history.count
            If count > known And count <= history.count Then
                If MatchesCheckpoint(history, mCheckpointFields(slot), count) Then
                    If mNativeCenter.CanRestoreAcceptedHistory(mCenterSnapshot(slot)) And _
                            mNativePlus.CanRestoreAcceptedHistory(mPlusSnapshot(slot)) And _
                            mNativeMinus.CanRestoreAcceptedHistory(mMinusSnapshot(slot)) Then
                        selected = slot: known = count
                    End If
                End If
            End If
        End If
    Next slot
    If selected = 0 Then Exit Function
    If known < history.count Then
        mNativeCenter.RestoreAcceptedHistory mCenterSnapshot(selected)
        mNativePlus.RestoreAcceptedHistory mPlusSnapshot(selected)
        mNativeMinus.RestoreAcceptedHistory mMinusSnapshot(selected)
    End If
    Dim state As Long, degree As Long, values() As Double
    values = mCheckpointValues(selected)
    For degree = 1 To UBound(values, 2)
        For state = 1 To known: output(state, degree) = values(state, degree): Next state
    Next degree
    RestoreExactPrefix = known: mRestoredStates = mRestoredStates + known
End Function

' Сопоставляет полные поля, в том числе знак нуля, без округления.
Private Function MatchesCheckpoint(ByVal history As Collection, ByVal saved As Collection, ByVal count As Long) As Boolean
    Dim state As Long, degree As Long, a() As Double, b() As Double
    For state = 1 To count
        a = history(state): b = saved(state)
        If LBound(a) <> 1 Or UBound(a) <> mSample.DegreeCount Then Exit Function
        For degree = 1 To mSample.DegreeCount
            If Not SameHistoryValue(a(degree), b(degree)) Then Exit Function
        Next degree
    Next state
    MatchesCheckpoint = True
End Function

' Публикует независимый снимок целой успешно вычисленной истории и ограничивает число сохранённых ветвей.
Private Sub RememberExactPrefix(ByVal history As Collection, ByRef output() As Double, _
        Optional ByVal savedCount As Long = 0)
    If savedCount = 0 Then savedCount = history.count
    If Not mCachePrefix Or history.count > MAXIMUM_CACHED_STATES Then Exit Sub
    Dim center As CCoupledConcreteStateSnapshot, plus As CCoupledConcreteStateSnapshot, minus As CCoupledConcreteStateSnapshot
    Set center = mNativeCenter.CaptureAcceptedHistory
    Set plus = mNativePlus.CaptureAcceptedHistory: Set minus = mNativeMinus.CaptureAcceptedHistory
    Dim fields As New Collection, state As Long, field() As Double
    For state = 1 To savedCount: field = history(state): fields.Add field: Next state
    mCheckpointCursor = mCheckpointCursor Mod CHECKPOINT_COUNT + 1
    Set mCenterSnapshot(mCheckpointCursor) = center
    Set mPlusSnapshot(mCheckpointCursor) = plus: Set mMinusSnapshot(mCheckpointCursor) = minus
    Set mCheckpointFields(mCheckpointCursor) = fields: mCheckpointValues(mCheckpointCursor) = output
End Sub

' Освобождает копии контрольных историй после незавершившегося воспроизведения.
Private Sub InvalidateExactPrefix()
    Erase mCheckpointFields: Erase mCheckpointValues
    Erase mCenterSnapshot: Erase mPlusSnapshot: Erase mMinusSnapshot
    mCheckpointCursor = 0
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


