VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledIntegrationContextCache"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Ограниченная подготовка контрольных интегрантов одной квадратурной попытки
' ==========================================================================
' Повторно использует точные геометрические операторы и выделенные материальные объекты.
' Точный префикс хранится собственными копиями; изменённая история полностью воспроизводится с нуля.
' Объект принадлежит одному неизменному source/material; между попытками не передаётся.
Private Type TDoubleValue
    value As Double
End Type
Private Type TDoubleParts
    low As Long
    high As Long
End Type
Private mSource As CCoupledElasticState, mMaterial As CCoupledConcreteResponse
Private mIntegrands As Object, mPointCounts As Object
Private mMaximumPoints As Long, mRetainedPoints As Long, mPrepared As Long, mReused As Long
Private mReady As Boolean, mBusy As Boolean
Private mMaterialRevision As Long, mCachePrefix As Boolean
Private mReplayedStates As Long, mRestoredStates As Long

' Закрепляет владельцев одной подготовки; нулевой лимит отключает удержание контрольных объектов.
Friend Sub Initialize(ByVal source As CCoupledElasticState, ByVal material As CCoupledConcreteResponse, _
        Optional ByVal maximumStoredPoints As Long = 4096, Optional ByVal cacheExactPrefix As Boolean = True)
    If mReady Then Err.Raise 5, "CCoupledIntegrationContextCache", "Для другой попытки создайте отдельную подготовку контрольных точек."
    If source Is Nothing Or material Is Nothing Or maximumStoredPoints < 0 Then _
        Err.Raise 5, "CCoupledIntegrationContextCache", "Передайте неизменный базис, закон материала и неотрицательный предел памяти."
    Set mSource = source: Set mMaterial = material: mMaximumPoints = maximumStoredPoints
    mMaterialRevision = material.ConfigurationRevision: mCachePrefix = cacheExactPrefix
    Set mIntegrands = CreateObject("Scripting.Dictionary"): Set mPointCounts = CreateObject("Scripting.Dictionary")
    mReady = True
End Sub

' Не допускает применения подготовленных объектов к другому базису или закону материала.
Friend Sub RequireCompatible(ByVal source As CCoupledElasticState, ByVal material As CCoupledConcreteResponse)
    If Not mReady Then Err.Raise 5, "CCoupledIntegrationContextCache", "Подготовьте владельцев контрольных интегрантов."
    If Not source Is mSource Or Not material Is mMaterial Then _
        Err.Raise 5, "CCoupledIntegrationContextCache", "Подготовка контрольных точек относится к другому базису или материалу."
End Sub

' Выдаёт полный проверенный интеграл; точный префикс восстанавливается только при совпадении всех полей и параметров.
Friend Function EvaluateHistory(ByRef bounds() As Double, ByVal orderX As Long, ByVal orderY As Long, _
        ByVal history As Collection, ByRef points As Long, Optional ByVal budget As CCoupledWallBudget = Nothing) As Double()
    If Not mReady Or mBusy Then Err.Raise 5, "CCoupledIntegrationContextCache", "Контрольная подготовка не готова или уже используется."
    If history Is Nothing Then Err.Raise 5, "CCoupledIntegrationContextCache", "Передайте полную историю полей."
    If history.count = 0 Then Err.Raise 5, "CCoupledIntegrationContextCache", "История полей не может быть пустой."
    On Error GoTo Failed
    mBusy = True
    If Not budget Is Nothing Then budget.RequireAvailable
    If mMaterial.ConfigurationRevision <> mMaterialRevision Then
        Set mIntegrands = CreateObject("Scripting.Dictionary"): Set mPointCounts = CreateObject("Scripting.Dictionary")
        mRetainedPoints = 0: mMaterialRevision = mMaterial.ConfigurationRevision
    End If
    Dim key As String, index As Long
    For index = 1 To 4: key = key & DoubleKey(bounds(index)): Next index
    key = key & ":" & CStr(orderX) & ":" & CStr(orderY)
    Dim integrand As CCoupledHistoryIntegrand
    If mIntegrands.Exists(key) Then
        Set integrand = mIntegrands.item(key): points = CLng(mPointCounts.item(key)): mReused = mReused + 1
    Else
        Dim sample As CCoupledElasticState
        Set sample = mSource.CreateCellIntegrationProbe(bounds(1), bounds(2), bounds(3), bounds(4), orderX, orderY)
        mPrepared = mPrepared + 1
        If sample Is Nothing Then
            points = 0
            Dim emptyResult() As Double: ReDim emptyResult(1 To history.count, 1 To mSource.DegreeCount + 6)
            EvaluateHistory = emptyResult: mBusy = False: Exit Function
        End If
        points = sample.pointCount
        Dim center As CCoupledConcreteResponse, plus As CCoupledConcreteResponse, minus As CCoupledConcreteResponse
        Set center = mMaterial.CreateFreshResponse(points)
        Set plus = mMaterial.CreateFreshResponse(points): Set minus = mMaterial.CreateFreshResponse(points)
        Set integrand = New CCoupledHistoryIntegrand
        integrand.Initialize sample, center, plus, minus, mCachePrefix And points <= mMaximumPoints - mRetainedPoints
        If points <= mMaximumPoints - mRetainedPoints Then
            mIntegrands.Add key, integrand: mPointCounts.Add key, points: mRetainedPoints = mRetainedPoints + points
        End If
    End If
    Dim beforeReplay As Long, beforeRestore As Long
    beforeReplay = integrand.ReplayedStateCount: beforeRestore = integrand.RestoredStateCount
    EvaluateHistory = integrand.EvaluateHistory(history, budget)
    mReplayedStates = mReplayedStates + integrand.ReplayedStateCount - beforeReplay
    mRestoredStates = mRestoredStates + integrand.RestoredStateCount - beforeRestore
    mBusy = False
    Exit Function
Failed:
    Dim number As Long, sourceName As String, reason As String
    number = Err.number: sourceName = Err.source: reason = Err.description
    mBusy = False
    Err.Raise number, sourceName, reason
End Function

' Возвращает число удержанных точек; это ограничение памяти, не число силовых точек решения.
Friend Property Get RetainedPointCount() As Long
    RetainedPointCount = mRetainedPoints
End Property

' Возвращает число реально созданных контрольных проекций, включая не удержанные по лимиту памяти.
Friend Property Get PreparationCount() As Long
    PreparationCount = mPrepared
End Property

' Возвращает число повторных использований подготовки без повторного использования результатов материалов.
Friend Property Get ReuseCount() As Long
    ReuseCount = mReused
End Property

' Сохраняет все биты границы, включая знак нуля; округлённые ключи недопустимы.
Private Function DoubleKey(ByVal value As Double) As String
    Dim original As TDoubleValue, parts As TDoubleParts
    original.value = value: LSet parts = original
    DoubleKey = right$("00000000" & Hex$(parts.high), 8) & right$("00000000" & Hex$(parts.low), 8)
End Function

' Число воспроизведённых состояний в завершённых вызовах контроля; размеры квадратуры не суммирует.
Friend Property Get ReplayedStateCount() As Long
    ReplayedStateCount = mReplayedStates
End Property

' Число восстановленных состояний точного префикса в завершённых вызовах контроля.
Friend Property Get RestoredStateCount() As Long
    RestoredStateCount = mRestoredStates
End Property


