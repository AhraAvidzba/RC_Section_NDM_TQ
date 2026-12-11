VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledQuadratureProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Контроль квадратуры на принятых шагах нагружения
' ==========================================================================
' Не меняет операторы внутри итерации Ньютона. Новый план требует выхода
' в оркестратор и новой независимой ветви с нулевой историей материала.
' Промежуточный индикатор не является проверкой прочности.

Implements ICoupledContinuationProgress
Private mSource As CCoupledElasticState, mMaterial As CCoupledConcreteResponse
Private mGuide As CCoupledIntegrationGuide, mSuggested As CCoupledIntegrationGuide
Private mBudget As CCoupledWallBudget, mExternal As ICoupledContinuationProgress
Private mOffset() As Double, mDirection() As Double
Private mFields As Collection, mTrace As CCoupledLoadTrace, mVerifiedTrace As CCoupledLoadTrace
Private mReachedTrace As CCoupledLoadTrace, mReachedIndex As Long, mReachedFactor As Double
Private mLastAmplitude As Double, mChecks As Long, mRatio As Double, mReason As String
Private mStartedChecks As Long
Private mReady As Boolean, mWithin As Boolean, mPoints As Long
Private mControlSeconds As Double
Private mMinimumAmplitude As Double, mSuggestedVerified As Boolean
Private mPlanningTarget As Double
Private mContexts As CCoupledIntegrationContextCache

' Принимает неизменный контекст одной попытки и общий непродлеваемый бюджет всей операции.
Friend Sub Initialize(ByVal source As CCoupledElasticState, ByVal material As CCoupledConcreteResponse, _
        ByVal path As CLoadPathVector, ByVal guide As CCoupledIntegrationGuide, ByVal budget As CCoupledWallBudget, _
        Optional ByVal external As ICoupledContinuationProgress = Nothing, Optional ByVal minimumCheckAmplitude As Double = 0#, _
        Optional ByVal planningTarget As Double = 0.75)
    If mReady Then Err.Raise 5, "CCoupledQuadratureProgress", "Наблюдатель квадратуры относится к одной попытке решения."
    If source Is Nothing Or material Is Nothing Or path Is Nothing Or guide Is Nothing Or budget Is Nothing Then _
        Err.Raise 5, "CCoupledQuadratureProgress", "Передайте базис, материал, траекторию, план и общий бюджет операции."
    Set mSource = source: Set mMaterial = material: Set mGuide = guide: Set mBudget = budget: Set mExternal = external
    path.components mOffset, mDirection
    If minimumCheckAmplitude <> minimumCheckAmplitude Or minimumCheckAmplitude < 0# Or minimumCheckAmplitude > 1E+100 Then _
        Err.Raise 5, "CCoupledQuadratureProgress", "Порог промежуточного контроля поля должен быть конечным неотрицательным числом."
    mMinimumAmplitude = minimumCheckAmplitude
    If planningTarget <= 0# Or planningTarget > 1# Then Err.Raise 5, "CCoupledQuadratureProgress", "Внутренняя цель уточнения должна быть больше нуля и не больше единицы."
    mPlanningTarget = planningTarget
    Set mContexts = New CCoupledIntegrationContextCache: mContexts.Initialize source, material
    mReachedFactor = -1#
    mReady = True
End Sub

' Сохраняет независимый снимок принятых полей и проверяет существенный рост поля, а не каждую ньютоновскую пробу.
Private Sub ICoupledContinuationProgress_Report(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal meta As CResultMeta)
    SaveHistory fields, trace
    If Not mExternal Is Nothing Then mExternal.report mFields, mTrace, meta
    mBudget.RequireAvailable
    Dim field() As Double, degree As Long, amplitude As Double
    field = mFields(mFields.count)
    For degree = 1 To mSource.DegreeCount - 4: amplitude = GeomMax(amplitude, Abs(field(degree))): Next degree
    If amplitude < mMinimumAmplitude Then Exit Sub ' До прежней амплитуды новый план уже проверен на прежнем пути; весь фактический путь проверяется окончательно.
    If mFields.count < 2 Or amplitude < 0.00005 Then Exit Sub
    If mChecks > 0 Then
        If amplitude < 2# * mLastAmplitude Then Exit Sub
    End If
    CheckHistory
    mLastAmplitude = amplitude
End Sub

' Повторяет обязательную проверку всей окончательной истории, включая заменённый при поиске максимума хвост.
Friend Sub VerifyFinal(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace)
    SaveHistory fields, trace
    CheckHistory
End Sub

' Возвращает новый неизменяемый план только для отдельного повторного решения.
Friend Property Get SuggestedGuide() As CCoupledIntegrationGuide
    Set SuggestedGuide = mSuggested
End Property

' Подтверждает пригодность предложенного плана для всей прежней истории, но не для нового равновесия.
Friend Property Get SuggestedHistoryVerified() As Boolean
    SuggestedHistoryVerified = mSuggestedVerified
End Property

' Подтверждает полную проверенную историю при неизменном фактически использованном плане.
Friend Property Get IsWithinBudget() As Boolean
    IsWithinBudget = mWithin
End Property

' Возвращает фактическое число силовых точек проверенного плана без нулевых граничных весов.
Friend Property Get ForcePointCount() As Long
    ForcePointCount = mPoints
End Property

' Возвращает худший индикатор полной проверенной истории.
Friend Property Get MaximumErrorRatio() As Double
    MaximumErrorRatio = mRatio
End Property

' Возвращает число выполненных контролей, включая окончательный.
Friend Property Get CheckCount() As Long
    CheckCount = mChecks
End Property

' Считает начатые проверки, включая проверку, прерванную общим сроком.
Friend Property Get StartedCheckCount() As Long
    StartedCheckCount = mStartedChecks
End Property

' Возвращает время контроля истории и выбора плана, включая прерванный общий сроком контроль.
Friend Property Get ControlSeconds() As Double
    ControlSeconds = mControlSeconds
End Property

' Возвращает объяснение необходимости уточнения либо неподтверждённой точности.
Friend Property Get ResultComment() As String
    ResultComment = mReason
End Property

' Возвращает последнюю независимую копию истории для сохранения частичного результата при остановке.
Friend Property Get AcceptedFields() As Collection
    Set AcceptedFields = mFields
End Property

' Возвращает параметры той же истории, не заменяя дробную постоянную часть полным загружением.
Friend Property Get acceptedTrace() As CCoupledLoadTrace
    Set acceptedTrace = mTrace
End Property

' Копирует принятые поля до контроля; пробные поля и материальные буферы не передаются.
Private Sub SaveHistory(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace)
    If Not mReady Then Err.Raise 5, "CCoupledQuadratureProgress", "Подготовьте наблюдатель квадратуры."
    If fields Is Nothing Then Err.Raise 5, "CCoupledQuadratureProgress", "Не передана принятая история для контроля квадратуры."
    If trace Is Nothing Then Err.Raise 5, "CCoupledQuadratureProgress", "Не переданы параметры принятой истории."
    If fields.count = 0 Or fields.count <> trace.count Then Err.Raise 5, "CCoupledQuadratureProgress", "Не согласованы поля и параметры принятой истории."
    Set mFields = New Collection
    Dim index As Long, field() As Double
    For index = 1 To fields.count: field = fields(index): mFields.Add field: Next index
    Set mTrace = trace.CopyPrefix(trace.count)
End Sub

' Формирует отдельный силовой бюджет каждого принятого состояния и при необходимости просит оркестратор повторить ветвь.
Private Sub CheckHistory()
    Dim started As Double: started = mBudget.ElapsedSeconds
    mStartedChecks = mStartedChecks + 1
    On Error GoTo interrupted
    CheckHistoryCore
    mControlSeconds = mControlSeconds + mBudget.ElapsedSeconds - started
    Exit Sub
interrupted:
    Dim number As Long, source As String, description As String
    number = Err.number: source = Err.source: description = Err.description
    mControlSeconds = mControlSeconds + mBudget.ElapsedSeconds - started
    Err.Raise number, source, description
End Sub

' Сравнивает полный интеграл без изменения материала основного решателя; новый план требует отдельного решения.
Private Sub CheckHistoryCore()
    mBudget.RequireAvailable: mWithin = False: mSuggestedVerified = False
    Dim budgets() As Double, state As Long, fraction As Double, factor As Double, load(1 To 6) As Double, rhs() As Double
    Dim component As Long, row As Long, magnitude As Double
    ReDim budgets(1 To mFields.count)
    For state = 1 To mFields.count
        mTrace.ReadPoint state, fraction, factor
        For component = 1 To 6: load(component) = fraction * mOffset(component) + factor * mDirection(component): Next component
        mSource.LoadEquations load(1), load(2), load(3), load(4), load(5), load(6), rhs
        magnitude = 0#
        For row = 1 To mSource.DegreeCount - 4: magnitude = GeomMax(magnitude, Abs(rhs(row))): Next row
        budgets(state) = 0.0001 + 0.005 * magnitude
    Next state
    Dim controller As New CCoupledAdaptiveQuadrature
    controller.Initialize mSource, mMaterial, mFields, budgets, 600, 64, 512, mPlanningTarget, mBudget, mContexts
    Dim verified As Boolean: verified = controller.SelectPlan(mGuide)
    mBudget.RequireAvailable
    mSuggestedVerified = verified
    mChecks = mChecks + 1: mRatio = controller.MaximumErrorRatio: mPoints = controller.ForcePointCount
    mReason = controller.ResultComment
    Set mSuggested = controller.ResultGuide
    If mSuggested Is Nothing Then Err.Raise vbObjectError + 1876, "CCoupledQuadratureProgress", mReason
    If Not controller.PlansEqual(mGuide, mSuggested) Then _
        Err.Raise vbObjectError + 1875, "CCoupledQuadratureProgress", "Требуется новая квадратура и повтор равновесия из ненагруженного состояния."
    If Not verified Then Err.Raise vbObjectError + 1876, "CCoupledQuadratureProgress", mReason
    mWithin = True
    Set mVerifiedTrace = mTrace
    TrackVerifiedReach
End Sub

' Сохраняет наибольший множитель, принятый при контроле фактической квадратуры ветви.
Private Sub TrackVerifiedReach()
    Dim index As Long, fraction As Double, factor As Double
    For index = 1 To mVerifiedTrace.count
        mVerifiedTrace.ReadPoint index, fraction, factor
        If fraction = 1# And factor > mReachedFactor Then
            mReachedFactor = factor: mReachedIndex = index
            Set mReachedTrace = mVerifiedTrace
        End If
    Next index
End Sub

' Передаёт проверенную нагрузку вместе с участком траектории, на котором она получена.
Friend Sub KeepVerifiedReach(ByRef factor As Double, ByRef trace As CCoupledLoadTrace)
    If mReachedIndex = 0 Or mReachedFactor <= factor Then Exit Sub
    factor = mReachedFactor
    Set trace = mReachedTrace.CopyPrefix(mReachedIndex)
End Sub

' Возвращает реально проверенную точку полностью приложенного пути в пределах допустимых состояний.
Friend Function VerifiedLowerLambda(ByVal admissibleMaximum As Double) As Double
    VerifiedLowerLambda = -1#
    If mVerifiedTrace Is Nothing Then Exit Function
    Dim i As Long, fraction As Double, factor As Double
    For i = 1 To mVerifiedTrace.Count
        mVerifiedTrace.ReadPoint i, fraction, factor
        If fraction = 1# And factor <= admissibleMaximum Then VerifiedLowerLambda = GeomMax(factor, VerifiedLowerLambda)
    Next i
End Function




