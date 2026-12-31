Attribute VB_Name = "CCoupledLoadContinuation"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' ==========================================================================
' Прослеживание равновесной ветви связанного сечения по усилиям
' ==========================================================================
' Сначала нагружает постоянной частью, затем изменяет lambda. Численный
' отказ уменьшает шаг, не меняя последнее принятое состояние материалов.

Private Const COMPONENT_COUNT As Long = 6
Private Const MIN_STEP_RATIO As Double = 0.015625 ' Не менее 1/64 начального приращения.
Private Const STEP_GROWTH As Double = 1.5 ' Возвращает начальный шаг за несколько удачных подшагов.
Private Const DOUBLE_RELATIVE_ROUNDING As Double = 2.22044604925031E-16 ' Относительный шаг представления Double около единицы.
Private Const TWIST_DEGREE As Long = 4 ' Закручивание, приведённое к габариту сечения.

Private mStepObserver As ICoupledContinuationProgress
Private mSolver As CCoupledNewtonSolver
Private mOffset() As Double, mDirection() As Double
Private mField() As Double, mResultants() As Double, mPreviousField() As Double
Private mHasOffset As Boolean, mHasDirection As Boolean, mHasAccepted As Boolean
Private mOffsetFraction As Double, mLambda As Double
Private mPreviousLambda As Double
Private mPreferDeformationOnStall As Boolean
Private mPreferDeformationAfterInitial As Boolean
Private mNormalizedInitialStep As Boolean
Private mTargetDepartureDetails As String ' Причина выбора первого шага после подтверждённого заданного НДС.
Private mExactTargetRecovery As String ' Способ подтверждения точной конечной нагрузки после численного отказа.
Private mSecantFailure As String ' Причина отказа прогноза для диагностики всей запрошенной ветви.
Private mTwistGuideDetails As String ' Исход вспомогательной пробы, которая не входит в принятую историю.
Private mInitialSteps As Long, mMaxAttempts As Long, mMaxIterations As Long
Private mAbsoluteTolerance As Double, mRelativeTolerance As Double
Private mRejected As Long, mAccepted As Long, mAttempts As Long
Private mMeta As CResultMeta
Private mActiveDeformation As CCoupledDeformationContinuation
Private mTestCapturePeak As Boolean
Private mTestArcProbeRecords As Collection ' ДЛЯ ТЕСТОВ: общий приёмник записей независимых деформационных ветвей.
Private mAcceptedFields As Collection ' Копии полей принятых шагов для восстановления истории в точках вывода.
Private mAcceptedTrace As CCoupledLoadTrace
Private mDirectSteel As CCoupledReinforcedResponse ' Чтение границы стали на точной силовой цели.
Private mDirectTarget As Double
Private mDirectSteelDetails As String
Private mDirectSteelUncertainty As ECoupledSteelUncertainty
Private mReinforcement As CCoupledReinforcedResponse ' Контроль предельных деформаций включается при поиске.
Private mLimitTolerance As Double
Private mNextIncrement As Double, mResumeMaximum As Double ' Следующий шаг при передаче НДС в середине силовой ветви.
Private mSearchAccuracy As CCoupledSearchAccuracy
Private mHasMaterialLimit As Boolean, mMaterialLimitOnOffset As Boolean
Private mMaterialLimitLow As Double, mMaterialLimitHigh As Double
Private mMaterialLimitKind As ECoupledPhysicalLimitKind
Private mMaterialLimitPoint As Long ' Материальная точка, определившая численно уточнённую верхнюю границу.
Private mLimitFields As Collection
Private mLimitResultants() As Double
Private mLimitTrace As CCoupledLoadTrace

' Начинает новое независимое сочетание. Копирует траекторию и обнуляет
' материалы, чтобы результат не зависел от предыдущей строки таблицы.
Friend Sub Initialize(ByVal solver As CCoupledNewtonSolver, ByVal path As CLoadPathVector, _
        ByVal initialSteps As Long, ByVal maxAttempts As Long, ByVal maxIterations As Long, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, Optional ByVal saveAcceptedFields As Boolean = False)
    If solver Is Nothing Or path Is Nothing Then _
        Err.Raise 5, "CCoupledLoadContinuation", "Для прослеживания ветви передайте решатель и траекторию."
    If initialSteps < 1 Or maxAttempts < 1 Or maxIterations < 1 Or absoluteTolerance <= 0# Or relativeTolerance <= 0# Then _
        Err.Raise 5, "CCoupledLoadContinuation", "Количество шагов, итераций и допуски должны быть положительными."
    Set mSolver = solver
    Set mStepObserver = Nothing
    Set mTestArcProbeRecords = Nothing: mTestCapturePeak = False
    path.components mOffset, mDirection
    Dim i As Long
    mHasOffset = False: mHasDirection = False
    For i = 1 To COMPONENT_COUNT
        If mOffset(i) <> 0# Then mHasOffset = True
        If mDirection(i) <> 0# Then mHasDirection = True
    Next i
    mInitialSteps = initialSteps: mMaxAttempts = maxAttempts: mMaxIterations = maxIterations
    mAbsoluteTolerance = absoluteTolerance: mRelativeTolerance = relativeTolerance
    mOffsetFraction = 0#: mLambda = 0#: mPreviousLambda = -1#: mHasAccepted = False
    mPreferDeformationOnStall = False: mPreferDeformationAfterInitial = False: mNormalizedInitialStep = False
    mTargetDepartureDetails = vbNullString
    Set mReinforcement = Nothing: Set mDirectSteel = Nothing
    mHasMaterialLimit = False: mMaterialLimitOnOffset = False
    mMaterialLimitPoint = 0: mMaterialLimitKind = cplNone
    Set mSearchAccuracy = Nothing
    mNextIncrement = 0#: mResumeMaximum = 0#
    Set mLimitFields = Nothing: Erase mLimitResultants
    Erase mField: Erase mResultants: Erase mPreviousField
    Set mAcceptedFields = Nothing: Set mAcceptedTrace = Nothing: Set mLimitTrace = Nothing
    If saveAcceptedFields Then
        Set mAcceptedFields = New Collection
        Set mAcceptedTrace = New CCoupledLoadTrace
    End If
    Set mMeta = New CResultMeta
    mSolver.ResetHistory
End Sub

' Ищет первое пересечение принятого ограничения материала на свежей
' траектории. Всегда проверяет расчётное lambda = 1, если оно в диапазоне.
' Достигнутая численная или заданная граница отдельно хранится в ResultMeta.
Friend Sub TraceMaterialLimit(ByVal reinforcement As CCoupledReinforcedResponse, _
        ByVal initialLambda As Double, ByVal maximumLambda As Double, ByVal LambdaTolerance As Double, _
        Optional ByVal preferDeformationOnStall As Boolean = False, Optional ByVal preferDeformationAfterInitial As Boolean = False, _
        Optional ByVal normalizeInitialStep As Boolean = False, Optional ByVal searchAccuracy As CCoupledSearchAccuracy = Nothing, _
        Optional ByVal captureTarget As Boolean = False)
    If reinforcement Is Nothing Or mHasAccepted Or initialLambda <= 0# Or maximumLambda <= 0# Or LambdaTolerance <= 0# Then _
        Err.Raise 5, "CCoupledLoadContinuation", "Для поиска предела передайте свежую ветвь и положительные настройки Capacity."
    Set mReinforcement = reinforcement
    mLimitTolerance = LambdaTolerance
    If searchAccuracy Is Nothing Then
        Set mSearchAccuracy = New CCoupledSearchAccuracy: mSearchAccuracy.Initialize LambdaTolerance
    Else
        Set mSearchAccuracy = searchAccuracy
    End If
    mPreferDeformationOnStall = preferDeformationOnStall: mPreferDeformationAfterInitial = preferDeformationAfterInitial
    mNormalizedInitialStep = normalizeInitialStep
    If Not mHasDirection Then
        If advance(0#) Then mMeta.SetResult rsNotApplicable, rcNotApplicable, rkCapacity, _
            "Выбранный путь не изменяет усилия. Задайте путь с ненулевой переменной частью."
        Exit Sub
    End If

    Dim increment As Double
    increment = LowerOf(initialLambda, 1#)
    If preferDeformationAfterInitial And normalizeInitialStep Then increment = mSolver.InitialVariableIncrement(mDirection, increment)
    If captureTarget Then mResumeMaximum = maximumLambda
    FollowCapacitySteps increment, maximumLambda, captureTarget
End Sub

' Возвращает управление на точной цели только после приёмки поля и проверки обеих групп стали.
' При продолжении сохраняет шаг, предыдущую секущую и все внутренние переменные материалов.
Private Sub FollowCapacitySteps(ByVal increment As Double, ByVal maximumLambda As Double, ByVal captureTarget As Boolean)
    Dim target As Double, boundary As Double
    Do
        boundary = maximumLambda
        If mLambda < 1# Then boundary = LowerOf(boundary, 1#)
        target = boundary
        If increment < boundary - mLambda Then target = mLambda + increment
        If target <= mLambda Then
            mMeta.SetSolverFailure sfcNumericalFailure, rkCapacity, _
                "Приращение меньше точности представления множителя.", True
            Exit Sub
        End If
        If captureTarget Then mNextIncrement = increment
        If captureTarget And target = 1# And target < maximumLambda Then
            If Not advance(target, mReinforcement) Then Exit Sub
        Else
            If Not advance(target) Then Exit Sub
        End If
        If mPreferDeformationAfterInitial And target < maximumLambda Then
            If SavedFieldCount >= 2 And PreviousAcceptedLambda < mLambda Then
                mMeta.SetResult rsNumericalFailure, rcNumericalFailure, rkCapacity, _
                    "Начальная силовая точка подтверждена; поиск продолжается при управлении деформацией.", ProgressDetails()
                Exit Sub
            End If
        End If
        If target = maximumLambda Then Exit Do
        If increment < maximumLambda / STEP_GROWTH Then increment = increment * STEP_GROWTH
        If captureTarget And target = 1# Then
            mNextIncrement = increment: mResumeMaximum = maximumLambda
            Exit Sub
        End If
    Loop
    mMeta.SetResult rsNumericalFailure, rcSearchBoundReached, rkCapacity, _
        "Достигнута граница Capacity.MaxLambda. Предельная деформация арматуры на пройденном участке не достигнута."
    mMeta.diagnosticDetails = ProgressDetails()
End Sub

' Признак включает интервал, пока не отделённый от единицы. Продолжать за ним нельзя.
Friend Property Get HasMaterialBoundary() As Boolean
    HasMaterialBoundary = mHasMaterialLimit
End Property

' При выходе на заданную нагрузку под управлением полем повторяет точную силовую пробу
' из последнего равновесия. Смена направления допустима только после проверки обеих групп стали.
Friend Function AcceptDesignFromField(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByRef seed As Variant) As Boolean
    If mNextIncrement <= 0# Or mResumeMaximum <= 1# Or mHasMaterialLimit Or mLambda >= 1# Then _
        Err.Raise 5, "CCoupledLoadContinuation", "Недопустимый переход к заданной нагрузке."
    If fields.Count <> trace.Count Or fields.Count < 2 Then Err.Raise 5, , "Поля пропорциональной ветви не согласованы."
    Dim fraction As Double, factor As Double
    trace.ReadPoint trace.Count, fraction, factor
    If fraction <> 1# Or factor >= 1# Then Err.Raise 5, , "Заданная нагрузка уже пройдена."
    Set mDirectSteel = mReinforcement: mDirectTarget = 1#
    If Not TryEquilibrium(1#, False, seed) Then Exit Function
    If mSolver.GoverningMaterialUse(False) > 1# Or mSolver.CandidateEquilibriumUse(mAbsoluteTolerance, mRelativeTolerance) > 1# Then
        mSolver.DiscardStep
        Exit Function
    End If
    Set mAcceptedFields = fields: Set mAcceptedTrace = trace
    mLambda = factor
    SaveCandidate 1#, False
    mLambda = 1#
    mMeta.SetResult rsSuccess, rcNone, rkDirectState, vbNullString, ProgressDetails() & " Заданное НДС восстановлено по полю."
    AcceptDesignFromField = True
End Function

' Переводит принятую пропорциональную историю в координаты выбранного пути.
' Даже при последующем падении lambda ниже единицы постоянная часть остаётся приложенной.
Friend Sub SelectPathAtTarget(ByVal path As CLoadPathVector)
    If Not HasTargetCheckpoint Then Err.Raise 5, "CCoupledLoadContinuation", "Для смены пути требуется принятое заданное НДС."
    Dim i As Long, factor As Double, fraction As Double, history As New CCoupledLoadTrace
    For i = 1 To mAcceptedTrace.Count
        mAcceptedTrace.ReadPoint i, fraction, factor
        If fraction <> 1# Or factor < 0# Or factor > 1# Then Err.Raise 5, "CCoupledLoadContinuation", "Неверная история нагружения до смены пути."
        history.Add factor, factor
    Next i
    Set mAcceptedTrace = history
    path.Components mOffset, mDirection
    mHasOffset = False: mHasDirection = False
    For i = 1 To COMPONENT_COUNT
        If mOffset(i) <> 0# Then mHasOffset = True
        If mDirection(i) <> 0# Then mHasDirection = True
    Next i
    If Not mHasDirection Then Err.Raise 5, "CCoupledLoadContinuation", "Нет переменной нагрузки после заданной точки."
    If mHasOffset Then mPreviousLambda = -1# ' Через излом направления секущая не продолжается.
End Sub

' Снимок цели действителен только между остановкой в lambda = 1 и продолжением той же ветви.
Friend Property Get HasTargetCheckpoint() As Boolean
    HasTargetCheckpoint = (mNextIncrement > 0# And mLambda = 1# And mOffsetFraction = 1#)
End Property

' Возобновляет силовой участок на принятой истории. При повороте более 45° строит новую секущую по одному нормированному шагу.
Friend Sub ContinueAfterTarget(Optional ByVal fieldStart As Double = 0#, Optional ByVal directionLimitedStart As Double = 0#)
    If Not HasTargetCheckpoint Then Err.Raise 5, "CCoupledLoadContinuation", "Нет принятой точки для продолжения поиска."
    Dim increment As Double: increment = mNextIncrement
    mNextIncrement = 0#
    If directionLimitedStart > 0# And mHasOffset Then
        Dim turnCosine As Double: turnCosine = mSolver.TargetLoadTurnCosine(mOffset, mDirection)
        If turnCosine < Sqr(0.5) Then fieldStart = directionLimitedStart
        mTargetDepartureDetails = "Косинус поворота нагрузки при lambda = 1: " & CStr(turnCosine) & "."
    End If
    If fieldStart > 0# Then
        ' Секущая начинается с полностью приложенной нагрузки и одного шага вдоль выбранного пути.
        increment = mSolver.InitialVariableIncrement(mDirection, LowerOf(increment, fieldStart))
        mPreferDeformationAfterInitial = True
        mNormalizedInitialStep = True
        mTargetDepartureDetails = mTargetDepartureDetails & " Нормированный начальный силовой интервал: " & CStr(increment) & "."
    End If
    FollowCapacitySteps increment, mResumeMaximum, False
End Sub

' Показывает, какой вид первой силовой пары использован, чтобы независимый повтор мог проверить другой старт.
Friend Property Get NormalizedDeparture() As Boolean
    NormalizedDeparture = mNormalizedInitialStep
End Property

' Возвращает измерение поворота и фактически выбранный силовой интервал для пошагового отчёта.
Friend Property Get TargetDepartureDetails() As String
    TargetDepartureDetails = Trim$(mTargetDepartureDetails)
End Property

' Начинает деформационный поиск от конца подтверждённой силовой ветви
' после численного отказа. Техническая конечная граница уже является исходом.
Friend Function ContinueByDeformation(ByVal maximumLambda As Double, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing, Optional ByVal independentStartAvailable As Boolean = False, _
        Optional ByRef governingLower As Double = 0#, Optional ByVal analysis As CCoupledSectionAnalysis = Nothing, _
        Optional ByVal spec As CMaterialModelSpec = Nothing) As CCoupledDeformationContinuation
    If mMeta.InternalStatus <> rsNumericalFailure Or mMeta.ResultCode = rcSearchBoundReached Then Exit Function
    If mHasMaterialLimit Or Not HasAcceptedVariableState Or SavedFieldCount < 2 Or PreviousAcceptedLambda >= mLambda Then Exit Function
    Dim deferPrecision As Boolean, remaining As Long
    If Not mSearchAccuracy Is Nothing Then _
        deferPrecision = mHasOffset And mSolver.HasPrincipalBoundaries And mSearchAccuracy.IsRelative And Not mSearchAccuracy.StopAfterFirstPeak
    Dim seedFields As New Collection, field As Variant
    If deferPrecision Then
        For Each field In mAcceptedFields: seedFields.Add field: Next field
    End If
    Dim controlled As CCoupledDeformationContinuation
    Set controlled = TraceCapacityBranch(mAcceptedFields, maximumLambda, progress, deferPrecision, analysis:=analysis, spec:=spec)
    remaining = controlled.RemainingGoverningPeakProbes
    If remaining > 0 Then
        If mSolver.WallTimeExpired Then
            controlled.RecordPeakRefinement "На уточнение определяющего пика исчерпан общий лимит времени.", True
        ElseIf mSolver.ReplayAcceptedFields(seedFields, seedFields.count) And Not mSolver.WallTimeExpired Then
            Dim refined As CCoupledDeformationContinuation
            On Error GoTo InterruptedRefinement
            Dim witness As Variant
            If independentStartAvailable Then witness = controlled.UnresolvedMaterialWitness()
            If IsArray(witness) Then governingLower = controlled.BestAdmissibleLambda
            Set refined = TraceCapacityBranch(seedFields, maximumLambda, progress, False, remaining, witness, analysis, spec)
            If IsArray(witness) Then governingLower = GeomMax(governingLower, refined.BestAdmissibleLambda)
            On Error GoTo 0
            If refined.ResolvesGoverningPeak(controlled.BestAdmissibleLambda) Then
                Set controlled = refined
                controlled.RecordPeakRefinement "Определяющий пик и конечное материальное состояние уточнены от общего исходного поля."
            Else
                Dim retryReason As String
                retryReason = "Повтор от исходного состояния не подтвердил определяющий пик. " & refined.ResultMeta.resultComment
                If Len(refined.IndependentStartReason) > 0 Then retryReason = retryReason & " " & refined.IndependentStartReason
                If refined.ResultMeta.InternalStatus = rsTimeOut Or refined.ResultMeta.InternalStatus = rsNumericalFailure Then
                    If refined.BestAdmissibleLambda > controlled.BestAdmissibleLambda Then Set controlled = refined
                End If
                controlled.RecordPeakRefinement retryReason, True
            End If
        Else
            controlled.RecordPeakRefinement "Не удалось восстановить исходное состояние для уточнения определяющего пика.", True
        End If
    End If
    Set mActiveDeformation = controlled
    controlled.ReportAcceptedProgress
    Set ContinueByDeformation = controlled
    Exit Function
InterruptedRefinement:
    Dim number As Long, origin As String, reason As String
    number = Err.number: origin = Err.source: reason = Err.description
    If controlled.BestAdmissibleLambda >= mActiveDeformation.BestAdmissibleLambda Then Set mActiveDeformation = controlled
    Err.Raise number, origin, reason
End Function

' Каждый проход начинает свою историю с тех же силовых равновесий и использует общие часы решателя.
Private Function TraceCapacityBranch(ByVal fields As Collection, ByVal maximumLambda As Double, _
        ByVal progress As ICoupledContinuationProgress, ByVal deferPrecision As Boolean, _
        Optional ByVal remaining As Long = -1, Optional ByVal witness As Variant, _
        Optional ByVal analysis As CCoupledSectionAnalysis = Nothing, Optional ByVal spec As CMaterialModelSpec = Nothing) As CCoupledDeformationContinuation
    Dim controlled As New CCoupledDeformationContinuation
    If Not mTestArcProbeRecords Is Nothing Then controlled.TestSetArcProbeCapture mTestArcProbeRecords, mTestCapturePeak
    Set mActiveDeformation = controlled
    Dim followFirstDecline As Boolean
    If Not mHasOffset And mDirection(4) <> 0# And (mDirection(5) <> 0# Or mDirection(6) <> 0#) Then
        followFirstDecline = (mDirection(1) <> 0# Or mDirection(2) <> 0# Or mDirection(3) <> 0#)
    End If
    If (mHasOffset Or followFirstDecline) And mSolver.HasPrincipalBoundaries And Not mSearchAccuracy Is Nothing Then
        If Not mSearchAccuracy.StopAfterFirstPeak Then
            controlled.UseSpatialTurnSource analysis, spec, (followFirstDecline Or mSearchAccuracy.BiaxialShearTurn)
        ElseIf mSearchAccuracy.UserPeakRegrowth Then
            controlled.UseSpatialTurnSource analysis, spec
        End If
    End If
    On Error GoTo BranchStopped
    controlled.trace mSolver, mReinforcement, mOffset, mDirection, fields, _
        PreviousAcceptedLambda, mLambda, mResultants, maximumLambda, mLimitTolerance, mMaxIterations, mAbsoluteTolerance, _
        mRelativeTolerance, mAcceptedTrace, progress, mSearchAccuracy, deferPrecision, remaining, witness, _
        canFollowSphereTurn:=mNormalizedInitialStep
    If Not controlled.RequiresWholeFieldPeak Then controlled.RecoverRecordedTurn
    controlled.UseSpatialTurnSource Nothing, Nothing
    Set TraceCapacityBranch = controlled
    Exit Function
BranchStopped:
    Dim number As Long, origin As String, description As String
    number = Err.number: origin = Err.source: description = Err.description: Err.Clear
    controlled.UseSpatialTurnSource Nothing, Nothing
    If number = vbObjectError + 1876 And origin = "CCoupledDeformationContinuation.SpatialTurn" Then
        If controlled.ResultMeta.InternalStatus = rsSuccess And controlled.MaterialEventPoint > 0 Then
            Set TraceCapacityBranch = controlled: Exit Function
        End If
    End If
    Err.Raise number, origin, description
End Function

' Возвращает интервал материального события по равновесным пробам.
' Если он охватывает заданную нагрузку, ResultMeta сообщает NumFail.
' Для преднагружения границы относятся к его доле.
Friend Function CopyMaterialLimit(ByRef low As Double, ByRef high As Double, ByRef onOffset As Boolean, _
        Optional ByRef criticalPoint As Long = 0, Optional ByRef criticalKind As ECoupledPhysicalLimitKind = cplNone) As Boolean
    If Not mHasMaterialLimit Then Exit Function
    low = mMaterialLimitLow: high = mMaterialLimitHigh: onOffset = mMaterialLimitOnOffset
    criticalPoint = mMaterialLimitPoint: criticalKind = mMaterialLimitKind
    CopyMaterialLimit = True
End Function

' Нижняя граница относится к завершённому преднагружению и принятым пробам.
Friend Property Get HasAcceptedVariableState() As Boolean
    HasAcceptedVariableState = mHasAccepted And (mOffsetFraction = 1#)
End Property

' Число принятых полей сохранённой траектории, включая постоянную часть.
Friend Property Get SavedFieldCount() As Long
    If Not mAcceptedFields Is Nothing Then SavedFieldCount = mAcceptedFields.count
End Property

' Снимает отдельную копию степеней свободы принятого шага для вывода.
Friend Sub CopySavedField(ByVal index As Long, ByRef field() As Double)
    field = mAcceptedFields.item(index)
End Sub

' Передаёт принятые поля для восстановления напряжений в точках вывода.
' Получатель читает готовую последовательность без изменения.
Friend Property Get AcceptedFields() As Collection
    Set AcceptedFields = mAcceptedFields
End Property

' Возвращает параметры ветви до предельной точки либо последнего принятого шага.
Friend Property Get SavedTrace() As CCoupledLoadTrace
    If mLimitTrace Is Nothing Then Set SavedTrace = mAcceptedTrace Else Set SavedTrace = mLimitTrace
End Property

' Передаёт историю и усилия допустимого плеча материального предела.
' Пробы бисации используют одну историю, поэтому добавляется только
' окончательная допустимая точка, если она отличается от левого поля.
Friend Function CopyLimitState(ByRef fields As Collection, ByRef resultants() As Double) As Boolean
    If mLimitFields Is Nothing Then Exit Function
    Set fields = mLimitFields
    resultants = mLimitResultants
    CopyLimitState = True
End Function

' Продвигается до заданного lambda по текущей истории. После отказа
' доступны достигнутая точка и повтор от неё. Уменьшение lambda требует
' восстановления снимка истории или повторной подготовки траектории.
Friend Function advance(ByVal targetLambda As Double, Optional ByVal verifyDirectSteel As CCoupledReinforcedResponse = Nothing) As Boolean
    mMeta.Clear
    Set mDirectSteel = verifyDirectSteel: mDirectTarget = targetLambda: mDirectSteelDetails = vbNullString
    If Not mDirectSteel Is Nothing Then
        If mDirectSteel.HasConcreteLimits And mReinforcement Is Nothing Then
            Set mReinforcement = mDirectSteel
            mLimitTolerance = 0.0001 ' Прямой расчёт уточняет пересечение относительно lambda=1, не обходя физическую границу.
        End If
    End If
    mDirectSteelUncertainty = csuNone
    mRejected = 0: mAccepted = 0: mAttempts = 0
    mExactTargetRecovery = vbNullString
    mSecantFailure = vbNullString
    mTwistGuideDetails = vbNullString
    If targetLambda < mLambda Then
        mMeta.SetSolverFailure sfcInvalidInput, rkDirectState, _
            "Целевой множитель ниже достигнутого. Начните траекторию заново.", False
        Exit Function
    End If

    If mOffsetFraction < 1# Then
        If mHasOffset Then
            If Not FollowSegment(mOffsetFraction, 1#, True) Then Exit Function
        Else
            mOffsetFraction = 1#
        End If
    End If
    If targetLambda > mLambda Then
        If Not FollowSegment(mLambda, targetLambda, False) Then Exit Function
    End If
    If Not mHasAccepted Then
        If Not SolveAndAccept(0#, False) Then Exit Function ' В том числе нулевое сочетание с подтверждением состояния.
    End If
    mMeta.SetResult rsSuccess, rcNone, rkDirectState
    mMeta.diagnosticDetails = ProgressDetails()
    advance = True
End Function

' Сообщает, какая проверка стали осталась открытой при подтверждённом НДС.
Friend Property Get DirectSteelUncertainty() As ECoupledSteelUncertainty
    DirectSteelUncertainty = mDirectSteelUncertainty
End Property

' Возвращает копию результата последнего принятого шага текущей ветви.
' При отказе это подтверждённая промежуточная точка с собственным lambda.
Friend Sub CopyAccepted(ByRef field() As Double, ByRef resultants() As Double)
    If Not mHasAccepted Then Err.Raise 5, "CCoupledLoadContinuation", "На текущей траектории нет принятого состояния."
    field = mField: resultants = mResultants
End Sub

' Возвращает достигнутый множитель переменной части.
Friend Property Get acceptedLambda() As Double
    acceptedLambda = mLambda
End Property

' Возвращает множитель предыдущей принятой точки переменной части.
' До двух принятых точек возвращает -1.
Friend Property Get PreviousAcceptedLambda() As Double
    PreviousAcceptedLambda = mPreviousLambda
End Property

' Возвращает долю подтверждённой постоянной части при первом нагружении.
Friend Property Get AcceptedOffsetFraction() As Double
    AcceptedOffsetFraction = mOffsetFraction
End Property

' Число отказов, после которых нагрузка делилась на меньшие приращения.
Friend Property Get RejectedAttempts() As Long
    RejectedAttempts = mRejected
End Property

' Возвращает исход последнего запрошенного участка, включая причину отказа.
Friend Property Get ResultMeta() As CResultMeta
    Set ResultMeta = mMeta.clone
End Property

' Проходит отрезок, уменьшая приращение после численного отказа.
' Дополнительные пробы точной цели ограничены общим бюджетом и последним принятым интервалом.
Private Function FollowSegment(ByRef reached As Double, ByVal target As Double, ByVal offsetStage As Boolean) As Boolean
    Dim nominal As Double, minimum As Double, increment As Double, candidate As Double
    Dim attemptedIncrement As Double
    Dim segmentStart As Double, segmentAccepted As Long, triedExactTarget As Boolean, triedSecant As Boolean
    segmentStart = reached: segmentAccepted = mAccepted
    nominal = (target - segmentStart) / mInitialSteps
    minimum = nominal * MIN_STEP_RATIO
    increment = nominal
    Do While reached < target
        If mAttempts >= mMaxAttempts Then
            mMeta.SetSolverFailure sfcNumericalFailure, rkDirectState, "Достигнут лимит проб нагружения связанного сечения.", True
            mMeta.diagnosticDetails = ProgressDetails()
            Exit Function
        End If
        attemptedIncrement = increment
        If increment >= target - reached Then
            candidate = target ' Последняя проба должна получить нагрузку в запрошенной точке точно.
        Else
            candidate = reached + increment
            ' Учитываем накопление округлений при повторном сложении приращений.
            If candidate > reached And target - candidate <= _
                (mAccepted - segmentAccepted + 2#) * target * DOUBLE_RELATIVE_ROUNDING Then _
                candidate = target ' Точная конечная нагрузка проверяется вместо отдельной пробы на остатке округления.
        End If
        If candidate <= reached Then
            mMeta.SetSolverFailure sfcNumericalFailure, rkDirectState, "Шаг нагружения меньше точности представления множителя.", True
            mMeta.diagnosticDetails = ProgressDetails()
            Exit Function
        End If
        If candidate = target Then
            triedExactTarget = True
            attemptedIncrement = target - reached ' Учитываем укороченную длину точной конечной пробы.
        End If
        If SolveAndAccept(candidate, offsetStage) Then
            reached = candidate
            If mPreferDeformationAfterInitial And Not offsetStage Then
                If SavedFieldCount >= 2 And mPreviousLambda < mLambda Then
                    mMeta.SetResult rsNumericalFailure, rcNumericalFailure, rkCapacity, _
                        "Начальная силовая пара подтверждена; поиск продолжается при управлении деформацией.", ProgressDetails()
                    Exit Function
                End If
            End If
            triedExactTarget = False
            If increment < nominal / STEP_GROWTH Then
                increment = increment * STEP_GROWTH
            Else
                increment = nominal
            End If
        Else
            If mHasMaterialLimit Or mMeta.InternalStatus <> rsNumericalFailure Then Exit Function
            mRejected = mRejected + 1
            If candidate = target And Not offsetStage Then
                If TryRecoverTargetFromPrediction(target, triedSecant) Then
                    reached = target
                    FollowSegment = True
                    Exit Function
                End If
            End If
            If mPreferDeformationOnStall And Not offsetStage And mRejected >= 2 Then
                If SavedFieldCount >= 2 And mPreviousLambda < mLambda Then
                    mMeta.diagnosticDetails = ProgressDetails() & " | " & mMeta.diagnosticDetails
                    Exit Function
                End If
            End If
            increment = attemptedIncrement * 0.5 ' Вычитание близких множителей может потерять граничный шаг 1/64.
            If increment < minimum Then
                If Not offsetStage And Not triedExactTarget And mReinforcement Is Nothing And _
                        reached > segmentStart And target - reached <= nominal And mAttempts < mMaxAttempts Then
                    If TryRecoverExactTarget(target, triedSecant) Then
                        reached = target
                        FollowSegment = True
                        Exit Function
                    End If
                End If
                mMeta.resultComment = "Не сошёлся минимальный подшаг. " & mMeta.resultComment
                mMeta.diagnosticDetails = ProgressDetails() & " | " & mMeta.diagnosticDetails
                Exit Function
            End If
        End If
    Loop
    FollowSegment = True
End Function

' Проверяет конечную нагрузку от последнего принятого поля. При отказе
' сохраняет причину остановки на минимальном подшаге и историю ветви.
Private Function TryRecoverExactTarget(ByVal target As Double, ByRef triedSecant As Boolean) As Boolean
    Dim stall As CResultMeta: Set stall = mMeta
    If SolveAndAccept(target, False) Then
        mExactTargetRecovery = "точной конечной пробой."
        TryRecoverExactTarget = True
    Else
        mRejected = mRejected + 1
        Dim canPredict As Boolean: canPredict = (mMeta.InternalStatus = rsNumericalFailure)
        stall.diagnosticDetails = stall.diagnosticDetails & " | Точная конечная проба: " & mMeta.resultComment
        Set mMeta = stall
        If canPredict Then TryRecoverExactTarget = TryRecoverTargetFromPrediction(target, triedSecant)
    End If
End Function

' Повторяет точную нагрузку от секущего прогноза двух принятых полей. После
' численного отказа допускает вспомогательную пробу с управлением закручиванием.
' Восстановление доступно только в прямом расчёте с завершённой постоянной частью.
Private Function TryRecoverTargetFromPrediction(ByVal target As Double, ByRef triedSecant As Boolean) As Boolean
    If triedSecant Or mAttempts >= mMaxAttempts Or Not mReinforcement Is Nothing Then Exit Function
    If mOffsetFraction <> 1# Or mPreviousLambda <= 0# Then Exit Function
    Dim previousSpan As Double: previousSpan = mLambda - mPreviousLambda
    Dim remaining As Double: remaining = target - mLambda
    If previousSpan <= mLambda * DOUBLE_RELATIVE_ROUNDING Or remaining <= 0# Or remaining > previousSpan Then Exit Function
    Dim initialField As Variant
    Dim ratio As Double: ratio = remaining / previousSpan
    If Not BuildSecantField(ratio, initialField) Then Exit Function

    Dim failure As CResultMeta: Set failure = mMeta
    triedSecant = True
    If TryEquilibrium(target, False, initialField) Then
        SaveCandidate target, False
        mExactTargetRecovery = "точной конечной пробой с секущим прогнозом."
        TryRecoverTargetFromPrediction = True
    Else
        mRejected = mRejected + 1
        mSecantFailure = mMeta.resultComment
        Dim canGuide As Boolean: canGuide = (mMeta.InternalStatus = rsNumericalFailure)
        Set mMeta = failure
        If canGuide Then TryRecoverTargetFromPrediction = TryRecoverTargetWithTwist(target, ratio, previousSpan, remaining)
    End If
End Function

' Использует равновесие при заданном закручивании только как начальное поле.
' Принятие возможно лишь в отдельной силовой пробе на точной конечной нагрузке.
Private Function TryRecoverTargetWithTwist(ByVal target As Double, ByVal ratio As Double, _
        ByVal previousSpan As Double, ByVal remaining As Double) As Boolean
    If mMaxAttempts - mAttempts < 2 Or Not mHasDirection Or Not mSolver.UsesSpatialHistory Then Exit Function
    Dim currentTwist As Double: currentTwist = mField(TWIST_DEGREE)
    Dim previousTwist As Double: previousTwist = mPreviousField(TWIST_DEGREE)
    Dim delta As Double: delta = currentTwist - previousTwist ' Конечность обоих полей проверена в секущем прогнозе.
    If Abs(delta) <= (Abs(currentTwist) + Abs(previousTwist)) * DOUBLE_RELATIVE_ROUNDING Then Exit Function
    Dim projection() As Double: ReDim projection(1 To UBound(mField))
    projection(TWIST_DEGREE) = Sgn(delta)
    Dim currentControl As Double: currentControl = projection(TWIST_DEGREE) * currentTwist
    Dim targetControl As Double: targetControl = currentControl + ratio * Abs(delta)
    If targetControl = currentControl Then Exit Function ' Прогноз приращения меньше точности представления.

    Dim guideLambda As Double, failure As CResultMeta: Set failure = mMeta
    mAttempts = mAttempts + 1
    If Not mSolver.TryDeformationStep(mOffset, mDirection, projection, targetControl, target, guideLambda, _
            mAbsoluteTolerance, mRelativeTolerance, mMaxIterations, consistentControl:=True) Then
        mRejected = mRejected + 1
        mTwistGuideDetails = mSolver.ResultMeta.resultComment
        mSolver.DiscardStep
        Exit Function
    End If
    If guideLambda <> guideLambda Or guideLambda <= mLambda Or _
            guideLambda - mLambda > previousSpan Or guideLambda - target > remaining Then
        mRejected = mRejected + 1
        mTwistGuideDetails = "Вспомогательный множитель вне проверяемого интервала: " & CStr(guideLambda) & "."
        mSolver.DiscardStep
        Exit Function
    End If

    Dim guideField() As Double, guideResultants() As Double, initialField As Variant
    mSolver.copyTrial guideField, guideResultants
    mSolver.DiscardStep
    initialField = guideField
    mTwistGuideDetails = "Вспомогательный множитель: " & CStr(guideLambda) & "."
    If TryEquilibrium(target, False, initialField) Then
        SaveCandidate target, False
        mExactTargetRecovery = "точной конечной пробой после управления закручиванием."
        TryRecoverTargetWithTwist = True
    Else
        mRejected = mRejected + 1
        mTwistGuideDetails = mTwistGuideDetails & " Точная силовая проба: " & mMeta.resultComment
        Set mMeta = failure
    End If
End Function

' Возвращает отдельный прогноз только при конечных коэффициентах и приращении поля.
Private Function BuildSecantField(ByVal ratio As Double, ByRef initialField As Variant) As Boolean
    Dim field() As Double: field = mField
    Dim i As Long, changed As Boolean, previousValue As Double
    For i = LBound(field) To UBound(field)
        previousValue = mPreviousField(i)
        If field(i) <> field(i) Or previousValue <> previousValue Then Exit Function
        If Abs(field(i)) > 1E+100 Or Abs(previousValue) > 1E+100 Then Exit Function ' Защита арифметики экстраполяции.
        field(i) = field(i) + ratio * (field(i) - previousValue)
        If field(i) <> mField(i) Then changed = True
    Next i
    If Not changed Then Exit Function
    initialField = field
    BuildSecantField = True
End Function

' Подставляет усилия этапа и принимает только сошедшееся состояние полностью.
Private Function SolveAndAccept(ByVal parameter As Double, ByVal offsetStage As Boolean) As Boolean
    If Not TryEquilibrium(parameter, offsetStage) Then Exit Function
    If Not mReinforcement Is Nothing Then
        If mSolver.GoverningMaterialUse(False) > 1# Then
            RefineMaterialLimit parameter, offsetStage
            Exit Function
        End If
    End If
    SaveCandidate parameter, offsetStage
    SolveAndAccept = True
End Function

' Ищет равновесие одной пробы без принятия истории материалов.
Private Function TryEquilibrium(ByVal parameter As Double, ByVal offsetStage As Boolean, _
        Optional ByRef initialField As Variant) As Boolean
    Dim load(1 To COMPONENT_COUNT) As Double, i As Long
    For i = 1 To COMPONENT_COUNT
        If offsetStage Then
            load(i) = parameter * mOffset(i)
        Else
            load(i) = mOffset(i) + parameter * mDirection(i)
        End If
    Next i
    Dim checkSteel As Boolean
    If Not mDirectSteel Is Nothing Then
        checkSteel = (Not offsetStage And parameter = mDirectTarget) Or _
            (offsetStage And parameter = 1# And mDirectTarget = 0#)
        checkSteel = checkSteel And mDirectSteel.HasSteel
    End If
    mAttempts = mAttempts + 1
    If Not mSolver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), _
            mAbsoluteTolerance, mRelativeTolerance, mMaxIterations, initialField, retainDirectProof:=checkSteel) Then
        Set mMeta = mSolver.ResultMeta
        Exit Function
    End If
    If checkSteel Then
        If Not mSolver.VerifyDirectSteelTrial(load, mDirectSteel, mAbsoluteTolerance, mRelativeTolerance, _
                mMaxIterations, mDirectSteelDetails, mDirectSteelUncertainty) Then
            Set mMeta = mSolver.ResultMeta
            Exit Function
        End If
    End If
    TryEquilibrium = True
End Function

' Принимает равновесную пробу целиком и при необходимости копирует поле.
Private Sub SaveCandidate(ByVal parameter As Double, ByVal offsetStage As Boolean)
    If mHasAccepted Then mPreviousLambda = mLambda
    If Not offsetStage And mLambda > 0# And mReinforcement Is Nothing Then mPreviousField = mField
    mSolver.copyTrial mField, mResultants
    mSolver.AcceptStep
    mHasAccepted = True: mAccepted = mAccepted + 1
    If Not mAcceptedFields Is Nothing Then
        mAcceptedFields.Add mField
        If offsetStage Then mAcceptedTrace.Add parameter, 0# Else mAcceptedTrace.Add mOffsetFraction, parameter
    End If
    NotifyAcceptedStep
End Sub

' Уточняет пересечение с откатом каждой пробы к одному принятому состоянию.
' При численной неудаче внешний шаг делится и подтверждается заново.
Private Sub RefineMaterialLimit(ByVal high As Double, ByVal offsetStage As Boolean)
    Dim low As Double, candidate As Double, tolerance As Double
    Dim lowRatio As Double, highRatio As Double, ratio As Double, limitPoint As Long
    Dim limitKind As ECoupledPhysicalLimitKind
    Dim resultKind As EResultKind: resultKind = rkCapacity
    If Not mDirectSteel Is Nothing And mSearchAccuracy Is Nothing Then resultKind = rkDirectState
    Dim finalField() As Double, finalResultants() As Double, keepFields As Boolean
    keepFields = (Not offsetStage And Not mAcceptedFields Is Nothing)
    low = mLambda
    If offsetStage Then low = mOffsetFraction
    lowRatio = mSolver.GoverningMaterialUse(True)
    highRatio = mSolver.GoverningMaterialUse(False, limitPoint, limitKind)
    mSolver.DiscardStep
    If mSearchAccuracy Is Nothing Then
        tolerance = mLimitTolerance
        If Not offsetStage And high >= 0.95 And low <= 1.05 Then tolerance = LowerOf(tolerance, 0.0001)
    Else
        tolerance = mSearchAccuracy.MaterialTolerance(low, high, offsetStage)
    End If
    Do While high - low > tolerance Or low = 0#
        If mAttempts >= mMaxAttempts Then
            mMeta.SetSolverFailure sfcNumericalFailure, resultKind, _
                CoupledPhysicalLimitText("Исчерпан лимит проб уточнения предельной деформации арматуры.", limitKind), True
            Exit Sub
        End If
        candidate = low + 0.5 * (high - low)
        If candidate = low Or candidate = high Then
            mMeta.SetSolverFailure sfcNumericalFailure, resultKind, _
                CoupledPhysicalLimitText("Машинная точность множителя ограничила уточнение предельной деформации арматуры.", limitKind), True
            Exit Sub
        End If
        If Not TryEquilibrium(candidate, offsetStage) Then Exit Sub
        Dim candidatePoint As Long, candidateKind As ECoupledPhysicalLimitKind
        ratio = mSolver.GoverningMaterialUse(False, candidatePoint, candidateKind)
        If ratio > 1# Then
            high = candidate: highRatio = ratio
            limitPoint = candidatePoint: limitKind = candidateKind
        Else
            low = candidate: lowRatio = ratio
            If keepFields Then mSolver.copyTrial finalField, finalResultants
        End If
        mSolver.DiscardStep
        If Not mSearchAccuracy Is Nothing Then
            If mSearchAccuracy.IsRelative Then tolerance = mSearchAccuracy.MaterialTolerance(low, high, offsetStage)
        End If
    Loop
    mMaterialLimitLow = low: mMaterialLimitHigh = high: mMaterialLimitOnOffset = offsetStage
    mMaterialLimitPoint = limitPoint: mMaterialLimitKind = limitKind
    mHasMaterialLimit = True
    If keepFields And (mHasAccepted Or low > mLambda) Then
        Set mLimitFields = New Collection
        Set mLimitTrace = mAcceptedTrace.CopyPrefix(mAcceptedTrace.count)
        Dim i As Long
        For i = 1 To mAcceptedFields.count: mLimitFields.Add mAcceptedFields.item(i): Next i
        If low > mLambda Then
            mLimitFields.Add finalField
            mLimitTrace.Add 1#, low
            mLimitResultants = finalResultants
        Else
            mLimitResultants = mResultants
        End If
    End If
    Dim limitDetails As String
    limitDetails = ProgressDetails() & " | Интервал: [" & CStr(low) & ", " & CStr(high) & _
        "], отношения деформаций к пределам: " & CStr(lowRatio) & " и " & CStr(highRatio) & "."
    If Not offsetStage And low < 1# And high >= 1# Then
        mMeta.SetResult rsNumericalFailure, rcNumericalFailure, resultKind, _
            CoupledPhysicalLimitText("Интервал достижения предельной деформации арматуры охватывает расчётную нагрузку (lambda = 1).", limitKind), limitDetails
    Else
        mMeta.SetResult rsCheckFailed, rcPhysicalLimitExceeded, resultKind, _
            CoupledPhysicalLimitText("На ветви достигнута предельная деформация арматуры.", limitKind), limitDetails
    End If
End Sub

' Ограничивает шаг верхней границей без Excel API.
Private Function LowerOf(ByVal value As Double, ByVal maximum As Double) As Double
    LowerOf = maximum
    If value < maximum Then LowerOf = value
End Function

' Собирает показатели ветви для отчёта, сохраняя точку последнего принятия.
Private Function ProgressDetails() As String
    ProgressDetails = "Доля постоянной части: " & CStr(mOffsetFraction) & "; lambda: " & CStr(mLambda) & _
        "; принято: " & CStr(mAccepted) & "; отклонено: " & CStr(mRejected) & "; проб: " & CStr(mAttempts)
    If Len(mDirectSteelDetails) > 0 Then ProgressDetails = ProgressDetails & " | " & mDirectSteelDetails
    If Len(mExactTargetRecovery) > 0 Then ProgressDetails = ProgressDetails & " | Равновесие подтверждено " & mExactTargetRecovery
    If Len(mSecantFailure) > 0 Then ProgressDetails = ProgressDetails & " | Секущий прогноз: " & mSecantFailure
    If Len(mTwistGuideDetails) > 0 Then ProgressDetails = ProgressDetails & " | Управление закручиванием: " & mTwistGuideDetails
End Function

' Восстанавливает точное заданное сочетание по допустимому деформационному пути.
' Интерполяция задаёт только начальное поле; результат принимается после отдельного решения всех уравнений при lambda = 1.
' Вызывается для ASD после численного отказа силовых шагов и при полностью приложенной постоянной части.
Friend Function TryRecoverDirectByDeformation(Optional ByVal progress As ICoupledContinuationProgress = Nothing) As Boolean
    If mHasMaterialLimit Then Exit Function ' Наблюдаемая физическая скобка требует уточнения, а не обхода через другой участок ветви.
    If mMeta.InternalStatus <> rsNumericalFailure Or mMeta.ResultCode = rcSearchBoundReached Then Exit Function
    If mDirectSteel Is Nothing Or Not HasAcceptedVariableState Or SavedFieldCount < 2 Then Exit Function
    If PreviousAcceptedLambda >= mLambda Or mDirectTarget <> 1# Then Exit Function
    Dim failure As CResultMeta: Set failure = mMeta.clone
    Dim history As New Collection, seedTrace As CCoupledLoadTrace, field() As Double, index As Long
    Dim prefixCount As Long, variablePoints As Long, fraction As Double, factor As Double
    For index = 1 To mAcceptedTrace.count
        mAcceptedTrace.ReadPoint index, fraction, factor
        If fraction = 1# And factor > 0# Then variablePoints = variablePoints + 1
        If variablePoints = 2 Then prefixCount = index: Exit For
    Next index
    If prefixCount < 2 Then Exit Function
    For index = 1 To prefixCount
        field = mAcceptedFields.item(index): history.Add field
    Next index
    Set seedTrace = mAcceptedTrace.CopyPrefix(history.count) ' Постоянная часть сохраняется полностью, начало переменной ветви не содержит измельчённых отказавших шагов.
    Dim seedPrevious As Double, seedLambda As Double, seedResultants() As Double, seedInitial As Variant
    seedTrace.ReadPoint history.count - 1, fraction, seedPrevious
    seedTrace.ReadPoint history.count, fraction, seedLambda
    seedInitial = history.item(history.count)
    mSolver.DiscardStep
    If Not mSolver.ReplayAcceptedFields(history, history.count - 1) Then Set mMeta = failure: Exit Function
    If Not TryEquilibrium(seedLambda, False, seedInitial) Then
        mSolver.DiscardStep: Set mMeta = failure: Exit Function
    End If
    mSolver.copyTrial field, seedResultants: mSolver.AcceptStep
    history.Remove history.count: history.Add field ' В начальный узел передаются фактические поле и усилия повторно решённой пробы.
    Dim controlled As New CCoupledDeformationContinuation
    If Not mTestArcProbeRecords Is Nothing Then controlled.TestSetArcProbeCapture mTestArcProbeRecords, mTestCapturePeak
    controlled.trace mSolver, mDirectSteel, mOffset, mDirection, history, seedPrevious, seedLambda, _
        seedResultants, 2#, 0.001, mMaxIterations, mAbsoluteTolerance, mRelativeTolerance, seedTrace, progress
    controlled.ReportAcceptedProgress
    Dim branchFields As Collection, branchTrace As CCoupledLoadTrace, controlMeta As CResultMeta
    Set branchFields = controlled.AcceptedFields: Set branchTrace = controlled.SavedTrace
    Set controlMeta = controlled.ResultMeta
    If Not branchFields Is Nothing And Not branchTrace Is Nothing Then
        If branchFields.count <> branchTrace.count Then Err.Raise 5, "CCoupledLoadContinuation", "Поля восстановленной ветви не совпадают с её нагрузочной историей."
        Dim leftFraction As Double, rightFraction As Double, leftLambda As Double, rightLambda As Double
        Dim left() As Double, right() As Double, predicted() As Double, ratio As Double, degree As Long, initial As Variant
        For index = 2 To branchFields.count
            branchTrace.ReadPoint index - 1, leftFraction, leftLambda
            branchTrace.ReadPoint index, rightFraction, rightLambda
            If leftFraction = 1# And rightFraction = 1# And leftLambda <= 1# And rightLambda >= 1# And rightLambda > leftLambda Then
                left = branchFields.item(index - 1): right = branchFields.item(index): predicted = left
                ratio = (1# - leftLambda) / (rightLambda - leftLambda)
                For degree = LBound(predicted) To UBound(predicted)
                    predicted(degree) = left(degree) + ratio * (right(degree) - left(degree))
                Next degree
                If mSolver.ReplayAcceptedFields(branchFields, index - 1) Then
                    initial = predicted
                    Dim exactSolved As Boolean
                    exactSolved = TryEquilibrium(1#, False)
                    If Not exactSolved Then
                        mSolver.DiscardStep
                        exactSolved = TryEquilibrium(1#, False, initial)
                    End If
                    If exactSolved Then
                        Set mAcceptedFields = New Collection
                        For degree = 1 To index - 1
                            field = branchFields.item(degree): mAcceptedFields.Add field
                        Next degree
                        Set mAcceptedTrace = branchTrace.CopyPrefix(index - 1)
                        mField = left: mLambda = leftLambda: mAccepted = mAcceptedFields.count
                        SaveCandidate 1#, False: mLambda = 1#
                        mMeta.SetResult rsSuccess, rcNone, rkDirectState
                        mMeta.diagnosticDetails = "Силовой участок: " & failure.diagnosticDetails & _
                            " | Деформационное продолжение: " & controlMeta.diagnosticDetails & _
                            " | Точная нагрузка lambda = 1 решена от левого принятого состояния с исходными допусками."
                        TryRecoverDirectByDeformation = True
                        Exit Function
                    End If
                    mSolver.DiscardStep
                End If
            End If
        Next index
    End If
    Dim peak As Double, accuracy As Double, designVerified As Boolean, low As Double, high As Double, criticalPoint As Long
    Dim mechanism As String, criticalKind As ECoupledPhysicalLimitKind
    If controlled.CopyPeak(peak, accuracy, designVerified) Then
        If peak + accuracy < 1# Then mechanism = "Заданная нагрузка превышает подтверждённый максимум допустимой ветви. Lambda предела: " & CStr(peak) & "; оценка погрешности: " & CStr(accuracy) & "."
    ElseIf controlled.CopyMaterialLimit(low, high, criticalPoint, criticalKind) Then
        If high < 1# And controlled.BestAdmissibleLambda < 1# Then _
            mechanism = CoupledPhysicalLimitText("На допустимой ветви предел деформации арматуры достигнут раньше заданной нагрузки. Интервал lambda: [" & CStr(low) & "; " & CStr(high) & "].", criticalKind)
    End If
    If Len(mechanism) > 0 Then
        Dim actual() As Double
        If controlled.CopyLimitState(history, actual) Then
            Set mAcceptedFields = history: Set mAcceptedTrace = branchTrace.CopyPrefix(history.count)
            mField = history.item(history.count): mResultants = actual
            mAcceptedTrace.ReadPoint history.count, mOffsetFraction, mLambda
        End If
        mMeta.SetResult rsCheckFailed, rcPhysicalLimitExceeded, rkDirectState, mechanism, controlMeta.diagnosticDetails
    Else
        Set mMeta = failure
        mMeta.diagnosticDetails = failure.diagnosticDetails & " | Деформационное восстановление: " & controlMeta.resultComment & " | " & controlMeta.diagnosticDetails
    End If
End Function


' Трассирует только ограничения стали; явный бетонный контракт требует общего TraceMaterialLimit.
Friend Sub TraceSteelLimit(ByVal reinforcement As CCoupledReinforcedResponse, _
        ByVal initialLambda As Double, ByVal maximumLambda As Double, ByVal LambdaTolerance As Double, _
        Optional ByVal preferDeformationOnStall As Boolean = False, Optional ByVal preferDeformationAfterInitial As Boolean = False, _
        Optional ByVal normalizeInitialStep As Boolean = False)
    If reinforcement Is Nothing Then Err.Raise 5, "CCoupledLoadContinuation", "Передайте материальный отклик."
    If reinforcement.HasConcreteLimits Then Err.Raise 5, "CCoupledLoadContinuation", "Для явных ограничений бетона используйте TraceMaterialLimit."
    TraceMaterialLimit reinforcement, initialLambda, maximumLambda, LambdaTolerance, preferDeformationOnStall, preferDeformationAfterInitial, normalizeInitialStep
End Sub

' Возвращает только арматурное событие, не подменяя им бетонный предел.
Friend Function CopySteelLimit(ByRef low As Double, ByRef high As Double, ByRef onOffset As Boolean, _
        Optional ByRef criticalPoint As Long = 0) As Boolean
    If mMaterialLimitKind <> cplSteel Then Exit Function
    CopySteelLimit = CopyMaterialLimit(low, high, onOffset, criticalPoint)
End Function






' Подключает наблюдение принятых шагов, не меняя историю и правила поиска равновесия.
Friend Sub SetProgressObserver(ByVal observer As ICoupledContinuationProgress)
    Set mStepObserver = observer
End Sub

' Передаёт только независимые снимки после полного принятия материалов и параметров нагрузки.
Private Sub NotifyAcceptedStep()
    If mStepObserver Is Nothing Then Exit Sub
    If mAcceptedFields Is Nothing Then Exit Sub
    If mAcceptedFields.count = 0 Then Exit Sub
    Dim fields As New Collection, field() As Double, index As Long, trace As CCoupledLoadTrace, meta As CResultMeta
    For index = 1 To mAcceptedFields.count: field = mAcceptedFields(index): fields.Add field: Next index
    Set trace = mAcceptedTrace.CopyPrefix(mAcceptedTrace.count): Set meta = mMeta.clone
    mStepObserver.report fields, trace, meta
End Sub



' Сохраняет доступ к начатому деформационному поиску при прерывании, до нормального возврата функции.
Friend Property Get ActiveDeformation() As CCoupledDeformationContinuation
    Set ActiveDeformation = mActiveDeformation
End Property





' -------------------- ДЛЯ ТЕСТОВ --------------------
' Передаёт приёмник диагностики создаваемому деформационному контроллеру, сохраняя общий порядок записей.
Friend Sub TestSetArcProbeCapture(ByVal records As Collection, Optional ByVal capturePeak As Boolean = False)
    Set mTestArcProbeRecords = records: mTestCapturePeak = capturePeak
End Sub




