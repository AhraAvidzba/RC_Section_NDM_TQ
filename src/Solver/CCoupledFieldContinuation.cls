VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledFieldContinuation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Продолжение по полной тензорной мере поля и активному ограничению материала
' ==========================================================================
' Поля начальной силовой ветви создаёт существующий CCoupledLoadContinuation.
' Новый корректор и физическая приёмка едины для всех шести компонент нагрузки.
' Материальное окончание хранится отдельно от подтверждения максимума ветви.
Private Const MAX_STEP_CUTS As Long = 6
Private Const LONG_WINDOW As Long = 16
Private Const SHORT_WINDOW As Long = 4
Private Const DIRECTION_WINDOW As Long = 3
Private Const STEP_GROWTH As Double = 2#
Private Const DESCENDING_SECANT_GROWTH As Double = 1.5
Private Const ORDINARY_CORRECTION_ITERATIONS As Long = 6
Private Const REBALANCE_STEP_SHARE As Double = 0.0625 ' Первая проба берёт 1/16 принятого шага, вторая — его четверть.
Private Const REBALANCE_TRUST_CALLS As Long = 28
Private Const REPEAT_TENSION_PHASE_ATTEMPT As Long = -3
Private Const TENSION_PHASE_GROWTH As Double = 1.15
Private Const TENSION_TRUST_PROBE_CALLS As Long = 24 ' Короткая проба полной ширины при наблюдаемом повороте.
Private Const WINDOW_SLOWDOWN As Double = 0.125 ' Доля двух предыдущих приращений и наклонов, при которой меняется фаза.
Private Const WINDOW_WIDTH As Double = 0.00025 ' Начальный потолок ширины в единицах относительной деформации.
Private Const WINDOW_GROWTH_CONFIRMATIONS As Long = 3 ' Число устойчивых шагов перед увеличением ширины.
Private Const WINDOW_GROWTH_CALLS As Long = 18 ' Наибольшее число вычислений остатка для устойчивой фазовой поправки.
Private Const WINDOW_SPAN As Double = 1.5 ' Верхняя граница фазового продвижения в долях ширины.
Private Const WINDOW_CALLS As Long = 180 ' Предельное число оценок остатка для прямой и вспомогательных проб.
Private Const WINDOW_DIRECT_CALLS As Long = 13
Private Const WINDOW_CUTS As Long = 3
Private Const WINDOW_RETRY_MINIMUM_SHARE As Double = 0.1 ' Оцениваем замедление после заметного расхода общего срока.
Private Const WINDOW_RETRY_LATEST_SHARE As Double = 0.45 ' Оставляем второй попытке большую часть общего срока.
Private Const LOAD_TURN_STEP_SHARE As Double = 0.5 ' Проба начинается не дальше половины последнего принятого шага.
Private Const LOAD_TURN_TRUST_CALLS As Long = 72
Private Const LOAD_TURN_SECONDS As Double = 10#
Private Const OUTGOING_PHASE_SHARE As Double = 1.25 ' Ширина первой фазы относительно последнего принятого шага.
Private Const OUTGOING_PHASE_SECONDS As Double = 24#
Private Const WIDENED_PHASE_SECONDS As Double = 16#
Private Const DISTRIBUTED_PHASE_SECONDS As Double = 30#
Private Const DISTRIBUTED_TRIAL_SECONDS As Double = 12.5
Private Const DISTRIBUTED_PHASE_MATERIAL_BAND As Double = 0.8 ' При развитом сжатии первой пробуется секущая.
Private Const COMPRESSION_ENDPOINT_SECONDS As Double = 10#
Private Const RISING_COMPRESSION_PROBE_SECONDS As Double = 6#
Private Const RISING_COMPRESSION_PROBE_LIMIT As Long = 3
Private Const RISING_COMPRESSION_REARM_FIELDS As Long = 3
Private Const RISING_COMPRESSION_START As Double = 0.75
Private Const RISING_COMPRESSION_END As Double = 0.95 ' Ближе к пределу уже действует штатная материальная фаза.
Private Const RISING_COMPRESSION_PLATEAU_SHARE As Double = 0.005 ' Доля оставшегося резерва выбранной меры.

Private Enum EWindowCorrection
    wcOrdinary = 1
    wcCombined
    wcDirect
    wcStages
End Enum

Private Enum EFieldCorrectionStage
    fcsUsual = 0
    fcsOrdinaryOnly
    fcsDeferredGuided
End Enum

' Очерёдность проб одного шага. Промежуточная смена координаты не принимает историю.
Private Enum EFieldSweep
    fsTangent = 0
    fsShortRisingCompression
    fsNearbyMaterial
    fsReboundMaterial
    fsRemainingTangent
    fsAffine
    fsRemainingMaterial
End Enum

Private mSolver As CCoupledNewtonSolver, mPath As CLoadPathVector
Private mPolicy As CCoupledSearchAccuracy, mBudget As CCoupledWallBudget, mMeta As CResultMeta
Private mFields As Collection, mTrace As CCoupledLoadTrace
Private mOffset() As Double, mDirection() As Double, mActual() As Double, mPeakActual() As Double
Private mMaximum As Double, mAbsolute As Double, mRelative As Double, mIterations As Long
Private mPeak As Double, mPeakIndex As Long, mDesignIndex As Long, mRejected As Long, mAccepted As Long
Private mCompressionAdvanceActive As Boolean, mCompressionSignPlanes As Boolean
Private mPhaseAfterCompression As Boolean, mPostTurnPhaseWidth As Double
Private mCompressionAdvances As Long
Private mRisingCompressionRearm As Long, mRisingCompressionProbes As Long, mRisingCompressionAccepted As Long
Private mVariableStart As Long
Private mMaterialEnd As Boolean, mEndKind As ECoupledPhysicalLimitKind, mEndPoint As Long, mEndSide As Long
Private mUseSignedSteelTerminal As Boolean
Private mUseSteelResolutionFloor As Boolean
Private mSteelResolutionSkips As Long, mLastSteelResolutionRatio As Double
Private mRectangularAttempts As Long, mRectangularAccepted As Long
Private mEndUse As Double, mEndFactor As Double, mUncertainty As Double, mRemainder As Double
Private mCompressionBridgeUsed As Boolean, mCompressionStepPending As Boolean
Private mCompressionIncoming() As Double, mCompressionForecast() As Double
Private mCompressionIncomingLoad As Double, mCompressionForecastLoad As Double, mCompressionReferenceRadius As Double
Private mCompressionPoint As Long, mCompressionSide As Long
Private mCompressionIntervalDetails As String
Private mCompressionEndpointRevision As Long, mCompressionEndpointAttempts As Long
Private Const COMPRESSION_TERMINAL_RADIUS_DIVISOR As Double = 10#
Private mEndMeasure As Double, mEndPhysicalLimit As Double
Private mLastFailure As String, mReady As Boolean, mFollowed As Boolean
Private mLastTrialAboveMaximum As Boolean ' Указывает выход последней пробной нагрузки за техническую границу.
Private mProgress As ICoupledContinuationProgress
Private mTryOrdinary As Boolean, mOrdinaryAttempts As Long, mOrdinaryAccepted As Long
Private mOrdinarySeedReused As Long
Private mApproachOrderProbes As Long
Private mSecantTrials As Long, mSecantSolved As Long
Private mLastShortSecantIndex As Long, mShortSecantGrowthAttempts As Long, mShortSecantGrowthAccepted As Long
Private mRisingForceAttempts As Long, mRisingForceAccepted As Long
Private mTurnChecks As Long, mTurnSolved As Long
Private mBoundedForecastStage As ECoupledForecastCorrection, mBoundedForecastAnchor As Long
Private mBoundedForecastAttempts As Long
Private mBoundedOutgoingTried As Boolean
Private mWidenedPhaseTried As Boolean, mWidenedPhaseAccepted As Boolean, mDistributedPhaseActive As Boolean
Private mDistributedPhaseAttempts As Long, mDistributedPhaseAccepted As Long
Private mOriginalForecastAttempts As Long, mOriginalForecastAccepted As Long
Private mRefinementRebases As Long
Private mPredictionHistoryFallbacks As Long ' Совпавшее последнее поле не удаляется из истории; направление прогноза берётся из уже проверенного окна.
Private mStepErrorShare As Double
Private mPreviousPhaseWidth As Double
Private mRecentPhaseRejectionSteps As Long ' Сколько следующих шагов учитывают недавний отказ фазовой поправки.
Private mPhaseStepOnBranch As Boolean
Private mContinueTensionPhase As Boolean, mTensionPhaseAttempts As Long, mTensionPhaseAccepted As Long
Private mContractedAttempts As Long, mContractedAccepted As Long
Private mEarlyCompressionAttempts As Long, mEarlyCompressionAccepted As Long
Private mDeferredCompressionTurns As Long
Private mDesignAttempts As Long
Private mDesignBranch As CCoupledLoadContinuation ' При перехвате единицы возвращает принятую историю силовому шагу.
Private mAffineAttempts As Long, mAffineAccepted As Long
Private mExtensionAttempts As Long, mExtensionAccepted As Long, mDampedExtensions As Long
Private mEventChecks As Long, mEventAccepted As Long
Private mMaterialCorrections As Long, mMaterialCorrected As Boolean
Private mInitialMaterialError As Double, mCorrectionResidual As Double
Private mPeakBefore As CCoupledASDHistoryCheckpoint, mTailBefore As CCoupledASDHistoryCheckpoint
Private mPeakBeforeIndex As Long, mTailBeforeIndex As Long
Private mSupportBefore As CCoupledASDHistoryCheckpoint, mSupportBeforeIndex As Long
Private mUsePhaseWindow As Boolean, mWindowWidth As Double, mWindowRearmIndex As Long
Private mWindowUseLastStep As Boolean, mWindowTurned As Boolean
Private mLastOrdinaryWindowIndex As Long
Private mWindowTurnPeak As Double, mWindowTurnDeclined As Boolean
Private mWindowArcCalls As Long, mWindowArcNorm As Double
Private mWindowFirstIndex As Long, mWindowAccepted As Long, mWindowReturns As Long
Private mStableWindowSteps As Long
Private mWindowResultantRejections As Long
Private mTrackWindowRetry As Boolean
Private mOrdinaryStepRates(1 To 3) As Double, mWindowStepRates(1 To 3) As Double, mWindowStepSeconds(1 To 3) As Double
Private mOrdinaryStepCount As Long, mWindowStepCount As Long, mOrdinaryReferenceRate As Double
Private mAnchorRebalanceRevision As Long, mAnchorRebalanceAttempts As Long
Private mAnchorRebalanceUsed As Boolean

' Фиксирует общий бюджет и единые допуски; отдельные значения по типу нагрузки отсутствуют.
Friend Sub Initialize(ByVal solver As CCoupledNewtonSolver, ByVal path As CLoadPathVector, _
        ByVal policy As CCoupledSearchAccuracy, ByVal budget As CCoupledWallBudget, ByVal maximum As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal iterations As Long, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing, Optional ByVal tryOrdinaryCorrection As Boolean = False, _
        Optional ByVal stepErrorShare As Double = 0#, Optional ByVal allowPhaseWindow As Boolean = False, _
        Optional ByVal useSignedSteelTerminal As Boolean = False, Optional ByVal useSteelResolutionFloor As Boolean = False)
    If mReady Then InvalidInput "Регулятор продолжения уже подготовлен."
    If solver Is Nothing Or path Is Nothing Or policy Is Nothing Or budget Is Nothing Then _
        InvalidInput "Для продолжения нужны решатель, путь, точность и общий бюджет времени."
    If Not IsFiniteDouble(maximum) Or Not IsFiniteDouble(absoluteTolerance) Or Not IsFiniteDouble(relativeTolerance) Then _
        InvalidInput "Граница поиска и допуски должны быть конечными."
    If maximum <= 0# Or absoluteTolerance <= 0# Or relativeTolerance <= 0# Or iterations < 1 Then _
        InvalidInput "Граница поиска, допуски и число итераций должны быть положительными."
    Set mSolver = solver: Set mPath = path: Set mPolicy = policy: Set mBudget = budget
    Set mProgress = progress
    If Not IsFiniteDouble(stepErrorShare) Or stepErrorShare < 0# Or stepErrorShare > 1# Then _
        InvalidInput "Доля численного допуска шага должна быть от нуля до единицы."
    mStepErrorShare = stepErrorShare ' Ноль сохраняет прежний полный поиск; положительная доля ограничивает прогноз при уточнении всего пути.
    mUsePhaseWindow = allowPhaseWindow
    mUseSignedSteelTerminal = useSignedSteelTerminal
    mUseSteelResolutionFloor = useSignedSteelTerminal And useSteelResolutionFloor
    mTryOrdinary = tryOrdinaryCorrection
    mPredictionHistoryFallbacks = 0
    mSecantTrials = 0: mSecantSolved = 0
    mLastShortSecantIndex = 0: mShortSecantGrowthAttempts = 0: mShortSecantGrowthAccepted = 0
    mTurnChecks = 0: mTurnSolved = 0
    mOriginalForecastAttempts = 0: mOriginalForecastAccepted = 0: mRefinementRebases = 0
    mPreviousPhaseWidth = 0#: mPhaseStepOnBranch = False
    mRecentPhaseRejectionSteps = 0
    mCompressionAdvanceActive = False: mCompressionSignPlanes = False: mCompressionAdvances = 0
    mRisingCompressionRearm = 0: mRisingCompressionProbes = 0: mRisingCompressionAccepted = 0
    mPostTurnPhaseWidth = 0#
    mRectangularAttempts = 0: mRectangularAccepted = 0
    Set mMeta = New CResultMeta: Set mFields = New Collection: Set mTrace = New CCoupledLoadTrace
    path.Components mOffset, mDirection
    mMaximum = maximum: mAbsolute = absoluteTolerance: mRelative = relativeTolerance: mIterations = iterations
    mReady = True
End Sub

' Продолжает собственный силовой префикс; входные коллекции не изменяются.
Friend Sub Follow(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        Optional ByVal designBranch As CCoupledLoadContinuation = Nothing, Optional ByVal allowSlowWindowRetry As Boolean = False)
    If Not mReady Or mFollowed Then InvalidInput "Начните отдельный подготовленный регулятор для новой ветви."
    Set mDesignBranch = designBranch
    mTrackWindowRetry = allowSlowWindowRetry And mUsePhaseWindow And Not mPolicy.StopAfterFirstPeak
    mFollowed = True
    If fields Is Nothing Or trace Is Nothing Then InvalidInput "Не передана начальная силовая история."
    If fields.Count < 2 Or fields.Count <> trace.Count Then InvalidInput "Для продолжения нужны не менее двух согласованных полей."
    CopyInitial fields, trace
    On Error GoTo Interrupted
    If mBudget.IsExpired Then StopUnfinished True: Exit Sub
    Dim fraction As Double, factor As Double, field() As Double
    mTrace.ReadPoint mTrace.Count, fraction, factor
    If fraction <> 1# Then
        StopUnfinished False, "Постоянная часть нагрузки ещё не приложена полностью."
        Exit Sub
    End If
    If mVariableStart >= mFields.Count Or mPeak <= 0# Then
        StopUnfinished False, "Нет двух принятых полей после приложения постоянной нагрузки."
        Exit Sub
    End If
    mSolver.SetWallBudget mBudget
    If Not mSolver.ReplayAcceptedFields(mFields, mFields.Count) Then
        StopUnfinished mBudget.IsExpired, "Не восстановлена начальная история материалов."
        Exit Sub
    End If
    mSolver.UseJointSpectralTangent
    If FinishPathOrigin(factor) Then Exit Sub
    If StopAtObservedDrop(factor) Then Exit Sub
    If FinishMaterialEnd Then Exit Sub
    If FinishSearchBound(factor) Then Exit Sub
    Dim stepStarted As Double, previousWindowCount As Long, retryReason As String
    Do
        NotifyProgress
        If mBudget.IsExpired Then StopUnfinished True: Exit Sub
        If mTrackWindowRetry Then
            stepStarted = mBudget.ElapsedSeconds: previousWindowCount = mWindowAccepted
        End If
        If Not AdvanceContinuation(factor) Then
            StopUnfinished mBudget.IsExpired
            Exit Sub
        End If
        If Not mDesignBranch Is Nothing Then
            If mDesignBranch.HasTargetCheckpoint Then Exit Sub
        End If
        If FinishPathOrigin(factor) Then Exit Sub
        If FinishMaterialEnd Then Exit Sub
        If StopAtObservedDrop(factor) Then Exit Sub
        If FinishSearchBound(factor) Then Exit Sub
        If mTrackWindowRetry Then
            If SlowWindowNeedsRetry(factor, stepStarted, previousWindowCount, retryReason) Then
                StopUnfinished False, retryReason
                Exit Sub
            End If
        End If
    Loop
    Exit Sub
Interrupted:
    Dim number As Long, source As String, reason As String
    number = Err.Number: source = Err.Source: reason = Err.Description
    If mBudget.IsExpired Then
        mSolver.DiscardStep
        StopUnfinished True
        Exit Sub
    End If
    Err.Raise number, source, reason
End Sub

' Сопоставляет скорость принятых приращений окна и обычного корректора.
' При устойчивом замедлении возвращает управление до исчерпания общего срока, сохраняя проверенные поля.
Private Function SlowWindowNeedsRetry(ByVal factor As Double, ByVal started As Double, ByVal windowBefore As Long, _
        ByRef reason As String) As Boolean
    Dim elapsed As Double: elapsed = mBudget.ElapsedSeconds
    If elapsed >= WINDOW_RETRY_LATEST_SHARE * mBudget.MaximumSeconds Then
        mTrackWindowRetry = False
        Exit Function
    End If
    Dim spent As Double: spent = elapsed - started
    If spent <= 0# Or mFields.Count < 2 Or mDesignIndex = 0 Then Exit Function
    Dim previous() As Double, current() As Double, rate As Double, index As Long
    previous = mFields(mFields.Count - 1): current = mFields(mFields.Count)
    rate = mSolver.SpatialFieldDistance(previous, current) / spent
    If mWindowAccepted = windowBefore Then
        mWindowStepCount = 0
        index = 1 + (mOrdinaryStepCount Mod 3)
        mOrdinaryStepRates(index) = rate: mOrdinaryStepCount = mOrdinaryStepCount + 1
        Exit Function
    End If
    If mWindowStepCount = 0 Then
        mOrdinaryReferenceRate = 0#
        If mOrdinaryStepCount >= 3 Then mOrdinaryReferenceRate = MedianStepRate(mOrdinaryStepRates)
    End If
    index = 1 + (mWindowStepCount Mod 3)
    mWindowStepRates(index) = rate: mWindowStepSeconds(index) = spent: mWindowStepCount = mWindowStepCount + 1
    If mWindowStepCount < 3 Or mOrdinaryReferenceRate <= 0# Or factor <> mPeak Then Exit Function
    If mWindowStepSeconds(1) + mWindowStepSeconds(2) + mWindowStepSeconds(3) < _
            WINDOW_RETRY_MINIMUM_SHARE * mBudget.MaximumSeconds Then Exit Function
    Dim ratio As Double: ratio = MedianStepRate(mWindowStepRates) / mOrdinaryReferenceRate
    If ratio > WINDOW_SLOWDOWN Then Exit Function
    reason = "Замедление оконной фазы на " & CStr(elapsed) & " с. Отношение скоростей поля " & CStr(ratio) & "."
    SlowWindowNeedsRetry = True
End Function

' Берёт медиану трёх последних скоростей, исключая наибольшую и наименьшую.
Private Function MedianStepRate(ByRef values() As Double) As Double
    Dim lo As Double, hi As Double
    lo = GeomMin(values(1), GeomMin(values(2), values(3)))
    hi = GeomMax(values(1), GeomMax(values(2), values(3)))
    MedianStepRate = values(1) + values(2) + values(3) - lo - hi
End Function

' Сначала продолжает выбранную оконную фазу. При отказе обычный шаг получает ту же принятую ревизию.
Private Function AdvanceContinuation(ByRef factor As Double) As Boolean
    Dim recoverReactions As Boolean
    If mPeak > 0# Then recoverReactions = (mPeak - factor > mPolicy.PeakTolerance(mPeak))
    mSolver.RecoverPostPeakReactions = recoverReactions
    If TryAdvanceWidenedPhase(factor) Then AdvanceContinuation = True: Exit Function
    If TryAdvanceDistributedPhase(factor) Then AdvanceContinuation = True: Exit Function
    If TryAdvanceNearLoadTurn(factor) Then AdvanceContinuation = True: Exit Function
    If TryAdvanceAtRisingCompressionPlateau(factor) Then AdvanceContinuation = True: Exit Function
    If TryAdvanceAfterBoundedForecast(factor) Then AdvanceContinuation = True: Exit Function
    If mBudget.IsExpired Then Exit Function
    If mUsePhaseWindow And mDesignBranch Is Nothing Then
        If mWindowWidth <= 0# Then
            mWindowWidth = InitialWindowWidth(factor)
            If mWindowWidth > 0# Then
                If mWindowFirstIndex = 0 Then mWindowFirstIndex = mFields.Count
                mWindowUseLastStep = False: mWindowTurned = False
                mStableWindowSteps = 0
                mWindowArcCalls = 0: mWindowArcNorm = -1#
            End If
        End If
        If mWindowWidth > 0# Then
            If WindowRecoveredAfterTurn(factor) Then
                ' Обычная поправка после восстановления роста начинается с той же принятой ревизии.
                Dim revisionBeforeTurn As Long: revisionBeforeTurn = mSolver.AcceptedRevision
                If AdvanceField(factor) Then
                    mWindowWidth = 0#: mWindowRearmIndex = mFields.Count + 3
                    AdvanceContinuation = True: Exit Function
                End If
                If mSolver.AcceptedRevision <> revisionBeforeTurn Then InvalidInput "Отказ обычного шага изменил историю материала."
                mSolver.DiscardStep
                If mBudget.IsExpired Then Exit Function
            End If
            If AdvanceWindow(factor) Then AdvanceContinuation = True: Exit Function
            mSolver.DiscardStep
            mWindowWidth = 0#: mWindowRearmIndex = mFields.Count + 3 ' Для нового выбора нужны три новых приращения обычного шага.
            If mBudget.IsExpired Then Exit Function
            mWindowReturns = mWindowReturns + 1
        End If
    End If
    AdvanceContinuation = AdvanceField(factor)
End Function

' Однократно пробует управление сжатием при росте нагрузки и резком ослаблении роста той же деформации.
' После подтверждённого шага возвращает обычную политику продолжения. Допуски приёмки общие для всех путей.
Private Function TryAdvanceAtRisingCompressionPlateau(ByRef factor As Double) As Boolean
    Dim index As Long: index = mFields.Count
    If mDesignIndex = 0 Or index < mDesignIndex + 3 Then Exit Function
    If factor <> mPeak Or index < mRisingCompressionRearm Or mRisingCompressionProbes >= RISING_COMPRESSION_PROBE_LIMIT Then Exit Function
    If mBudget.IsExpired Then Exit Function
    Dim fraction As Double, priorLoad As Double, use As Double, point As Long, station As Long
    Dim kind As ECoupledPhysicalLimitKind
    mTrace.ReadPoint index - 1, fraction, priorLoad
    If fraction <> 1# Or factor <= priorLoad Then Exit Function
    use = mSolver.GoverningMaterialUse(True, point, kind, criticalStation:=station)
    If kind <> cplConcreteCompression Or use < RISING_COMPRESSION_START Or use >= RISING_COMPRESSION_END Then Exit Function
    Dim anchor() As Double, previous() As Double, older() As Double
    Dim value As Double, past As Double, earlier As Double, limit As Double
    Dim material As CCoupledFieldMaterialControl
    Set material = mSolver.CreateFieldMaterialControl(point, station, kind)
    If material Is Nothing Then Exit Function
    limit = material.LimitValue
    anchor = mFields(index): previous = mFields(index - 1): older = mFields(index - 2)
    If Not mSolver.TryReadFieldCompression(point, station, anchor, value) Then Exit Function
    If Not mSolver.TryReadFieldCompression(point, station, previous, past) Then Exit Function
    If Not mSolver.TryReadFieldCompression(point, station, older, earlier) Then Exit Function
    Dim threshold As Double: threshold = RISING_COMPRESSION_PLATEAU_SHARE * (limit - value)
    If Abs(value - past) > threshold Or past - earlier <= threshold Then Exit Function

    Dim outer As CCoupledWallBudget, child As New CCoupledWallBudget, revision As Long
    Dim admitted As Boolean, priorActive As Boolean, priorSigns As Boolean
    Set outer = mBudget: child.Initialize RISING_COMPRESSION_PROBE_SECONDS, outer
    revision = mSolver.AcceptedRevision
    priorActive = mCompressionAdvanceActive: priorSigns = mCompressionSignPlanes
    mRisingCompressionRearm = index + RISING_COMPRESSION_REARM_FIELDS
    mRisingCompressionProbes = mRisingCompressionProbes + 1
    On Error GoTo Failed
    Set mBudget = child: mSolver.SetWallBudget child
    mCompressionAdvanceActive = True ' Первая проба сохраняет ширину последнего принятого шага.
    admitted = TryAdvanceCompression(factor)
Finished:
    Set mBudget = outer: mSolver.SetWallBudget outer
    mCompressionAdvanceActive = priorActive: mCompressionSignPlanes = priorSigns
    If admitted Then
        mRisingCompressionAccepted = mRisingCompressionAccepted + 1
    Else
        If mSolver.AcceptedRevision <> revision Then InvalidInput "Неудачная проба сжатия изменила историю."
        mSolver.DiscardStep
    End If
    TryAdvanceAtRisingCompressionPlateau = admitted
    Exit Function
Failed:
    Dim number As Long, source As String, description As String
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = vbObjectError + 1874 And child.IsExpired Then Resume Finished
    Set mBudget = outer: mSolver.SetWallBudget outer
    mCompressionAdvanceActive = priorActive: mCompressionSignPlanes = priorSigns
    Err.Raise number, source, description
End Function

' Проверяет расширение фазы, если поле стало двигаться медленнее при сохранении наклона нагрузки.
Private Function TryAdvanceWidenedPhase(ByRef factor As Double) As Boolean
    If mPolicy.StopAfterFirstPeak Then Exit Function
    Dim index As Long: index = mFields.Count
    If mWidenedPhaseTried Or mDesignIndex <= 0 Or index <= mDesignIndex + 2 Or mBudget.IsExpired Then Exit Function
    If factor <> mPeak Or mBudget.SecondsRemainingAt(Timer) <= WIDENED_PHASE_SECONDS Then Exit Function
    Dim older() As Double, prior() As Double, anchor() As Double, change() As Double, phase() As Double, seed() As Double
    Dim fraction As Double, earlier As Double, preceding As Double, initialWidth As Double, priorWidth As Double
    Dim initialSlope As Double, priorSlope As Double, origin As Double, spacing As Double, width As Double, i As Long
    mTrace.ReadPoint index - 2, fraction, earlier
    If fraction <> 1# Then Exit Function
    mTrace.ReadPoint index - 1, fraction, preceding
    If fraction <> 1# Or earlier >= preceding Or preceding >= factor Then Exit Function
    older = mFields(index - 2): prior = mFields(index - 1): anchor = mFields(index)
    initialWidth = mSolver.SpatialFieldDistance(prior, anchor): priorWidth = mSolver.SpatialFieldDistance(older, prior)
    If initialWidth <= 0# Or priorWidth <= 0# Or initialWidth > priorWidth / Sqr(STEP_GROWTH) Then Exit Function
    initialSlope = (factor - preceding) / initialWidth: priorSlope = (preceding - earlier) / priorWidth
    If initialSlope < 0.8 * priorSlope Then Exit Function
    Dim point As Long, station As Long, measure As Double, limit As Double
    If Not mSolver.TrySelectASDCompressionControl(point, station, measure, limit, requireNonlinearCompression:=True) Then Exit Function
    If Not mSolver.AcceptedFieldNeedsBalance(mOffset, mDirection, factor, anchor, mAbsolute, mRelative) Then Exit Function
    change = anchor: seed = anchor
    For i = 1 To UBound(anchor)
        change(i) = anchor(i) - prior(i)
        seed(i) = anchor(i) + STEP_GROWTH * change(i)
    Next i
    If Not mSolver.SelectSpatialDirectionControl(prior, anchor, change, phase, origin, spacing) Then Exit Function
    width = STEP_GROWTH * spacing
    Dim guess As Double, reached As Double, child As New CCoupledWallBudget, revision As Long, mask As Long
    Dim solved As Boolean, admitted As Boolean, moved As Double, forward As Double, use As Double
    guess = factor + STEP_GROWTH * (factor - preceding)
    revision = mSolver.AcceptedRevision: mask = mSolver.JointSpectralTangentMask
    child.Initialize WIDENED_PHASE_SECONDS, mBudget
    mWidenedPhaseTried = True
    On Error GoTo FailedWide
    mSolver.DiscardStep: mSolver.SetWallBudget child: mSolver.UseJointSpectralTangent
    solved = mSolver.TryFixedPhaseCorrection(mOffset, mDirection, phase, origin + width, factor, width, _
        seed, guess, reached, mAbsolute, mRelative, 48, 76, quadraticPhaseShare:=STEP_GROWTH)
FinishWide:
    mSolver.UseJointSpectralTangent mask: mSolver.SetWallBudget mBudget
    If revision <> mSolver.AcceptedRevision Then InvalidInput "Расширенная фаза изменила историю до приёмки."
    If solved And reached > factor And reached <= mMaximum And Not mBudget.IsExpired Then
        use = mSolver.GoverningMaterialUse(False)
        admitted = AcceptWindowTrial(prior, anchor, phase, origin, origin + width, width, spacing, factor, _
            seed, reached, wcOrdinary, revision, moved, forward)
    End If
    If admitted Then
        mDistributedPhaseActive = True
        mWidenedPhaseAccepted = True
        factor = reached: TryAdvanceWidenedPhase = True
    Else
        mSolver.DiscardStep
    End If
    Exit Function
FailedWide:
    If Err.Number = vbObjectError + 1874 And child.IsExpired Then Resume FinishWide
    Dim number As Long, source As String, description As String
    number = Err.Number: source = Err.Source: description = Err.Description
    mSolver.UseJointSpectralTangent mask: mSolver.SetWallBudget mBudget
    Err.Raise number, source, description
End Function

' Продолжает широкую фазу с приоритетом предыдущей материальной координаты.
Private Function TryAdvanceDistributedPhase(ByRef factor As Double) As Boolean
    If Not mDistributedPhaseActive Or mPolicy.StopAfterFirstPeak Or mBudget.IsExpired Then Exit Function
    If mBudget.SecondsRemainingAt(Timer) <= 4# Then Exit Function
    Dim index As Long, previous() As Double, anchor() As Double, phase() As Double, direction() As Double
    Dim prior As Double, earlier As Double, fraction As Double, rise As Double, priorRise As Double, spacing As Double
    Dim i As Long, origin As Double, priorUse As Double
    index = mFields.Count: previous = mFields(index - 1): anchor = mFields(index)
    mTrace.ReadPoint index - 1, fraction, prior
    If fraction <> 1# Then Exit Function
    mTrace.ReadPoint index - 2, fraction, earlier
    If fraction <> 1# Then Exit Function
    rise = factor - prior: priorRise = prior - earlier
    spacing = mSolver.SpatialFieldDistance(previous, anchor)
    If spacing <= 0# Then Exit Function
    priorUse = mSolver.GoverningMaterialUse(True)
    Dim state As Variant, mode As Long, share As Double, work As New CCoupledWallBudget, child As CCoupledWallBudget
    Dim field() As Double, reached As Double, width As Double, moved As Double, forward As Double, used As Double
    Dim revision As Long, mask As Long, found As Boolean, admitted As Boolean, chartReady As Boolean
    Dim size As Long, actualWidth As Double
    revision = mSolver.AcceptedRevision: mask = mSolver.JointSpectralTangentMask: work.Initialize DISTRIBUTED_PHASE_SECONDS, mBudget
    Dim sequence As Variant
    On Error GoTo Failed
    If factor = mPeak And rise > 0# And priorRise > 0# Then
        sequence = Array(Array(1, 2#), Array(0, 1#), Array(1, 0.5))
    ElseIf rise > 0# And priorRise > 0# Then
        sequence = Array(Array(1, 2#), Array(0, 1#), Array(1, 0.5), Array(0, 0.5))
    ElseIf priorUse >= DISTRIBUTED_PHASE_MATERIAL_BAND Then
        sequence = Array(Array(0, 1#), Array(1, 0.5), Array(0, 0.25), Array(1, 1#))
    Else
        sequence = Array(Array(1, 0.5), Array(0, 0.5), Array(1, 1#), Array(0, 1#))
    End If
    For Each state In sequence
        If work.SecondsRemainingAt(Timer) <= 0.5 Then Exit For
        mode = CLng(state(0)): share = CDbl(state(1)): width = share * spacing
        If mode = 0 Then
            direction = anchor
            For i = 1 To UBound(anchor): direction(i) = (anchor(i) - previous(i)) / spacing: Next i
            chartReady = mSolver.SelectSpatialDirectionControl(previous, anchor, direction, phase, origin, actualWidth)
        Else
            chartReady = mSolver.TryDistributedTensionDirection(previous, anchor, direction, phase, origin, actualWidth)
        End If
        If chartReady Then
            field = anchor: size = mSolver.PhysicalDegreeCount
            For i = 1 To size: field(i) = anchor(i) + width * direction(i): Next i
            For i = size + 1 To UBound(field): field(i) = 0#: Next i ' Реакции линейны и определяются при поправке.
            reached = GeomMax(factor * 0.1, factor + share * rise)
            Set child = New CCoupledWallBudget: child.Initialize DISTRIBUTED_TRIAL_SECONDS, work
            mDistributedPhaseAttempts = mDistributedPhaseAttempts + 1
            mSolver.DiscardStep: mSolver.SetWallBudget child: mSolver.UseJointSpectralTangent
            found = TryDistributedPhaseTrial(previous, anchor, phase, width, field, reached, child)
            mSolver.SetWallBudget work: mSolver.UseJointSpectralTangent mask
            If mSolver.AcceptedRevision <> revision Then InvalidInput "Фазовая проба изменила историю до приёмки."
            used = 0#
            If found And reached > 0# And reached <= mMaximum And Not work.IsExpired Then
                used = mSolver.GoverningMaterialUse(False)
                moved = mSolver.SpatialFieldDistance(anchor, field)
                admitted = (used <= 1# And moved > 0# And moved <= 2# * width)
                If admitted Then admitted = mSolver.SpatialIncrementAdvances(previous, anchor, field, forward, actualWidth)
                If admitted Then admitted = forward >= 0.5 * moved And mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1#
            End If
            If admitted Then Exit For
        End If
    Next state
    mSolver.SetWallBudget mBudget: mSolver.UseJointSpectralTangent mask
    If admitted And Not mBudget.IsExpired Then
        admitted = AcceptWindowTrial(previous, anchor, phase, origin, origin + width, width, spacing, factor, _
            field, reached, wcOrdinary, revision, moved, forward)
        If admitted Then
            mDistributedPhaseAccepted = mDistributedPhaseAccepted + 1
            factor = reached: TryAdvanceDistributedPhase = True: Exit Function
        End If
    End If
    mDistributedPhaseActive = False: mSolver.DiscardStep
    Exit Function
Failed:
    Dim number As Long, problem As String, source As String
    number = Err.Number: problem = Err.Description: source = Err.Source
    mSolver.SetWallBudget mBudget: mSolver.UseJointSpectralTangent mask
    Err.Raise number, source, problem
End Function

' Отказ отдельной пробы возвращает управление общему ограниченному поиску.
Private Function TryDistributedPhaseTrial(ByRef previous() As Double, ByRef anchor() As Double, ByRef phase() As Double, _
        ByVal width As Double, ByRef field() As Double, ByRef factor As Double, ByVal budget As CCoupledWallBudget) As Boolean
    On Error GoTo FailedTrial
    TryDistributedPhaseTrial = mSolver.TryDistributedPhaseCorrection(mOffset, mDirection, previous, anchor, phase, width, _
        field, factor, mAbsolute, mRelative)
    Exit Function
FailedTrial:
    If Err.Number = vbObjectError + 1874 And Err.Source = "CCoupledWallBudget" And budget.IsExpired Then
        mSolver.DiscardStep
    Else
        Err.Raise Err.Number, Err.Source, Err.Description
    End If
End Function

' По двум секущим выбирает короткую материальную пробу на восходящем участке.
' После первого принятого поля уточняет силовой прогноз на следующем приращении.
Private Function NearLoadTurnCorrection(ByVal factor As Double, ByVal index As Long) As ECoupledForecastCorrection
    If mDesignIndex <= 0 Or index <= mDesignIndex + 2 Or mBudget.IsExpired Then Exit Function
    If mBoundedForecastStage = cfcBoundedMinimax Or factor <> mPeak Or index = mBoundedForecastAnchor Then Exit Function
    Dim fraction As Double, olderLoad As Double, priorLoad As Double
    mTrace.ReadPoint index - 2, fraction, olderLoad
    If fraction <> 1# Then Exit Function
    mTrace.ReadPoint index - 1, fraction, priorLoad
    If fraction <> 1# Or olderLoad >= priorLoad Or priorLoad >= factor Then Exit Function
    If mBoundedForecastStage = cfcBoundedTrust Then
        If index = mBoundedForecastAnchor + 1 Then NearLoadTurnCorrection = cfcBoundedMinimax
        Exit Function
    End If
    Dim older() As Double, prior() As Double, anchor() As Double, preceding As Double, recent As Double
    Dim firstSlope As Double, lastSlope As Double, turnDistance As Double
    older = mFields(index - 2): prior = mFields(index - 1): anchor = mFields(index)
    preceding = mSolver.SpatialFieldDistance(older, prior): recent = mSolver.SpatialFieldDistance(prior, anchor)
    If GeomMin(preceding, recent) <= 0# Then Exit Function
    firstSlope = (priorLoad - olderLoad) / preceding: lastSlope = (factor - priorLoad) / recent
    If firstSlope <= lastSlope Then Exit Function
    turnDistance = 0.5 * (preceding + recent) * lastSlope / (firstSlope - lastSlope)
    If turnDistance <= LOAD_TURN_STEP_SHARE * recent Then NearLoadTurnCorrection = cfcBoundedTrust
End Function

' Пробует рост нагрузки у поворота, сохраняя исходные критерии материала, равновесия и направления поля.
Private Function TryAdvanceNearLoadTurn(ByRef factor As Double) As Boolean
    Dim index As Long: index = mFields.Count
    Dim correction As ECoupledForecastCorrection: correction = NearLoadTurnCorrection(factor, index)
    If correction = cfcNone Then Exit Function
    Dim point As Long, side As Long, historic As Double, limit As Double
    ' Материальная координата уместна только после выхода определяющего сжатия из упругой ветви.
    If Not mSolver.TrySelectASDCompressionControl(point, side, historic, limit, requireNonlinearCompression:=True) Then Exit Function
    Dim prior() As Double, anchor() As Double, initial() As Double, motion() As Double, i As Long
    Dim fraction As Double, previousLoad As Double, share As Double, predictedLoad As Double
    prior = mFields(index - 1): anchor = mFields(index): motion = anchor: initial = anchor
    mTrace.ReadPoint index - 1, fraction, previousLoad
    share = LOAD_TURN_STEP_SHARE / CDbl(correction)
    For i = 1 To UBound(anchor)
        motion(i) = anchor(i) - prior(i)
        initial(i) = anchor(i) + share * motion(i)
    Next i
    predictedLoad = factor + share * (factor - previousLoad)
    Dim phase() As Double, origin As Double, spacing As Double, width As Double, target As Double
    If Not mSolver.SelectSpatialDirectionControl(prior, anchor, motion, phase, origin, spacing) Then Exit Function
    width = share * mSolver.SpatialFieldDistance(prior, anchor)
    If Not mSolver.TryReadFieldCompression(point, side, initial, target) Then Exit Function
    target = GeomMin(target, 0.995 * limit)
    If target <= historic Then Exit Function
    Dim material As CCoupledFieldMaterialControl
    Set material = mSolver.CreateFieldMaterialControl(point, side, cplConcreteCompression)
    If material Is Nothing Then Exit Function
    material.SetTarget target
    mBoundedForecastAnchor = index

    Dim child As New CCoupledWallBudget, tangentMask As Long, revision As Long
    Dim candidate() As Double, actual() As Double, reached As Double, moved As Double, advance As Double, support As Double
    Dim admitted As Boolean, use As Double, equilibrium As Double
    revision = mSolver.AcceptedRevision: tangentMask = mSolver.JointSpectralTangentMask
    child.Initialize LOAD_TURN_SECONDS, mBudget
    On Error GoTo Failed
    mBoundedForecastAttempts = mBoundedForecastAttempts + 1
    mSolver.DiscardStep
    mSolver.SetWallBudget child
    mSolver.UseJointSpectralTangent
    If mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, origin + width, predictedLoad, reached, _
            initial, width, mAbsolute, mRelative, 48, constraint:=material, refinedControl:=True, _
            acceptedFieldRadius:=2# * width, acceptedLambda:=factor, affineFieldForecast:=(correction = cfcBoundedTrust), _
            rectangularFieldCorrection:=True, maximumFieldCalls:=2 * LOAD_TURN_TRUST_CALLS, _
            trustOnlyCalls:=LOAD_TURN_TRUST_CALLS, forecastCorrection:=correction) Then
        mSolver.CopyTrial candidate, actual
        moved = mSolver.SpatialFieldDistance(anchor, candidate)
        use = mSolver.GoverningMaterialUse(False)
        equilibrium = mSolver.CandidateEquilibriumUse(mAbsolute, mRelative)
        If mSolver.SpatialIncrementAdvances(prior, anchor, candidate, advance, support) Then
            admitted = (moved <= 2# * width And advance >= LOAD_TURN_STEP_SHARE * GeomMax(width, moved) And _
                use <= 1# And equilibrium <= 1# And reached > factor And reached <= mMaximum)
        End If
    End If
Finished:
    mSolver.UseJointSpectralTangent tangentMask
    mSolver.SetWallBudget mBudget
    If revision <> mSolver.AcceptedRevision Then InvalidInput "Поправка прогноза изменила принятую историю."
    If Not admitted Or mBudget.IsExpired Then
        mSolver.DiscardStep
        Exit Function
    End If
    CacheTrialPrefix index + 1, True
    mPreviousPhaseWidth = 0#: mPhaseStepOnBranch = False: mContinueTensionPhase = False
    mCompressionAdvanceActive = False: mCompressionSignPlanes = False
    mPhaseAfterCompression = False: mPostTurnPhaseWidth = 0#
    mWindowWidth = 0#: mWindowRearmIndex = index + 3
    mActual = actual
    mSolver.AcceptStep: mFields.Add candidate: mTrace.Add 1#, reached: mAccepted = mAccepted + 1
    mPeak = reached: mPeakIndex = mFields.Count: mPeakActual = actual
    mBoundedForecastStage = correction
    factor = reached: TryAdvanceNearLoadTurn = True
    Exit Function
Failed:
    Dim number As Long, problem As String, source As String
    number = Err.Number: problem = Err.Description: source = Err.Source
    If number = vbObjectError + 1874 And child.IsExpired Then Resume Finished
    mSolver.UseJointSpectralTangent tangentMask
    mSolver.SetWallBudget mBudget
    Err.Raise number, source, problem
End Function

' Пробует первую фазу после уточнённого прогноза. Успех возвращает управление обычному продолжению поля.
Private Function TryAdvanceAfterBoundedForecast(ByRef factor As Double) As Boolean
    If mBoundedForecastStage <> cfcBoundedMinimax Or mBoundedOutgoingTried Or mBudget.IsExpired Then Exit Function
    Dim index As Long: index = mFields.Count
    If index <> mBoundedForecastAnchor + 1 Then Exit Function
    Dim prior() As Double, anchor() As Double, seed() As Double, movement() As Double, normal() As Double
    Dim earlier As Double, fraction As Double, origin As Double, spacing As Double
    Dim width As Double, target As Double, predicted As Double, reached As Double, i As Long
    mTrace.ReadPoint index - 1, fraction, earlier
    If fraction <> 1# Then Exit Function
    prior = mFields(index - 1): anchor = mFields(index): seed = anchor: movement = anchor
    For i = 1 To UBound(anchor)
        movement(i) = anchor(i) - prior(i)
        seed(i) = anchor(i) + OUTGOING_PHASE_SHARE * movement(i)
    Next i
    If Not mSolver.SelectSpatialDirectionControl(prior, anchor, movement, normal, origin, spacing) Then Exit Function
    width = OUTGOING_PHASE_SHARE * spacing: target = origin + width
    predicted = factor + OUTGOING_PHASE_SHARE * (factor - earlier)
    mBoundedOutgoingTried = True

    Dim child As New CCoupledWallBudget, revision As Long, mask As Long
    Dim solved As Boolean, distance As Double, forward As Double
    revision = mSolver.AcceptedRevision: mask = mSolver.JointSpectralTangentMask
    child.Initialize OUTGOING_PHASE_SECONDS, mBudget
    On Error GoTo Failed
    mSolver.DiscardStep
    mSolver.SetWallBudget child
    mSolver.UseJointSpectralTangent
    solved = mSolver.TryFixedPhaseCorrection(mOffset, mDirection, normal, target, factor, width, _
        seed, predicted, reached, mAbsolute, mRelative, 48, 76, quadraticPhaseShare:=OUTGOING_PHASE_SHARE)
FinishTrial:
    mSolver.UseJointSpectralTangent mask
    mSolver.SetWallBudget mBudget
    If mSolver.AcceptedRevision <> revision Then InvalidInput "Фазовая поправка изменила историю до приёмки."
    If solved And Not mBudget.IsExpired Then
        TryAdvanceAfterBoundedForecast = AcceptWindowTrial(prior, anchor, normal, origin, target, width, spacing, factor, _
            seed, reached, wcOrdinary, revision, distance, forward)
    End If
    If TryAdvanceAfterBoundedForecast Then
        factor = reached
    Else
        mSolver.DiscardStep
    End If
    Exit Function
Failed:
    Dim number As Long, source As String, description As String
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = vbObjectError + 1874 And child.IsExpired Then Resume FinishTrial
    mSolver.UseJointSpectralTangent mask
    mSolver.SetWallBudget mBudget
    Err.Raise number, source, description
End Function

' После поворота ждёт спада и восстановления прежнего максимума на той же ветви.
Private Function WindowRecoveredAfterTurn(ByVal factor As Double) As Boolean
    If mWindowTurned Then
        mWindowTurnPeak = factor: mWindowTurnDeclined = False
        Exit Function
    End If
    If Not mWindowUseLastStep Or mWindowTurnPeak <= 0# Then Exit Function
    If factor < mWindowTurnPeak Then mWindowTurnDeclined = True
    If Not mWindowTurnDeclined Or factor <= mWindowTurnPeak Or factor <> mPeak Then Exit Function
    mWindowTurnPeak = 0#: mWindowTurnDeclined = False
    WindowRecoveredAfterTurn = True
End Function

' Переключает фазу только после заданного НДС, при резком замедлении прироста нагрузки и её наклона по полю.
Private Function InitialWindowWidth(ByVal factor As Double) As Double
    Dim index As Long: index = mFields.Count
    If mDesignIndex <= 0 Or index - mDesignIndex < LONG_WINDOW Or factor <> mPeak Or index < mWindowRearmIndex Then Exit Function
    If mBudget.IsExpired Then Exit Function
    Dim fraction As Double, history(0 To 3) As Double, i As Long
    history(3) = factor
    For i = 0 To 2
        mTrace.ReadPoint index - 3 + i, fraction, history(i)
        If fraction <> 1# Then Exit Function
    Next i
    Dim earlier As Double, prior As Double, latest As Double
    earlier = history(1) - history(0): prior = history(2) - history(1): latest = factor - history(2)
    If latest < 0# Or GeomMin(earlier, prior) <= 0# Then Exit Function
    If latest > WINDOW_SLOWDOWN * GeomMin(earlier, prior) Then Exit Function
    Dim previous() As Double, field() As Double, lengths(1 To 3) As Double
    previous = mFields(index - 3)
    For i = 1 To 3
        field = mFields(index - 3 + i): lengths(i) = mSolver.SpatialFieldDistance(previous, field)
        If lengths(i) <= 0# Then Exit Function
        previous = field
    Next i
    If latest / lengths(3) > WINDOW_SLOWDOWN * GeomMin(prior / lengths(2), earlier / lengths(1)) Then Exit Function
    InitialWindowWidth = GeomMin(WINDOW_WIDTH, MedianStep(LONG_WINDOW))
End Function

' Укрупняет только шаг вдали от вершины после двух допустимых состояний ниже области её неопределённости.
Private Function WindowWidthLimit(ByVal factor As Double) As Double
    WindowWidthLimit = WINDOW_WIDTH
    If mPeak <= 0# Then Exit Function
    Dim margin As Double, prior As Double, fraction As Double
    margin = mPolicy.PeakTolerance(mPeak)
    If mPeak - factor <= margin Then Exit Function
    mTrace.ReadPoint mFields.Count - 1, fraction, prior
    If fraction = 1# And mPeak - prior > margin Then WindowWidthLimit = 2# * WINDOW_WIDTH
End Function

' Строит следующий шаг по принятой секущей и переключает порядок проб без промежуточного принятия истории.
Private Function AdvanceWindow(ByRef factor As Double) As Boolean
    Dim anchor() As Double, previous() As Double, older() As Double, motion() As Double, phase() As Double
    Dim forecast() As Double, field() As Double, origin As Double, spacing As Double, rate As Double
    Dim start As Long, i As Long, cut As Long, choice As Long, choiceCount As Long, calls As Long, arcCalls As Long, maximumCalls As Long
    Dim width As Double, maximumWidth As Double, coordinate As Double, guess As Double, current As Double, arcNorm As Double
    Dim mode As EWindowCorrection, ready As Boolean, splitArc As Boolean, ordinaryFirst As Boolean, revision As Long
    Dim moved As Double, forward As Double, phaseWidthLimit As Double
    start = CLng(GeomMax(mVariableStart + 1, mFields.Count - (LONG_WINDOW - 1)))
    If mWindowUseLastStep Then start = mFields.Count - 1
    older = mFields(start): anchor = mFields(mFields.Count): previous = mFields(mFields.Count - 1)
    motion = anchor
    For i = 1 To UBound(anchor): motion(i) = anchor(i) - older(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(older, anchor, motion, phase, origin, spacing) Then Exit Function
    rate = WindowLoadRate(start)
    maximumWidth = WindowWidthLimit(factor)
    ' Устойчивая фаза допускает больший шаг до спада; условия выбора корректора остаются прежними.
    phaseWidthLimit = maximumWidth
    If mStableWindowSteps >= WINDOW_GROWTH_CONFIRMATIONS Then phaseWidthLimit = GeomMax(phaseWidthLimit, 2# * WINDOW_WIDTH)
    width = GeomMin(mWindowWidth, phaseWidthLimit)
    maximumCalls = WINDOW_CALLS
    If mIterations < WINDOW_CALLS \ 5 Then maximumCalls = 5 * mIterations
    splitArc = (maximumCalls > WINDOW_DIRECT_CALLS And _
        (mWindowTurned Or (mWindowArcCalls > WINDOW_CALLS \ 2 And mWindowArcNorm > 0#))) ' Порог дорогой пробы независим от настройки бюджета поправки.
    choiceCount = 2
    If splitArc Then choiceCount = 3
    revision = mSolver.AcceptedRevision
    Dim firstWindow As Boolean, ordinaryAtFirstWidth As Boolean
    firstWindow = (mFields.Count = mWindowFirstIndex And mWindowAccepted = 0)
    ' При восстановлении прежней нагрузки сначала проверяем обычную поправку на прогнозируемом поле.
    ordinaryAtFirstWidth = mWindowUseLastStep And (mLastOrdinaryWindowIndex = mFields.Count Or _
        (factor < mPeak And rate > 0# And factor + width * rate >= mPeak))
    Dim firstCut As Long, orderedCut As Long, trialWidth As Double, shortenAfterTurn As Boolean
    ' На повороте направление меняется на масштабе окна, поэтому сначала проверяем меньший шаг.
    If firstWindow And Not splitArc Then
        If WindowExceedsCurvatureScale(previous, anchor, width) Then firstCut = -1
    End If
    ' На растущей ветви новый ход после резкого поворота начинаем с ближайшего окна.
    shortenAfterTurn = (firstCut = 0 And mWindowTurned And factor = mPeak And rate > 0#)
    Dim startCut As Long, useShortEntry As Boolean, shortEntryTrial As Boolean
    useShortEntry = firstWindow And Not splitArc ' На входе в окно сначала проверяем короткую обычную поправку с теми же условиями приёмки.
    startCut = firstCut
    If useShortEntry Then startCut = firstCut - 1
    For orderedCut = startCut To WINDOW_CUTS
        shortEntryTrial = (orderedCut < firstCut)
        cut = orderedCut
        If shortenAfterTurn And orderedCut < 2 Then cut = 1 - orderedCut
        If shortEntryTrial Then cut = 2 ' Четверть ширины. При отказе прежние пробы идут в исходном порядке.
        trialWidth = width / (2# ^ Abs(cut))
        coordinate = origin + trialWidth: forecast = anchor
        For i = 1 To UBound(anchor): forecast(i) = anchor(i) + (trialWidth / spacing) * motion(i): Next i
        guess = GeomMax(factor * 0.1, factor + trialWidth * rate)
        arcCalls = 0: arcNorm = -1#: ordinaryFirst = False
        For choice = 1 To choiceCount
            calls = maximumCalls
            If shortEntryTrial Or cut < 0 Then
                If choice > 1 Then Exit For
                mode = wcOrdinary
            ElseIf splitArc Then
                If choice = 1 Then
                    mode = wcDirect: calls = WINDOW_DIRECT_CALLS
                ElseIf (choice = 2) = ordinaryFirst Then
                    mode = wcOrdinary
                Else
                    mode = wcStages: calls = maximumCalls - arcCalls
                End If
            ElseIf (choice = 1) <> ((cut = 1 And firstWindow) Or (cut = 0 And ordinaryAtFirstWidth)) Then
                mode = wcCombined
            Else
                mode = wcOrdinary
            End If
            ' Не повторяем отвергнутую обычную пробу на той же ширине и предыстории.
            If firstCut < 0 And cut = 1 And mode = wcOrdinary Then GoTo NextChoice
            If useShortEntry And Not shortEntryTrial And cut = 2 And mode = wcOrdinary Then GoTo NextChoice
            If calls <= 0 Then GoTo NextChoice
            If mBudget.IsExpired Then Exit Function
            field = forecast: current = 0#
            mSolver.DiscardStep
            ready = SolveWindowTrial(mode, phase, coordinate, trialWidth, guess, factor, current, field, calls, _
                (maximumWidth > WINDOW_WIDTH), arcCalls, arcNorm)
            If ready Then ready = AcceptWindowTrial(previous, anchor, phase, origin, coordinate, trialWidth, spacing, factor, _
                field, current, mode, revision, moved, forward)
            If mSolver.AcceptedRevision <> revision And Not ready Then InvalidInput "Отказ оконной пробы изменил историю материала."
            If ready Then
                mWindowAccepted = mWindowAccepted + 1
                If mode = wcOrdinary Then mLastOrdinaryWindowIndex = mFields.Count Else mLastOrdinaryWindowIndex = 0
                ' Для роста нужны шаги без деления, близкие к исходному потолку и согласованные с фазой.
                If cut = 0 And trialWidth >= 0.95 * WINDOW_WIDTH And forward >= 0.9 * moved And arcCalls <= WINDOW_GROWTH_CALLS Then
                    mStableWindowSteps = mStableWindowSteps + 1
                Else
                    mStableWindowSteps = 0
                End If
                mWindowArcCalls = 0: mWindowArcNorm = -1#
                If mode <> wcOrdinary Then mWindowArcCalls = arcCalls: mWindowArcNorm = arcNorm
                mWindowTurned = (Not mWindowUseLastStep And forward / moved < Sqr(0.5))
                If mWindowTurned Then mWindowUseLastStep = True
                If mode <> wcOrdinary Then trialWidth = forward
                mWindowWidth = 1.3 * trialWidth
                mLastFailure = vbNullString: mLastTrialAboveMaximum = False
                factor = current: AdvanceWindow = True
                Exit Function
            End If
            If splitArc And choice = 1 Then ordinaryFirst = mWindowTurned Or (arcNorm > 4# * mWindowArcNorm And mWindowArcNorm > 0#)
            mSolver.DiscardStep
NextChoice:
        Next choice
    Next orderedCut
End Function

' Оценивает изменение единичной секущей на длине окна по трём принятым полям.
Private Function WindowExceedsCurvatureScale(ByRef previous() As Double, ByRef anchor() As Double, ByVal width As Double) As Boolean
    Dim earlier() As Double, incoming As Double, outgoing As Double, chord As Double, cosine As Double
    earlier = mFields(mFields.Count - 2)
    incoming = mSolver.SpatialFieldDistance(earlier, previous)
    outgoing = mSolver.SpatialFieldDistance(previous, anchor)
    If GeomMin(incoming, outgoing) <= 0# Then Exit Function
    If 4# * width <= incoming + outgoing Then Exit Function
    chord = mSolver.SpatialFieldDistance(earlier, anchor)
    cosine = (chord * chord - incoming * incoming - outgoing * outgoing) / (2# * incoming * outgoing)
    cosine = GeomMax(-1#, GeomMin(1#, cosine))
    WindowExceedsCurvatureScale = (2# * width * Sqr(2# * (1# - cosine)) > incoming + outgoing)
End Function

' Оценивает секущую по физической длине принятых приращений, сохраняя знак спада.
Private Function WindowLoadRate(ByVal first As Long) As Double
    Dim previous() As Double, field() As Double, prior As Double, current As Double
    Dim fraction As Double, length As Double, numerator As Double, denominator As Double, i As Long
    previous = mFields(first): mTrace.ReadPoint first, fraction, prior
    For i = first + 1 To mFields.Count
        field = mFields(i): mTrace.ReadPoint i, fraction, current
        length = mSolver.SpatialFieldDistance(previous, field)
        numerator = numerator + length * (current - prior): denominator = denominator + length * length
        previous = field: prior = current
    Next i
    If denominator > 0# Then WindowLoadRate = numerator / denominator
End Function

' Читает кандидат с фиксированной координатой или в допустимом диапазоне той же фазы.
Private Function SolveWindowTrial(ByVal mode As EWindowCorrection, ByRef phase() As Double, ByVal coordinate As Double, _
        ByVal width As Double, ByVal guess As Double, ByVal factor As Double, ByRef current As Double, ByRef field() As Double, _
        ByVal calls As Long, ByVal postPeak As Boolean, ByRef arcCalls As Long, ByRef arcNorm As Double) As Boolean
    If mode = wcOrdinary Then
        SolveWindowTrial = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, _
            width, mAbsolute, mRelative, GeomMin(18, mIterations), fullSectionCorrection:=True, useStrainMetric:=True, balanceLinearPhase:=True, _
            acceptedFieldRadius:=2# * width)
        Exit Function
    End If
    Dim control As New CCoupledFieldPhaseControl, corrector As New CCoupledWindowCorrector
    control.Initialize phase, coordinate
    corrector.Configure WINDOW_SPAN, (mode <> wcStages), (mode <> wcDirect), postPeak
    SolveWindowTrial = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, _
        width, mAbsolute, mRelative, (calls + 4) \ 5, constraint:=control, refinedControl:=True, acceptedFieldRadius:=2# * width, _
        acceptedLambda:=factor, maximumFieldCalls:=calls, rectangularFieldCorrection:=True, windowCorrector:=corrector)
    arcCalls = arcCalls + corrector.Evaluations
    mWindowResultantRejections = mWindowResultantRejections + corrector.ResultantRejections
    If corrector.InitialNorm >= 0# Then arcNorm = corrector.InitialNorm
End Function

' Подтверждает равновесие, направление и материальную допустимость до записи новой принятой ревизии.
Private Function AcceptWindowTrial(ByRef previous() As Double, ByRef anchor() As Double, ByRef phase() As Double, _
        ByVal origin As Double, ByVal coordinate As Double, ByVal width As Double, ByVal spacing As Double, _
        ByVal factor As Double, ByRef field() As Double, ByRef current As Double, ByVal mode As EWindowCorrection, _
        ByVal revision As Long, ByRef moved As Double, ByRef forward As Double) As Boolean
    Dim actual() As Double, use As Double, point As Long, side As Long, kind As ECoupledPhysicalLimitKind
    If Not WindowTrialFits(anchor, phase, width, field, current, mode, actual, moved, forward, use, point, side, kind) Then Exit Function
    Dim done As Boolean, original() As Double, originalFactor As Double, foundWidth As Double, foundCoordinate As Double
    If mPolicy.IsMaterialStrainLocalized(use) Then
        foundWidth = width: foundCoordinate = coordinate
        If mode <> wcOrdinary Then foundWidth = forward: foundCoordinate = origin + forward
        original = field: originalFactor = current
        done = TryConfirmPhaseMaterial(previous, anchor, phase, foundCoordinate, foundWidth, spacing, factor, field, current)
        If Not done Then
            field = original: current = originalFactor
            mSolver.DiscardStep
            If Not mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, foundCoordinate, originalFactor, current, _
                    field, foundWidth, mAbsolute, mRelative, 0, checkSeed:=True, refinedControl:=True) Then Exit Function
            If current <> originalFactor Then Exit Function
        End If
        If Not WindowTrialFits(anchor, phase, width, field, current, mode, actual, moved, forward, use, point, side, kind, _
                               localizedMaterialEnd:=done) Then Exit Function
    End If
    If mSolver.AcceptedRevision <> revision Then InvalidInput "Оконная проба изменила историю материала до приёмки."
    If mBudget.IsExpired Then Exit Function
    CacheTrialPrefix mFields.Count + 1, (current > mPeak)
    mPreviousPhaseWidth = 0#: mPhaseStepOnBranch = False: mContinueTensionPhase = False
    mCompressionAdvanceActive = False: mCompressionSignPlanes = False
    mPhaseAfterCompression = False: mPostTurnPhaseWidth = 0#
    mActual = actual
    mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, current: mAccepted = mAccepted + 1
    If current > mPeak Then mPeak = current: mPeakIndex = mFields.Count: mPeakActual = actual
    If done Then StoreAcceptedMaterialEnd current, use, point, side, kind
    AcceptWindowTrial = True
End Function

' Сверяет фактическое движение тензорного поля и показатели того же кандидата после каждой поправки.
Private Function WindowTrialFits(ByRef anchor() As Double, ByRef phase() As Double, ByVal width As Double, _
        ByRef field() As Double, ByVal current As Double, ByVal mode As EWindowCorrection, ByRef actual() As Double, _
        ByRef moved As Double, ByRef forward As Double, ByRef use As Double, ByRef point As Long, ByRef side As Long, _
        ByRef kind As ECoupledPhysicalLimitKind, Optional ByVal localizedMaterialEnd As Boolean = False) As Boolean
    If current <= 0# Or current > mMaximum Then Exit Function
    mSolver.CopyTrial field, actual
    moved = mSolver.SpatialFieldDistance(anchor, field): forward = 0#
    Dim i As Long, roundoff As Double
    For i = 1 To UBound(phase): forward = forward + phase(i) * (field(i) - anchor(i)): Next i
    use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
    If moved <= 0# Or use > 1# Or mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then Exit Function
    If mode = wcOrdinary Then
        WindowTrialFits = (moved <= 2# * width And forward >= 0.5 * GeomMax(moved, width))
    Else
        Dim minimumForward As Double: minimumForward = width
        ' Подтверждённая материальная точка завершает ветвь. Уточнение может укоротить исходный ход окна.
        If localizedMaterialEnd Then minimumForward = 0.5 * width
        roundoff = 0.0000000001 * WINDOW_SPAN * width
        WindowTrialFits = (forward + roundoff >= 0.5 * moved And forward >= minimumForward - roundoff And _
                           forward <= WINDOW_SPAN * width + roundoff)
    End If
End Function

' Завершает материальную ветвь одинаково после обычного шага и после уточнения пика.
Private Function FinishMaterialEnd() As Boolean
    If Not mMaterialEnd Then Exit Function
    If mPeakIndex = mFields.Count Then
        mMeta.SetResult rsSuccess, rcCheckPassed, rkCapacity, "Достигнут материальный предел и максимум прослеженной ветви.", Diagnostics()
    Else
        StopUnfinished False
    End If
    FinishMaterialEnd = True
End Function

' Сохраняет уже проверенное ограничение после принятия шага; сталь использует собственные знаковые пределы.
Private Sub StoreAcceptedMaterialEnd(ByVal factor As Double, ByVal use As Double, ByVal point As Long, _
        ByVal side As Long, ByVal kind As ECoupledPhysicalLimitKind)
    mMaterialEnd = True: mEndPoint = point: mEndKind = kind: mEndSide = side
    mEndUse = use: mEndFactor = factor: mEndMeasure = use * mEndPhysicalLimit
    If kind = cplSteel Then
        Dim stress As Double
        mSolver.ReadAcceptedSteelAt point, side, mEndMeasure, mEndPhysicalLimit, stress
    End If
End Sub

' Сохраняет независимые массивы префикса и точный максимум только полностью приложенного пути.
Private Sub CopyInitial(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace)
    Dim i As Long, j As Long, width As Long, field() As Double, fraction As Double, factor As Double
    For i = 1 To fields.Count
        field = fields(i): trace.ReadPoint i, fraction, factor
        If i = 1 Then width = UBound(field)
        If LBound(field) <> 1 Or UBound(field) <> width Then InvalidInput "Размеры начальных физических полей не согласованы."
        If Not IsFiniteDouble(fraction) Or Not IsFiniteDouble(factor) Then InvalidInput "Начальная история содержит неконечную нагрузку."
        If fraction < 0# Or fraction > 1# Or factor < 0# Or factor > mMaximum Then InvalidInput "Начальная история выходит за заданный диапазон пути."
        For j = 1 To width
            If Not IsFiniteDouble(field(j)) Then InvalidInput "Начальное физическое поле содержит неконечную координату."
        Next j
        mFields.Add field: mTrace.Add fraction, factor
        If fraction = 1# Then
            If mVariableStart = 0 Then mVariableStart = i
            If factor > mPeak Then mPeak = factor: mPeakIndex = i
            If factor = 1# Then mDesignIndex = i
        End If
    Next i
End Sub

' Выбирает направление по последним полям; дробление ограничено числом проверяемых проб.
Private Function AdvanceField(ByRef factor As Double) As Boolean
    If TryAdvanceLocalizedCompression(factor) Then AdvanceField = True: Exit Function
    Dim anchor() As Double, past() As Double, motion() As Double, phase() As Double, forecast() As Double, field() As Double
    Dim coordinate As Double, span As Double, nominal As Double, h As Double, guess As Double, found As Double, moved As Double
    Dim i As Long, cut As Long, older As Long, priorFactor As Double, fraction As Double, use As Double, priorUse As Double
    Dim point As Long, side As Long, kind As ECoupledPhysicalLimitKind, endVerified As Boolean, uncertaintyReady As Boolean
    Dim selected As ICoupledFieldConstraint, plane As CCoupledFieldPhaseControl, material As CCoupledFieldMaterialControl
    Dim bandFloor As Double, materialUse As Double, controlThreshold As Double
    Dim materialAnchor As Double, materialGoal As Double
    Dim materialGradient() As Double, materialSlope As Double, predictionStep As Double, hadMaterialControl As Boolean
    Dim predictor As Long, availableCalls(0 To MAX_STEP_CUTS) As Long, solved As Boolean
    Dim lastLength As Double, desiredCoordinate As Double, tangentPhase() As Double, priorAccepted() As Double, predictionPasses As Long, predictionChange As Double, probeFraction As Double, priorDistance As Double
    Dim tangentForecast() As Double, tangentGuess As Double, tangentStep As Double, tangentTarget As Double
    Dim tangentOrigin As Double, tangentRevision As Long, stepScale As Double
    Dim backboneAvailable As Boolean
    Dim rejectedAtStart As Long, hasRecentRejection As Boolean
    Dim failedShortSecant As Double, shortSecantRevision As Long, shortSecantSolved As Boolean
    Dim triedSecantGrowth As Boolean, grewShortSecant As Boolean
    Dim rebalancedCandidate As Boolean
    rejectedAtStart = mRejected: hasRecentRejection = (mRecentPhaseRejectionSteps > 0)
    If hasRecentRejection Then mRecentPhaseRejectionSteps = mRecentPhaseRejectionSteps - 1
    mLastTrialAboveMaximum = False
    Dim compressionOrderChecked As Boolean, deferCompression As Boolean
    Dim retryRetainedCompression As Boolean, retainedSignPlanes As Boolean
    anchor = mFields(mFields.Count)
    If mCompressionAdvanceActive Then
        retryRetainedCompression = PreferOrdinaryOnCompressionReload(anchor, compressionOrderChecked, deferCompression)
    End If
    If retryRetainedCompression Then
        retainedSignPlanes = mCompressionSignPlanes
        mCompressionAdvanceActive = False: mCompressionSignPlanes = False
        mPhaseAfterCompression = False: mPostTurnPhaseWidth = 0#
    ElseIf TryRetainedCompression(factor, backboneAvailable) Then
        AdvanceField = True: Exit Function
    End If
    If mBudget.IsExpired Then Exit Function
    If TryAdvanceToPathOrigin(factor) Then AdvanceField = True: Exit Function
    older = GeomMax(mVariableStart, mFields.Count - DIRECTION_WINDOW): past = mFields(older)
    motion = anchor
    For i = 1 To UBound(anchor): motion(i) = anchor(i) - past(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(past, anchor, motion, phase, coordinate, span) Then
        mLastFailure = "Не определено ненулевое направление продолжения поля."
        GoTo CompressionReserve
    End If
    nominal = GeomMax(MedianStep(LONG_WINDOW), MedianStep(SHORT_WINDOW))
    If nominal <= 0# Then nominal = span / (mFields.Count - older)
    If nominal <= 0# Then mLastFailure = "Принятые поля не образуют ненулевого шага.": GoTo CompressionReserve
    If mPolicy.StopAfterFirstPeak And mStepErrorShare > 0# Then _
        nominal = GeomMin(nominal, CurvatureStepLimit(factor) / STEP_GROWTH)
    mTrace.ReadPoint older, fraction, priorFactor
    bandFloor = 1# - mPolicy.MaterialStrainRelativeTolerance
    priorUse = mSolver.GoverningMaterialUse(True)
    controlThreshold = GeomMax(0#, 1# - 5# * mPolicy.MaterialStrainRelativeTolerance)
    If priorUse >= controlThreshold Then
        Set material = mSolver.CreateGoverningFieldControl()
        If Not material Is Nothing Then
            materialAnchor = material.ValueAt(anchor): materialUse = materialAnchor / material.LimitValue
            materialGoal = GeomMin(1#, 1# - 0.5 * (1# - GeomMax(bandFloor, materialUse))) * material.LimitValue
            material.SetTarget materialGoal
        End If
    End If
    ' Все прогнозы исходят из одной принятой истории и расходуют общий срок.
    Dim previousLoad As Double, previousFraction As Double
    mTrace.ReadPoint mFields.Count - 1, previousFraction, previousLoad
    Dim approach As Double, firstCut As Long, firstAttempt As Long
    Dim deferredMaterial As CCoupledFieldMaterialControl, materialNominal As Double
    Dim tryDecliningSecant As Boolean, stepsToOrigin As Double
    If Not material Is Nothing And previousFraction = 1# And factor > 0# And factor < previousLoad Then
        If material.Kind = cplConcreteCompression And materialUse < bandFloor Then
            stepsToOrigin = factor / (previousLoad - factor)
            tryDecliningSecant = CompressionBelowBandOnDecline(material, anchor, materialAnchor, bandFloor, stepsToOrigin)
            If tryDecliningSecant Then
                ' Если прогноз до нулевой нагрузки остаётся ниже предела, сначала следуем движению поля.
                Set deferredMaterial = material: materialNominal = nominal: Set material = Nothing
            End If
        End If
    End If
    If Not material Is Nothing And previousFraction = 1# And factor > previousLoad And priorUse < bandFloor Then
        approach = MaterialApproachStep(material, anchor)
        If approach > 0# And approach <= 0.5 * nominal Then
            ' Когда цель близка по уже измеренному росту деформации, сначала уточняем короткий фазовый шаг.
            Set deferredMaterial = material: materialNominal = nominal: Set material = Nothing
            nominal = 2# * approach / STEP_GROWTH
            firstCut = 1
        End If
    End If
    Dim probeShortStep As Boolean, prioritizeShort As Boolean, shortFirst As Boolean, approachOrder As Boolean
    probeShortStep = (mTryOrdinary And material Is Nothing And previousFraction = 1# And factor < previousLoad)
    If probeShortStep And mFields.Count >= mVariableStart + 2 Then
        Dim earlierLoad As Double, earlierFraction As Double
        mTrace.ReadPoint mFields.Count - 2, earlierFraction, earlierLoad
        shortFirst = (earlierFraction = 1# And previousLoad < earlierLoad)
        If shortFirst Then
            Dim previousField() As Double, distanceToOrigin As Double
            previousField = mFields(mFields.Count - 1)
            distanceToOrigin = mSolver.SpatialFieldDistance(previousField, anchor) * (factor / (previousLoad - factor))
            If distanceToOrigin > 0# Then
                ' Оставляет половину секущего хода до нуля для поправки прогноза по полным уравнениям.
                nominal = GeomMin(nominal, 0.5 * distanceToOrigin / STEP_GROWTH)
            End If
        End If
    End If
    Dim tryShortFirst As Boolean, firstShortCut As Long, previousStepProbe As Double, startPhaseStep As Boolean
    firstShortCut = MAX_STEP_CUTS \ 2
    If mTryOrdinary And material Is Nothing And mDesignIndex > 0 And firstCut = 0 And previousFraction = 1# Then
        If factor > previousLoad And factor < mPeak And mFields.Count >= mVariableStart + 3 Then
            ' После возврата сокращаем пробу, если предыдущий физический шаг вырос быстрее штатного масштаба.
            mTrace.ReadPoint mFields.Count - 2, earlierFraction, earlierLoad
            If earlierFraction = 1# And factor < earlierLoad And earlierLoad < mPeak Then
                Dim reboundAnchor() As Double, declineAnchor() As Double, declineLength As Double
                reboundAnchor = mFields(mFields.Count - 1): declineAnchor = mFields(mFields.Count - 2)
                declineLength = mSolver.SpatialFieldDistance(declineAnchor, reboundAnchor)
                If declineLength > 0# Then
                    tryShortFirst = (mSolver.SpatialFieldDistance(reboundAnchor, anchor) > STEP_GROWTH * declineLength)
                End If
            End If
        ElseIf factor = mPeak And factor = previousLoad Then
            ' При одинаковой нагрузке двух полей начинаем с длины последнего принятого шага.
            Dim earlierField() As Double, acceptedSize As Double
            earlierField = mFields(mFields.Count - 1)
            acceptedSize = mSolver.SpatialFieldDistance(earlierField, anchor)
            If acceptedSize > 0# And acceptedSize <= nominal / STEP_GROWTH Then
                tryShortFirst = True: firstShortCut = 1
                Do While firstShortCut < MAX_STEP_CUTS
                    If nominal / 2# ^ firstShortCut <= acceptedSize Then Exit Do
                    firstShortCut = firstShortCut + 1
                Loop
            End If
            If mPreviousPhaseWidth > 0# And mPreviousPhaseWidth <= nominal / STEP_GROWTH Then
                ' Повторно используем длину фазовой поправки, если она описывает принятое движение поля.
                If acceptedSize > 0# And acceptedSize <= 2# * mPreviousPhaseWidth Then
                    previousStepProbe = Sqr(STEP_GROWTH) * mPreviousPhaseWidth
                    startPhaseStep = Not mPhaseStepOnBranch
                End If
            End If
        End If
        If mPhaseStepOnBranch And factor <= previousLoad And mPreviousPhaseWidth > 0# And mPreviousPhaseWidth <= nominal / STEP_GROWTH Then
            previousStepProbe = Sqr(STEP_GROWTH) * mPreviousPhaseWidth
            tryShortFirst = True
        End If
    End If
    Dim lastAttempt As Long, stage As EFieldCorrectionStage, deferredSeed(0 To MAX_STEP_CUTS) As Variant, earlyAffine As Boolean
    Dim allowTensionPhase As Boolean, repeatTensionPhase As Boolean, solvedTensionPhase As Boolean
    allowTensionPhase = (Not mPolicy.StopAfterFirstPeak And shortFirst And mFields.Count > mPeakIndex + 1)
    repeatTensionPhase = (mContinueTensionPhase And allowTensionPhase)
    mContinueTensionPhase = False
    Dim sweep As EFieldSweep, interleave As Boolean, triedNearby As Boolean, middleCut As Long
    Dim nearbyReserveFailed As Boolean, deferredNearbyCut As Long, previousReserves As Long, deferRectangular As Boolean
    deferredNearbyCut = -1
    middleCut = MAX_STEP_CUTS \ 2 ' Геометрическая середина диапазона длин при делении пополам.
    ' После нескольких отказов в касательной плоскости меняем координату продолжения.
    ' Отложенный выход к границе материала и специальные шаги на спаде сохраняют прежний порядок.
    interleave = (mDesignIndex > 0 And previousFraction = 1# And firstCut = 0 And material Is Nothing And _
        deferredMaterial Is Nothing And Not tryShortFirst And Not shortFirst And Not repeatTensionPhase)
    Dim lastTangentCut As Long, earlyMiddlePhase As Boolean, firstRebound As Boolean
    lastTangentCut = middleCut
    If interleave And mFields.Count >= mVariableStart + 2 And factor <> previousLoad Then
        mTrace.ReadPoint mFields.Count - 2, earlierFraction, earlierLoad
        firstRebound = (earlierFraction = 1# And previousLoad < earlierLoad And factor > previousLoad And factor < mPeak)
        If earlierFraction = 1# And previousLoad > earlierLoad Then
            Dim earlierFieldForOrder() As Double, previousFieldForOrder() As Double
            Dim incomingLength As Double, precedingLength As Double, nearbyWidth As Double
            earlierFieldForOrder = mFields(mFields.Count - 2): previousFieldForOrder = mFields(mFields.Count - 1)
            incomingLength = mSolver.SpatialFieldDistance(previousFieldForOrder, anchor)
            precedingLength = mSolver.SpatialFieldDistance(earlierFieldForOrder, previousFieldForOrder)
            nearbyWidth = STEP_GROWTH * nominal / (2# ^ middleCut)
            If incomingLength > 0# And precedingLength > 0# Then
                ' Сильное сокращение шага требует уже принятого движения в масштабе соседней материальной пробы.
                ' Если длина не меньше половины предыдущей, сравниваем модули двух наклонов нагрузки.
                If incomingLength <= nearbyWidth Or (STEP_GROWTH * incomingLength >= precedingLength And _
                        STEP_GROWTH * Abs(factor - previousLoad) * precedingLength <= _
                        (previousLoad - earlierLoad) * incomingLength) Then
                    lastTangentCut = 1
                    ' На растущем участке после смены направления уменьшение наклона при длинном шаге
                    ' служит поводом сначала испытать среднюю ширину в прежней касательной плоскости.
                    earlyMiddlePhase = (Not mPolicy.StopAfterFirstPeak And hasRecentRejection And factor > previousLoad And _
                        incomingLength >= precedingLength And incomingLength >= nearbyWidth And _
                        STEP_GROWTH * (factor - previousLoad) * precedingLength <= (previousLoad - earlierLoad) * incomingLength)
                End If
            End If
        End If
    End If
    ' На нисходящей ветви в полосе материального предела сначала проверяем две близкие цели сжатия.
    ' При отказе сохраняется прежний перебор фаз, длин и материальных целей.
    Dim risingCut As Long, schedule As Long, materialFirst As Boolean
    If Not material Is Nothing Then
        materialFirst = (mDesignIndex > 0 And previousFraction = 1# And factor < mPeak And _
            priorUse >= bandFloor And material.Kind = cplConcreteCompression)
    End If
    For schedule = fsTangent - Abs(CLng(materialFirst)) To fsRemainingMaterial
        If schedule < fsTangent Then
            sweep = fsRemainingMaterial
        Else
            sweep = schedule
        End If
        Select Case sweep
            Case fsTangent: predictor = 0 ' Обычные длины в касательной плоскости.
            Case fsShortRisingCompression
                ' После обычных проб на растущей ветви проверяем одну близкую цель по сжатию.
                If Not interleave Or prioritizeShort Or mFields.Count < 2 Or factor <> mPeak Or _
                        factor <= previousLoad Or priorUse >= bandFloor Or Not material Is Nothing Then GoTo NextSweep
                predictor = 2
            Case fsNearbyMaterial
                If Not interleave Or prioritizeShort Then GoTo NextSweep
                predictor = 2 ' Две соседние цели по растущей деформации.
            Case fsReboundMaterial
                ' При восстановлении нагрузки раньше меняем координату, если новая проба в опорном поле
                ' требует уравновешивания и ближайшие обычные плоскости уже отклонены.
                If Not firstRebound Or Not hasRecentRejection Or mPolicy.StopAfterFirstPeak Or triedNearby Or _
                        prioritizeShort Or mRejected - rejectedAtStart < 2 Or mBudget.IsExpired Then GoTo NextSweep
                If Not mSolver.AcceptedFieldNeedsBalance(mOffset, mDirection, factor, anchor, mAbsolute, mRelative) Then GoTo NextSweep
                Set material = Nothing
                predictor = 2
            Case fsRemainingTangent
                If Not interleave Then GoTo NextSweep
                Set material = Nothing
                predictor = 0 ' Возврат к ещё не испытанным длинам.
            Case fsAffine: predictor = 1 ' Альтернативный старт в той же плоскости.
            Case fsRemainingMaterial: predictor = 2 ' Оставшиеся материальные цели.
        End Select
        If predictor = 2 Then
            If Not deferredMaterial Is Nothing Then
                Set material = deferredMaterial: nominal = materialNominal
            End If
            hadMaterialControl = Not material Is Nothing
            If Not hadMaterialControl Then
                Set material = mSolver.CreateGoverningFieldControl()
                If material Is Nothing Then GoTo NextSweep
                materialAnchor = material.ValueAt(anchor): materialUse = materialAnchor / material.LimitValue
                If materialUse <= 0# Or materialUse >= 1# Then
                    If sweep = fsShortRisingCompression Then Set material = Nothing
                    GoTo NextSweep
                End If
                materialGoal = GeomMin(1# - 0.5 * mPolicy.MaterialStrainRelativeTolerance, 0.5 * (1# + materialUse)) * material.LimitValue
                If sweep = fsShortRisingCompression Then
                    priorAccepted = mFields(mFields.Count - 1)
                    risingCut = ShortRisingCompressionCut(material, priorAccepted, materialAnchor, materialGoal, priorUse, middleCut)
                    If risingCut = 0 Then
                        Set material = Nothing
                        GoTo NextSweep
                    End If
                End If
                If sweep = fsReboundMaterial And material.Kind <> cplConcreteCompression Then GoTo NextSweep
                If sweep = fsNearbyMaterial Then
                    ' Сравниваем одну точку, станцию и знак ограничения в обоих полях, даже если сменился лидер.
                    ' Обе ранние цели должны укладываться в последний фактический прирост этой деформации.
                    priorAccepted = mFields(mFields.Count - 1)
                    If materialAnchor - material.ValueAt(priorAccepted) < (materialGoal - materialAnchor) / (2# ^ middleCut) Then GoTo NextSweep
                    ' При повторной загрузке текущая мера ASD может расти ниже достигнутого максимума.
                    ' Меняем координату только при выходе обеих целей за накопленное использование ограничения.
                    If materialAnchor + (materialGoal - materialAnchor) / (2# ^ (middleCut + 1)) <= priorUse * material.LimitValue Then GoTo NextSweep
                    triedNearby = True
                End If
            End If
        End If
        Dim attempt As Long, orderedAttempt As Long, preferredCut As Long, preferredCount As Long
        Dim firstWidth As Double, widthLimit As Double, predictionWidth As Double
        Dim heldField() As Double, heldPhase() As Double, heldLoad As Double, heldCoordinate As Double, heldWidth As Double
        Dim heldRevision As Long, heldReady As Boolean
        Dim heldTensionPhase As Boolean, heldEarlyAffine As Boolean
        Dim heldShortSecant As Boolean, heldSecantGrowth As Boolean
        lastAttempt = MAX_STEP_CUTS
        If predictor = 0 And probeShortStep Then lastAttempt = MAX_STEP_CUTS + 2
        firstAttempt = 0
        If predictor = 0 Then
            firstAttempt = firstCut
            If tryShortFirst Or tryDecliningSecant Then firstAttempt = -1
            If startPhaseStep Then firstAttempt = -2
            If repeatTensionPhase Then firstAttempt = REPEAT_TENSION_PHASE_ATTEMPT
        End If
        If interleave Then
            Select Case sweep
                Case fsTangent
                    lastAttempt = lastTangentCut
                    If earlyMiddlePhase And middleCut > lastTangentCut + 1 Then lastAttempt = lastAttempt + 1
                Case fsShortRisingCompression: firstAttempt = risingCut: lastAttempt = risingCut
                Case fsNearbyMaterial: firstAttempt = middleCut: lastAttempt = middleCut + 1
                Case fsReboundMaterial: firstAttempt = middleCut: lastAttempt = middleCut
                Case fsRemainingTangent: firstAttempt = lastTangentCut + 1
            End Select
        End If
        If schedule < fsTangent Then lastAttempt = 1
        preferredCount = 0: heldReady = False
        firstWidth = STEP_GROWTH * nominal
        ' После недавнего отказа начинаем с ближайшего деления к принятой ширине с запасом на рост.
        If sweep = fsTangent And firstAttempt = 0 And hasRecentRejection And lastTangentCut = middleCut And _
                mTryOrdinary And mDesignIndex > 0 And previousFraction = 1# And factor > previousLoad And _
                mPreviousPhaseWidth > 0# And material Is Nothing And deferredMaterial Is Nothing Then
            widthLimit = Sqr(STEP_GROWTH) * mPreviousPhaseWidth
            preferredCut = 0
            Do While preferredCut <= lastAttempt
                If firstWidth / (2# ^ preferredCut) <= widthLimit Then Exit Do
                preferredCut = preferredCut + 1
            Loop
            If preferredCut > 0 And preferredCut <= lastAttempt Then preferredCount = lastAttempt - preferredCut + 1
        End If
        Dim firstOrderedAttempt As Long, middleFirst As Boolean
        firstOrderedAttempt = firstAttempt: middleFirst = False
        If sweep = fsRemainingTangent And Not earlyMiddlePhase And firstAttempt < middleCut And middleCut <= lastAttempt And _
                hasRecentRejection And factor > previousLoad And mPreviousPhaseWidth > 0# Then
            Dim recentPhaseField() As Double, recentPhaseLength As Double, middleWidth As Double
            recentPhaseField = mFields(mFields.Count - 1)
            recentPhaseLength = mSolver.SpatialFieldDistance(recentPhaseField, anchor)
            middleWidth = firstWidth / (2# ^ middleCut)
            ' После малого принятого шага первой проверяем среднюю ширину оставшегося диапазона.
            If recentPhaseLength > 0# And recentPhaseLength <= 0.5 * middleWidth And _
                    recentPhaseLength <= STEP_GROWTH * mPreviousPhaseWidth Then
                middleFirst = True: firstOrderedAttempt = firstAttempt - 1
            End If
        End If
        ' После наблюдённого спада первой пробуем короткую касательную для проверки его продолжения.
        Dim shortDropFirst As Boolean
        shortDropFirst = (sweep = fsTangent And firstAttempt = 0 And shortFirst And material Is Nothing And _
            deferredMaterial Is Nothing And mPolicy.HasRequiredPeakDrop(mPeak, 0#, factor, 0#))
        If shortDropFirst Then firstOrderedAttempt = -1
        Dim contractedCut As Long, regularFirst As Long, contractedProbe As Boolean
        contractedCut = 0
        If sweep = fsTangent And shortFirst And preferredCount = 0 And material Is Nothing And deferredMaterial Is Nothing Then
            contractedCut = ContractedDescendingCut(firstWidth, factor)
        End If
        regularFirst = firstOrderedAttempt
        If contractedCut > 0 Then firstOrderedAttempt = regularFirst - 1
        For orderedAttempt = firstOrderedAttempt To lastAttempt + preferredCount
            attempt = orderedAttempt
            contractedProbe = (orderedAttempt < regularFirst)
            If shortDropFirst And orderedAttempt = -1 Then attempt = middleCut + 1
            If contractedProbe Then
                attempt = contractedCut: mContractedAttempts = mContractedAttempts + 1
            End If
            If (shortDropFirst And orderedAttempt = 0) Or (contractedCut > 0 And orderedAttempt = regularFirst) Then
                ' При отказе короткой пробы штатные ширины сохраняют свои прогнозы и бюджеты.
                Erase availableCalls: Erase deferredSeed
                tangentStep = 0#
            End If
            If middleFirst Then
                If orderedAttempt < firstAttempt Then
                    attempt = middleCut
                ElseIf orderedAttempt = middleCut Then
                    GoTo NextCut
                End If
            End If
            If preferredCount > 0 Then
                If orderedAttempt < preferredCount Then
                    attempt = preferredCut + orderedAttempt
                Else
                    attempt = orderedAttempt - preferredCount
                    If attempt = 0 Then
                        Erase availableCalls: Erase deferredSeed
                        tangentStep = 0# ' После коротких проб исходные ширины получают исходные бюджеты.
                    End If
                End If
            End If
            If earlyMiddlePhase And middleCut > lastTangentCut + 1 Then
                If sweep = fsTangent And attempt = lastTangentCut + 1 Then attempt = middleCut
                If sweep = fsRemainingTangent And attempt = middleCut Then GoTo NextCut
            End If
            If mBudget.IsExpired Then Exit Function
            If attempt = -1 And Not tryShortFirst And Not tryDecliningSecant Then GoTo NextCut
            If attempt = -2 And Not startPhaseStep Then GoTo NextCut
            cut = attempt: stage = fcsUsual: earlyAffine = False: solvedTensionPhase = False
            If schedule < fsTangent And hadMaterialControl And attempt >= 0 And attempt <= 1 Then
                ' При повторном росте нагрузки у предела начинаем с меньшего из двух приращений.
                If factor > previousLoad And factor < mPeak And material.Kind = cplConcreteCompression Then
                    If materialUse >= 0.5 * (1# + bandFloor) Then cut = 1 - attempt
                End If
            End If
            shortSecantSolved = False: grewShortSecant = False
            ' После сокращения принятого шага первой проверяется меньшая из двух соседних материальных целей.
            If sweep = fsNearbyMaterial And lastLength > 0# And STEP_GROWTH * lastLength <= nominal Then
                cut = middleCut + (lastAttempt - attempt)
            End If
            If attempt = REPEAT_TENSION_PHASE_ATTEMPT Then
                priorAccepted = mFields(mFields.Count - 1)
                priorDistance = mSolver.SpatialFieldDistance(priorAccepted, anchor)
                If priorDistance <= 0# Then GoTo NextCut
                mLastFailure = vbNullString: mLastTrialAboveMaximum = False
                mTensionPhaseAttempts = mTensionPhaseAttempts + 1
                solved = TryProjectedOutgoing(priorAccepted, anchor, previousLoad, factor, priorDistance, _
                    phase, desiredCoordinate, h, found, tensilePhase:=True, initialWidthFactor:=TENSION_PHASE_GROWTH)
                solvedTensionPhase = solved
                If solved Then GoTo InspectSolvedTrial Else GoTo RejectTrial
            End If
            If attempt < 0 Then cut = firstShortCut
            If lastAttempt > MAX_STEP_CUTS And Not prioritizeShort And attempt > MAX_STEP_CUTS Then Exit For
            If predictor = 0 And prioritizeShort Then
                ' Если обычные пробы отклонены, резерв получает их прогнозы в исходном порядке.
                If attempt < 2 Then
                    If shortFirst Then cut = 1 - attempt
                    stage = fcsOrdinaryOnly
                Else
                    cut = attempt - 2
                    If approachOrder Then
                        Select Case attempt
                            Case 2
                                cut = 2: mApproachOrderProbes = mApproachOrderProbes + 1
                            Case 3, 4
                                cut = attempt - 3 ' Резерв исходных длин сохраняет взаимный порядок.
                        End Select
                    End If
                    If cut < 2 Then
                        If Not IsArray(deferredSeed(cut)) Then GoTo NextCut
                        stage = fcsDeferredGuided
                    End If
                End If
            End If
            ' После геометрических отказов сначала проверяем ближайшую материальную цель.
            ' Если она не решается, оставшиеся длины сохраняют прежнюю очерёдность.
            If sweep = fsRemainingMaterial And Not hadMaterialControl Then
                If attempt = 0 Then
                    cut = MAX_STEP_CUTS
                ElseIf attempt = 1 Then
                    cut = middleCut
                ElseIf attempt <= middleCut + 1 Then
                    cut = attempt - 2
                Else
                    cut = attempt - 1
                End If
                If triedNearby And cut <> deferredNearbyCut And (cut = middleCut Or cut = middleCut + 1) Then GoTo NextCut
            End If
            If predictor = 1 And availableCalls(cut) < 1 Then GoTo NextCut
            If tryDecliningSecant And attempt < 0 Then
                priorAccepted = mFields(mFields.Count - 1)
                priorDistance = mSolver.SpatialFieldDistance(priorAccepted, anchor)
                If priorDistance <= 0# Then GoTo NextCut
                h = priorDistance * GeomMin(DESCENDING_SECANT_GROWTH, 0.95 * stepsToOrigin)
                mLastFailure = vbNullString: mLastTrialAboveMaximum = False
                solved = TryForwardSecant(priorAccepted, anchor, factor, phase, desiredCoordinate, h, found, _
                    maximumLengthFactor:=DESCENDING_SECANT_GROWTH)
                If solved Then GoTo InspectSolvedTrial Else GoTo RejectTrial
            End If
            h = STEP_GROWTH * nominal / (2# ^ cut)
            If (attempt = -2 Or (attempt = -1 And mPhaseStepOnBranch)) And previousStepProbe > 0# Then h = previousStepProbe
            If Not material Is Nothing Then
                If cut = 0 Then
                    material.SetTarget materialGoal
                Else
                    material.SetTarget materialAnchor + (materialGoal - materialAnchor) / (2# ^ cut)
                End If
            End If
            Set plane = New CCoupledFieldPhaseControl: plane.Initialize phase, coordinate + h
            Set selected = plane
            If Not material Is Nothing Then Set selected = material
            predictionStep = h
            If predictor = 2 And hadMaterialControl Then
                ' Амплитуда прогноза согласуется с заданным приращением материальной координаты.
                selected.CopyGradient anchor, materialGradient: materialSlope = 0#
                For i = 1 To UBound(anchor): materialSlope = materialSlope + materialGradient(i) * motion(i): Next i
                If materialSlope > 0# Then predictionStep = GeomMin(h, -span * selected.Residual(anchor) / materialSlope)
                If predictionStep <= 0# Then predictionStep = h
            End If
            forecast = anchor
            For i = 1 To UBound(anchor): forecast(i) = anchor(i) + predictionStep * motion(i) / span: Next i
            guess = factor + predictionStep * (factor - priorFactor) / span
            desiredCoordinate = coordinate + h
            mLastFailure = vbNullString: mLastTrialAboveMaximum = False
            If material Is Nothing Then
                If tangentStep <= 0# Or tangentRevision <> mSolver.AcceptedRevision Then
                    priorAccepted = mFields(mFields.Count - 1)
                    priorDistance = mSolver.SpatialFieldDistance(priorAccepted, anchor)
                    lastLength = priorDistance
                    If priorDistance <= 0# Then
                        priorAccepted = past ' Нулевая последняя секущая не отменяет ненулевое направление окна; все материальные события сохраняются.
                        priorDistance = mSolver.SpatialFieldDistance(priorAccepted, anchor)
                        mPredictionHistoryFallbacks = mPredictionHistoryFallbacks + 1
                    End If
                    predictionWidth = h
                    If preferredCount > 0 And orderedAttempt < preferredCount Then predictionWidth = firstWidth
                    If shortDropFirst And orderedAttempt = -1 Then predictionWidth = firstWidth
                    probeFraction = 0.01 * priorDistance / predictionWidth
                    If Not mSolver.PredictJointArcPlane(mOffset, mDirection, priorAccepted, anchor, factor, predictionWidth, probeFraction, forecast, guess, tangentPhase, desiredCoordinate, predictionPasses, predictionChange, singlePass:=True) Then
                        mLastFailure = "Не подготовлен касательный прогноз продолжения."
                        GoTo RejectTrial
                    End If
                    tangentForecast = forecast: tangentGuess = guess: tangentTarget = desiredCoordinate
                    tangentStep = predictionWidth: tangentRevision = mSolver.AcceptedRevision: tangentOrigin = 0#
                    For i = 1 To UBound(anchor): tangentOrigin = tangentOrigin + tangentPhase(i) * anchor(i): Next i
                End If
                If predictor = 0 And attempt = 0 And probeShortStep And lastLength > 0# Then
                    ' При расхождении направлений сначала проверяется меньшая из двух обычных проб.
                    prioritizeShort = ((tangentGuess - factor) * lastLength > (previousLoad - factor) * tangentStep)
                    If prioritizeShort Then
                        stage = fcsOrdinaryOnly
                        If shortFirst Then cut = 1: h = 0.5 * h ' Два последовательных снижения подтверждают направление ветви.
                        If mDesignIndex > 0 And factor < mPeak And priorUse < bandFloor Then
                            ' Крупный прогноз пересекает материальную полосу; после обычных отказов пробуем меньшую фазу.
                            approachOrder = ForecastReachesMaterial(priorAccepted, anchor, STEP_GROWTH * nominal / lastLength, bandFloor)
                        End If
                    End If
                End If
                ' На той же принятой истории масштабируются приращения прогноза и положение фазовой плоскости.
                stepScale = h / tangentStep
                forecast = tangentForecast: guess = tangentGuess: desiredCoordinate = tangentTarget
                If stepScale <> 1# Then
                    For i = 1 To UBound(anchor)
                        forecast(i) = anchor(i) + stepScale * (tangentForecast(i) - anchor(i))
                    Next i
                    guess = factor + stepScale * (tangentGuess - factor)
                    desiredCoordinate = tangentOrigin + stepScale * (tangentTarget - tangentOrigin)
                End If
                If guess <= 0# Then
                    mLastFailure = "Касательный прогноз вышел к неположительной переменной нагрузке."
                    GoTo RejectTrial
                End If
                phase = tangentPhase
                Set plane = New CCoupledFieldPhaseControl: plane.Initialize phase, desiredCoordinate: Set selected = plane
            End If
            ' После отказа прямоугольной поправки откладываем её повтор на соседней цели до прохода остальных фаз.
            deferRectangular = (sweep = fsNearbyMaterial And nearbyReserveFailed)
            previousReserves = mRectangularAttempts
            ' После отказов касательной проверяем исходное поле на уже принятой материальной истории.
            ' На растущем максимуме проверка доступна с первой средней ширины, иначе сохраняется резервный порядок.
            Dim tryEarlierBalance As Boolean
            tryEarlierBalance = (sweep = fsTangent And cut = middleCut And factor = mPeak And factor > previousLoad)
            If Not mAnchorRebalanceUsed And (sweep = fsRemainingTangent Or tryEarlierBalance) And _
                    mDesignIndex > 0 And previousFraction = 1# And _
                    material Is Nothing And mRejected - rejectedAtStart >= 2 And Not mPolicy.StopAfterFirstPeak And _
                    mAnchorRebalanceRevision <> mSolver.AcceptedRevision Then
                mAnchorRebalanceRevision = mSolver.AcceptedRevision
                If mSolver.AcceptedFieldNeedsBalance(mOffset, mDirection, factor, anchor, mAbsolute, mRelative) Then
                    mAnchorRebalanceAttempts = mAnchorRebalanceAttempts + 1
                    Dim incoming() As Double, balancedPhase() As Double, balancedWidth As Double, balancedCoordinate As Double
                    incoming = mFields(mFields.Count - 1)
                    If TryRebalancedStep(anchor, incoming, factor, balancedPhase, balancedCoordinate, balancedWidth, found) Then
                        phase = balancedPhase: h = balancedWidth: desiredCoordinate = balancedCoordinate
                        solved = True: rebalancedCandidate = True
                        GoTo InspectSolvedTrial
                    End If
                End If
            End If
            If sweep = fsShortRisingCompression Then mEarlyCompressionAttempts = mEarlyCompressionAttempts + 1
            solved = TryCorrection(phase, desiredCoordinate, guess, found, forecast, h, factor, selected, _
                affineForecast:=(predictor = 1), maximumCalls:=IIf(predictor = 2, 0, availableCalls(cut)), _
                retryOriginalForecast:=(predictor = 2 And Not hadMaterialControl), stage:=stage, deferredSeed:=deferredSeed(cut), _
                deferRectangular:=deferRectangular)
            If Not solved And sweep = fsNearbyMaterial Then
                If deferRectangular Then deferredNearbyCut = cut
                If mRectangularAttempts > previousReserves Then nearbyReserveFailed = True
            End If
            If predictor = 0 And (attempt >= 0 Or previousStepProbe = 0#) And (stage <> fcsOrdinaryOnly Or solved) Then _
                availableCalls(cut) = GeomMax(0, 5 * mIterations - mSolver.CorrectionFunctionCalls)
            ' В полном поиске сравниваем наклоны только после отказа увеличенного, номинального и половинного шага.
            ' Для возврата к номиналу доступен лишь остаток его гибридных проб. Материальная цель имеет свой регулятор.
            If Not solved And predictor = 0 And cut = 2 And material Is Nothing And availableCalls(1) > 0 Then
                If Not mBudget.IsExpired And SecantPredictionsAgree(older, factor, priorFactor, lastLength, span, nominal) Then
                    mSolver.DiscardStep
                    If mSolver.SelectSpatialDirectionControl(past, anchor, motion, phase, coordinate, span) Then
                        mSecantTrials = mSecantTrials + 1: mRejected = mRejected + 1
                        h = nominal: desiredCoordinate = coordinate + h
                        Set plane = New CCoupledFieldPhaseControl: plane.Initialize phase, desiredCoordinate: Set selected = plane
                        For i = 1 To UBound(anchor): forecast(i) = anchor(i) + h * motion(i) / span: Next i
                        guess = factor + h * (factor - priorFactor) / span
                        solved = TryCorrection(phase, desiredCoordinate, guess, found, forecast, h, factor, selected, maximumCalls:=availableCalls(1))
                        availableCalls(1) = GeomMax(0, availableCalls(1) - mSolver.CorrectionFunctionCalls)
                        If solved Then mSecantSolved = mSecantSolved + 1
                    End If
                End If
            End If
            ' Когда касательная и последняя секущая дают близкий рост нагрузки, дальнейшее деление
            ' сохраняет почти тот же старт. Перед ним меняем старт в той же плоскости, сохраняя бюджет шага.
            If Not solved And predictor = 0 And cut = 2 And stage = fcsUsual And material Is Nothing Then
                If h < nominal And availableCalls(cut) > 0 And previousFraction = 1# And factor > previousLoad And lastLength >= nominal Then
                    If Abs(tangentGuess - factor - (factor - previousLoad) * tangentStep / lastLength) <= mPolicy.PeakTolerance(factor) Then
                        If mBudget.IsExpired Then Exit Function
                        mSolver.DiscardStep: mRejected = mRejected + 1: phase = tangentPhase
                        solved = TryCorrection(phase, desiredCoordinate, guess, found, forecast, h, factor, selected, _
                            affineForecast:=True, maximumCalls:=availableCalls(cut))
                        availableCalls(cut) = 0 ' Повторный проход с тем же альтернативным стартом уже не нужен.
                        earlyAffine = solved
                    End If
                End If
            End If
            If Not solved And predictor = 0 And cut = 2 And stage = fcsUsual And material Is Nothing Then
                If mDesignIndex > 0 And previousFraction = 1# And factor = mPeak And factor > previousLoad And lastLength > 0# Then
                    If ForecastReachesMaterial(priorAccepted, anchor, STEP_GROWTH * nominal / lastLength, bandFloor) Then
                        mRejected = mRejected + 1
                        solved = TryProjectedOutgoing(priorAccepted, anchor, previousLoad, factor, lastLength, _
                            phase, desiredCoordinate, h, found)
                    End If
                End If
            End If
            ' После отказа геометрических поправок на спаде пробуем фазу по растягивающей координате ASD.
            If Not solved And allowTensionPhase And predictor = 0 And cut = 2 And stage = fcsUsual And lastLength > 0# Then
                mRejected = mRejected + 1: mTensionPhaseAttempts = mTensionPhaseAttempts + 1
                solved = TryProjectedOutgoing(priorAccepted, anchor, previousLoad, factor, lastLength, _
                    phase, desiredCoordinate, h, found, tensilePhase:=True)
                solvedTensionPhase = solved
            End If
            If solved Then
                solved = TryLocateMaterialCrossing(phase, desiredCoordinate, h, factor, found)
            ElseIf predictor = 0 And stage = fcsUsual And material Is Nothing Then
                If previousFraction = 1# And factor > previousLoad And lastLength > 0# Then
                    ' При расхождении знаков касательного и секущего прогнозов проверяем близкое равновесие
                    ' без снижения нагрузки. При отказе этой пробы сохраняется обычное продолжение.
                    If cut = 0 And factor = mPeak And tangentGuess < factor And lastLength >= nominal Then
                        h = STEP_GROWTH * lastLength / (2# ^ (MAX_STEP_CUTS - 1))
                        solved = TryForwardSecant(priorAccepted, anchor, factor, phase, desiredCoordinate, h, found, requireNondecreasingLoad:=True)
                    ElseIf lastLength < nominal And (cut = middleCut Or _
                            (interleave And cut = lastTangentCut And lastTangentCut < middleCut And lastLength >= nominal / (2# ^ middleCut))) Then
                        ' При отказе широких касательных проверяем короткую секущую один раз для той же ширины и истории.
                        Dim shortWidth As Double, shortPhase() As Double, shortTarget As Double, shortLoad As Double
                        shortWidth = STEP_GROWTH * lastLength / (2# ^ MAX_STEP_CUTS)
                        ' Повторное сокращение уже короткой секущей может остановить продвижение поля.
                        ' Пробуем ширину по фактическому последнему ходу, оставляя короткую поправку в резерве.
                        If Not triedSecantGrowth And mLastShortSecantIndex = mFields.Count And factor < mPeak And priorUse < bandFloor Then
                            triedSecantGrowth = True: mShortSecantGrowthAttempts = mShortSecantGrowthAttempts + 1
                            Dim growthWidth As Double
                            growthWidth = GeomMin(STEP_GROWTH * lastLength, nominal)
                            solved = TryForwardSecant(priorAccepted, anchor, factor, shortPhase, shortTarget, growthWidth, shortLoad, _
                                maximumLengthFactor:=STEP_GROWTH)
                            If solved Then
                                phase = shortPhase: desiredCoordinate = shortTarget: found = shortLoad: h = growthWidth
                                shortSecantSolved = True: grewShortSecant = True
                            End If
                        End If
                        If Not solved And (failedShortSecant <> shortWidth Or shortSecantRevision <> mSolver.AcceptedRevision) Then
                            solved = TryForwardSecant(priorAccepted, anchor, factor, shortPhase, shortTarget, shortWidth, shortLoad)
                            If solved Then
                                phase = shortPhase: desiredCoordinate = shortTarget: found = shortLoad: h = shortWidth
                                shortSecantSolved = True
                            Else
                                failedShortSecant = shortWidth: shortSecantRevision = mSolver.AcceptedRevision
                            End If
                        End If
                    End If
                End If
            End If
InspectSolvedTrial:
            If solved Then
                Dim compressionTriedHere As Boolean, compressionTrialRevision As Long
                compressionTriedHere = False
                mSolver.CopyTrial field, mActual
                use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                moved = mSolver.SpatialFieldDistance(anchor, field)
                If found > 0# And found <= mMaximum And use <= 1# And moved > 0# And _
                        mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1# Then
                    ' На самом максимуме сохраняем штатную проверку спада. Поправка сжатия нужна при развороте после восстановления нагрузки ниже максимума.
                    If material Is Nothing And previousFraction = 1# And factor < mPeak And factor > previousLoad And _
                            found < factor - mPolicy.PeakTolerance(factor) And use < bandFloor Then
                        If IsCompressionAdvanceTurn(field, moved, h) Then
                            If Not PreferOrdinaryOnCompressionReload(anchor, compressionOrderChecked, deferCompression) Then
                                compressionTrialRevision = mSolver.AcceptedRevision
                                If TryAdvanceCompression(factor, backboneAvailable:=backboneAvailable) Then AdvanceField = True: Exit Function
                                compressionTriedHere = True
                                If mBudget.IsExpired Then Exit Function
                                If Not mSolver.TryRestoreControlledTrial(mOffset, mDirection, phase, desiredCoordinate, found, field, mAbsolute, mRelative) Then GoTo RejectTrial
                            End If
                        End If
                    End If
                    ' При падении нагрузки и большом повороте поля сначала проверяем более близкое продолжение.
                    If material Is Nothing And mDesignIndex > 0 And previousFraction = 1# And factor > previousLoad And _
                            found < factor - mPolicy.PeakTolerance(factor) And priorDistance > 0# And use < bandFloor Then
                        ' Короткий почти поперечный шаг может начать разгрузку сразу после максимума.
                        ' При остановившемся сжатии сначала проверяем допустимое продолжение с его ростом.
                        Dim includeShortTurn As Boolean
                        includeShortTurn = (Not mPolicy.StopAfterFirstPeak And factor = mPeak And _
                            kind = cplConcreteCompression And use - priorUse < mSolver.MinimumCompressionAdvanceUse)
                        If IsAbruptFieldTurn(priorAccepted, anchor, field, moved, priorDistance, includeShortTurn) Then
                            If compressionTriedHere And compressionTrialRevision = mSolver.AcceptedRevision Then
                                ' После восстановления пробного поля резерв сжатия начинался бы от той же принятой истории.
                                mSolver.DiscardStep
                            ElseIf Not PreferOrdinaryOnCompressionReload(anchor, compressionOrderChecked, deferCompression) Then
                                If TryAdvanceCompression(factor, backboneAvailable:=backboneAvailable) Then AdvanceField = True: Exit Function
                            End If
                            If Not TryResolveFieldTurn(priorAccepted, anchor, factor, phase, desiredCoordinate, h, found, field) Then GoTo RejectTrial
                            mSolver.CopyTrial field, mActual
                            use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                            moved = mSolver.SpatialFieldDistance(anchor, field)
                        End If
                    End If
                    If material Is Nothing And mDesignIndex > 0 And previousFraction = 1# And factor = mPeak And _
                            factor > previousLoad And priorDistance > 0# And use < bandFloor Then
                        ' При резком снижении и развороте поля проверяем соседнее равновесие от принятой истории.
                        If found < factor - mPolicy.PeakTolerance(factor) Then
                            If IsBackwardFieldStep(priorAccepted, field, priorDistance, moved) Then
                                If Not TryKeepRisingPath(priorAccepted, anchor, previousLoad, factor, priorDistance, _
                                        phase, desiredCoordinate, h, found, field) Then GoTo RejectTrial
                                mSolver.CopyTrial field, mActual
                                use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                                moved = mSolver.SpatialFieldDistance(anchor, field)
                                If found <= 0# Or found > mMaximum Or use > 1# Or moved <= 0# Then GoTo RejectTrial
                                If mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then GoTo RejectTrial
                            End If
                        End If
                    End If
                    If material Is Nothing And found < factor And priorDistance > 0# And use < bandFloor Then
                        If IsReverseUnloading(priorAccepted, field, priorDistance, moved, factor) Then
                            solvedTensionPhase = False
                            If Not TryForwardSecant(priorAccepted, anchor, factor, phase, desiredCoordinate, h, found) Then GoTo RejectTrial
                            mSolver.CopyTrial field, mActual
                            use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                            moved = mSolver.SpatialFieldDistance(anchor, field)
                            If found <= 0# Or found > mMaximum Or use > 1# Or moved <= 0# Then GoTo RejectTrial
                            If mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then GoTo RejectTrial
                        End If
                    End If
                    If mDesignIndex = 0 And factor < 1# And (found > 1# Or (found = 1# And Not mDesignBranch Is Nothing)) Then
                        If TryAcceptDesignPoint(anchor, field, factor, found) Then
                            If predictor = 1 Or earlyAffine Then mAffineAccepted = mAffineAccepted + 1
                            factor = 1#: AdvanceField = True
                            Exit Function
                        End If
                        GoTo RejectTrial
                    End If
                    endVerified = False: uncertaintyReady = True
                    If material Is Nothing Then uncertaintyReady = (moved >= 0.25 * h)
                    If Not material Is Nothing Then
                        If kind = material.Kind And point = material.Point And side = material.Side Then
                            If TryMaterialRemainder(material, field, found, factor, mRemainder) Then
                                uncertaintyReady = EstimateMaterialUncertainty(material, mUncertainty)
                                If uncertaintyReady Then endVerified = (mUncertainty + mRemainder <= mPolicy.MaterialTolerance(found, found))
                                If uncertaintyReady And Not endVerified And mPolicy.IsMaterialStrainLocalized(materialUse) Then
                                    If Not RefineMaterialEquilibrium(material, phase, desiredCoordinate, factor, moved, field, found, use, endVerified) Then GoTo RejectTrial
                                End If
                            End If
                        End If
                    End If
                    If Not endVerified And kind = cplConcreteCompression And found < mPeak And _
                            priorUse < use And use < 1# And 1# - use <= 2# * (1# - CompressionIntervalTarget()) Then
                        Dim localized As CCoupledFieldMaterialControl
                        If TryConfirmCompressionEndpoint(anchor, field, factor, found, priorUse, use, _
                                phase, desiredCoordinate, point, side, localized) Then
                            Set material = localized: endVerified = True: uncertaintyReady = True
                        End If
                    End If
                    If Not endVerified And (mPolicy.IsMaterialStrainLocalized(use) Or use = 1#) Then
                        Dim newMaterial As Boolean, candidateMaterial As CCoupledFieldMaterialControl
                        newMaterial = (material Is Nothing)
                        If Not material Is Nothing Then newMaterial = (kind <> material.Kind Or point <> material.Point Or side <> material.Side)
                        If newMaterial Then
                            If TryCandidateMaterialEvent(field, found, phase, desiredCoordinate, h, factor, point, side, kind, candidateMaterial) Then
                                use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                                Set material = candidateMaterial: endVerified = True: uncertaintyReady = True
                            End If
                        End If
                    End If
                    If uncertaintyReady And Not endVerified And material Is Nothing And mDesignIndex > 0 And found > mPeak And _
                            found > factor And use >= controlThreshold And use < bandFloor And priorUse < controlThreshold Then
                        If TryExtendMaterialStep(anchor, field, factor, found, point, side, kind, phase, desiredCoordinate, candidateMaterial) Then
                            use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                            Set material = candidateMaterial: endVerified = True
                        End If
                    End If

                    If uncertaintyReady Then
                        If mBudget.IsExpired Then mSolver.DiscardStep: Exit Function
                        ' При первом спаде сохраняем проверенное короткое поле до проверки более широких шагов.
                        If preferredCount > 0 And orderedAttempt < preferredCount And found < factor And use < bandFloor And _
                                material Is Nothing And Not endVerified Then
                            heldField = field: heldPhase = phase: heldLoad = found: heldCoordinate = desiredCoordinate
                            heldWidth = h: heldRevision = mSolver.AcceptedRevision: heldReady = True
                            heldTensionPhase = solvedTensionPhase: heldEarlyAffine = earlyAffine
                            heldShortSecant = shortSecantSolved: heldSecantGrowth = grewShortSecant
                            mSolver.DiscardStep: mRejected = mRejected + 1
                            orderedAttempt = preferredCount - 1
                            GoTo NextCut
                        End If
                        If endVerified Then mEndPhysicalLimit = material.LimitValue
                        mContinueTensionPhase = solvedTensionPhase And material Is Nothing
                        If solvedTensionPhase Then mTensionPhaseAccepted = mTensionPhaseAccepted + 1
                        mPreviousPhaseWidth = 0#
                        If material Is Nothing Then mPreviousPhaseWidth = h
                        If rebalancedCandidate Or Not material Is Nothing Then
                            mRecentPhaseRejectionSteps = 0
                        ElseIf mRejected > rejectedAtStart Then
                            mRecentPhaseRejectionSteps = 2
                        End If
                        If attempt = -2 Then mPhaseStepOnBranch = True
                        If Not endVerified And kind = cplConcreteCompression And found < mPeak Then
                            ScheduleCompressionBridge anchor, field, factor, priorUse, found, use, point, side
                            If mBudget.IsExpired Then mSolver.DiscardStep: Exit Function
                        End If
                        CacheTrialPrefix mFields.Count + 1, (found > mPeak)
                        mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, found: mAccepted = mAccepted + 1
                        If rebalancedCandidate Then mAnchorRebalanceUsed = True
                        If shortSecantSolved Then mLastShortSecantIndex = mFields.Count
                        If grewShortSecant Then mShortSecantGrowthAccepted = mShortSecantGrowthAccepted + 1
                        If contractedProbe Then mContractedAccepted = mContractedAccepted + 1
                        If sweep = fsShortRisingCompression Then mEarlyCompressionAccepted = mEarlyCompressionAccepted + 1
                        If predictor = 1 Or earlyAffine Then mAffineAccepted = mAffineAccepted + 1
                        If found > mPeak Then mPeak = found: mPeakIndex = mFields.Count: mPeakActual = mActual
                        factor = found
                        If factor = 1# And mDesignIndex = 0 Then mDesignIndex = mFields.Count
                        If endVerified Then StoreAcceptedMaterialEnd found, use, point, side, kind
                        AdvanceField = True
                        Exit Function
                    End If
                End If
                If found <= 0# Then mLastFailure = "Пройденная ветвь вернулась к нулевой переменной нагрузке."
                If found > mMaximum Then
                    mLastTrialAboveMaximum = True
                    mLastFailure = "Продолжение вышло за границу Capacity.MaxLambda."
                    If use < bandFloor And moved >= 0.25 * h Then
                        If TryAcceptSearchBound(anchor, field, found, moved, factor) Then
                            AdvanceField = True
                            Exit Function
                        End If
                    End If
                End If
            End If
RejectTrial:
            rebalancedCandidate = False
            If sweep = fsShortRisingCompression Then
                mSolver.DiscardStep
                Set material = Nothing ' Следующие фазы сохраняют прежнюю последовательность и принятую историю.
                GoTo NextCut
            End If
            If contractedProbe Then
                mSolver.DiscardStep
                GoTo NextCut
            End If
            mRejected = mRejected + 1
            If Len(mLastFailure) = 0 Then mLastFailure = mSolver.ResultMeta.DiagnosticDetails
            mSolver.DiscardStep
            If attempt = -2 Then tangentStep = 0# ' Штатный прогноз остаётся привязан к своей длине шага.
            If predictor = 0 And cut = 0 And Not material Is Nothing And priorUse < bandFloor And Not mBudget.IsExpired Then
                approach = MaterialApproachStep(material, anchor)
                If approach > 0# And approach < nominal Then
                    Set material = Nothing ' Лидирующая точка может смениться. На следующем шаге проверяются все точки.
                    nominal = 2# * approach / STEP_GROWTH ' Следующая проба имеет cut = 1.
                    availableCalls(0) = 0 ' Остаток проб материальной строки не относится к новой фазе.
                End If
            End If
NextCut:
            ' Все ширины больше сохранённой проверены. Восстанавливаем поле на той же принятой истории.
            If heldReady And orderedAttempt = preferredCount + preferredCut - 1 Then
                heldReady = False
                If Not mBudget.IsExpired And heldRevision = mSolver.AcceptedRevision Then
                    If mSolver.TryRestoreControlledTrial(mOffset, mDirection, heldPhase, heldCoordinate, heldLoad, _
                            heldField, mAbsolute, mRelative) Then
                        phase = heldPhase: desiredCoordinate = heldCoordinate: found = heldLoad: h = heldWidth: solved = True
                        solvedTensionPhase = heldTensionPhase: earlyAffine = heldEarlyAffine
                        shortSecantSolved = heldShortSecant: grewShortSecant = heldSecantGrowth
                        Set plane = New CCoupledFieldPhaseControl: plane.Initialize phase, desiredCoordinate: Set selected = plane
                        GoTo InspectSolvedTrial
                    End If
                End If
                mSolver.DiscardStep
            End If
        Next orderedAttempt
NextSweep:
    Next schedule
CompressionReserve:
    If mBudget.IsExpired Then Exit Function
    If retryRetainedCompression Then
        mCompressionAdvanceActive = True: mCompressionSignPlanes = retainedSignPlanes
        If TryRetainedCompression(factor, backboneAvailable) Then AdvanceField = True: Exit Function
    End If
    If deferCompression And Not mBudget.IsExpired Then
        If TryAdvanceCompression(factor, backboneAvailable:=backboneAvailable) Then AdvanceField = True: Exit Function
    End If
    ' Ограничения участков диаграмм применяем как резерв после штатных направлений и ширин на той же принятой истории.
    If backboneAvailable And Not mBudget.IsExpired Then AdvanceField = TryAdvanceCompression(factor, backboneOnly:=True)
End Function

' Уточняет исходный прогноз в плоскости опоры и пробует короткий шаг на той же предыстории.
' Обычная секущая остаётся резервом, когда поправленный прогноз не даёт допустимого равновесия.
Private Function TryRebalancedStep(ByRef anchor() As Double, ByRef previous() As Double, ByVal factor As Double, _
        ByRef phase() As Double, ByRef coordinate As Double, ByRef width As Double, ByRef found As Double) As Boolean
    Dim movement() As Double, normal() As Double, actual() As Double, initial() As Double
    Dim reference() As Double, base() As Double, length As Double, origin As Double, center As Double
    Dim share As Double, target As Double, previousFactor As Double, fraction As Double
    Dim corrected As Boolean, ordinary As Boolean, accepted As Boolean, stepWidth As Double
    Dim i As Long, trial As Long, revision As Long, originalLambda As Double, correctionLength As Double
    revision = mSolver.AcceptedRevision: movement = anchor: base = anchor
    For i = 1 To UBound(anchor): movement(i) = anchor(i) - previous(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, movement, normal, origin, length) Then Exit Function
    mTrace.ReadPoint mFields.Count - 1, fraction, previousFactor
    corrected = RebalancePhaseProbe(normal, origin, factor, REBALANCE_STEP_SHARE * length, anchor, factor, center)
    If corrected Then
        mSolver.CopyTrial base, actual
        correctionLength = mSolver.SpatialFieldDistance(anchor, base)
    End If
    mSolver.DiscardStep
    share = REBALANCE_STEP_SHARE
    For trial = 1 To 2
        If mBudget.IsExpired Then Exit Function
        stepWidth = share * length: target = origin + stepWidth
        initial = anchor
        For i = 1 To UBound(anchor): initial(i) = anchor(i) + share * movement(i): Next i
        ordinary = RebalancePhaseProbe(normal, target, factor, stepWidth, initial, _
            factor + share * (factor - previousFactor), originalLambda)
        If ordinary Then mSolver.CopyTrial reference, actual
        mSolver.DiscardStep
        accepted = False
        If corrected And correctionLength <= stepWidth Then
            For i = 1 To UBound(anchor): initial(i) = base(i) + share * movement(i): Next i
            accepted = RebalancePhaseProbe(normal, target, factor, stepWidth, initial, _
                center + share * (factor - previousFactor), found)
        End If
        If revision <> mSolver.AcceptedRevision Then InvalidInput "Поправка опоры изменила принятую историю."
        If Not accepted And ordinary And Not mBudget.IsExpired Then
            accepted = mSolver.TryRestoreControlledTrial(mOffset, mDirection, normal, target, originalLambda, reference, mAbsolute, mRelative)
            If accepted Then found = originalLambda
        End If
        If accepted Then
            phase = normal: coordinate = target: width = stepWidth
            If TryLocateMaterialCrossing(phase, coordinate, width, factor, found) Then
                TryRebalancedStep = True
                Exit Function
            End If
        End If
        mSolver.DiscardStep
        share = 0.25 * share
    Next trial
End Function

' Сверяет пробу уточнения опоры с силовыми и материальными ограничениями исходной постановки.
Private Function RebalancePhaseProbe(ByRef phase() As Double, ByVal target As Double, ByVal factor As Double, _
        ByVal width As Double, ByRef seed() As Double, ByVal guess As Double, ByRef reached As Double) As Boolean
    If mBudget.IsExpired Then Exit Function
    reached = 0#
    If Not mSolver.TryFixedPhaseCorrection(mOffset, mDirection, phase, target, factor, width, seed, guess, _
            reached, mAbsolute, mRelative, mIterations, REBALANCE_TRUST_CALLS) Then Exit Function
    Dim field() As Double, actual() As Double, anchor() As Double
    mSolver.CopyTrial field, actual: mSolver.CopyAccepted anchor
    RebalancePhaseProbe = (mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1# And reached > 0# And _
        reached <= mMaximum And mSolver.GoverningMaterialUse(False) <= 1# And _
        mSolver.SpatialFieldDistance(anchor, field) <= 2# * width)
End Function

' Переносит сжатие в резерв, когда два последних шага не подтверждают прогноз роста выбранной меры.
Private Function PreferOrdinaryOnCompressionReload(ByRef anchor() As Double, ByRef checked As Boolean, _
        ByRef deferCompression As Boolean) As Boolean
    If Not checked Then
        checked = True
        deferCompression = IsCompressionReloadEstimateSmall(anchor)
        If deferCompression Then mDeferredCompressionTurns = mDeferredCompressionTurns + 1
    End If
    PreferOrdinaryOnCompressionReload = deferCompression
End Function

' Считает прирост той же меры сжатия на одной точке и станции по двум принятым шагам.
Private Function IsCompressionReloadEstimateSmall(ByRef anchor() As Double) As Boolean
    If mDesignIndex = 0 Or mFields.Count < mDesignIndex + 2 Then Exit Function
    If mSolver.GoverningMaterialUse(True) >= 1# - 5# * mPolicy.MaterialStrainRelativeTolerance Then Exit Function
    Dim control As CCoupledFieldMaterialControl
    Set control = mSolver.CreateGoverningFieldControl()
    If control Is Nothing Then Exit Function
    If control.Kind <> cplConcreteCompression Then Exit Function
    Dim previous() As Double, earlier() As Double, first As Double, prior As Double, current As Double
    previous = mFields(mFields.Count - 1): earlier = mFields(mFields.Count - 2)
    If Not control.TryValueAt(earlier, first) Then Exit Function
    If Not control.TryValueAt(previous, prior) Then Exit Function
    If Not control.TryValueAt(anchor, current) Then Exit Function
    Dim lastGrowth As Double, minimumGrowth As Double
    lastGrowth = (current - prior) / control.LimitValue: minimumGrowth = mSolver.MinimumCompressionAdvanceUse
    If current < prior Or prior >= first Or lastGrowth >= minimumGrowth Then Exit Function
    Dim previousSpan As Double, currentSpan As Double, forecast As Double
    previousSpan = mSolver.SpatialFieldDistance(earlier, previous)
    currentSpan = mSolver.SpatialFieldDistance(previous, anchor)
    If previousSpan <= 0# Or currentSpan <= 0# Then Exit Function
    ' Секущая по двум шагам прогнозирует рост на ширине самой широкой резервной пробы.
    forecast = STEP_GROWTH * currentSpan * (current - first) / ((currentSpan + previousSpan) * control.LimitValue)
    IsCompressionReloadEstimateSmall = (forecast < minimumGrowth)
End Function

' Выполняет сохранённую фазу и её резервы, пока они согласуются с принятой историей.
Private Function TryRetainedCompression(ByRef factor As Double, ByRef backboneAvailable As Boolean) As Boolean
    If mCompressionAdvanceActive Then
        mPostTurnPhaseWidth = PostTurnPhaseWidth(factor)
        If mPostTurnPhaseWidth = 0# Then
            If TryAdvanceCompression(factor, backboneAvailable:=backboneAvailable) Then TryRetainedCompression = True: Exit Function
        Else
            ' Подтверждённое продолжение спада или приближение к пределу сохраняет текущую ветвь.
            If TryAdvanceCompression(factor, True, backboneAvailable) Then
                mPostTurnPhaseWidth = 0#: TryRetainedCompression = True: Exit Function
            End If
        End If
        mCompressionAdvanceActive = False: mCompressionSignPlanes = False
        mPhaseAfterCompression = True
    End If
    If mPhaseAfterCompression Then
        If mPostTurnPhaseWidth > 0# Then
            If TryAdvanceAfterCompression(factor, mPostTurnPhaseWidth) Then TryRetainedCompression = True: Exit Function
            mPostTurnPhaseWidth = 0# ' На отказе возвращаемся к исходному фазовому корректору с той же историей.
        End If
        If TryAdvanceAfterCompression(factor) Then TryRetainedCompression = True: Exit Function
        mPhaseAfterCompression = False
    End If
End Function

' Выбирает наибольшее из оставшихся приращений, помещающееся в наблюдавшийся рост меры.
Private Function ShortRisingCompressionCut(ByVal control As CCoupledFieldMaterialControl, ByRef previous() As Double, _
        ByVal anchor As Double, ByVal goal As Double, ByVal previousMaximumUse As Double, _
        ByVal middleCut As Long) As Long
    If control.Kind <> cplConcreteCompression Then Exit Function
    Dim previousValue As Double
    If Not control.TryValueAt(previous, previousValue) Then Exit Function
    Dim observedAdvance As Double, gap As Double
    observedAdvance = anchor - previousValue: gap = goal - anchor
    ' Когда прирост уже достаточен для соседних целей, действует общий порядок их проверки.
    If observedAdvance <= 0# Or observedAdvance >= gap / (2# ^ (middleCut + 1)) Then Exit Function
    Dim cut As Long, increment As Double
    For cut = middleCut + 2 To MAX_STEP_CUTS
        increment = gap / (2# ^ cut)
        If increment <= observedAdvance And anchor + increment > previousMaximumUse * control.LimitValue Then
            ShortRisingCompressionCut = cut
            Exit Function
        End If
    Next cut
End Function

' При последовательном сокращении шагов после пика выбирает деление штатной ширины, не превышающее половины последнего шага.
' Мера использует только принятые поля и применяется в обоих режимах поиска предела.
Private Function ContractedDescendingCut(ByVal firstWidth As Double, ByVal factor As Double) As Long
    Dim index As Long: index = mFields.Count
    If mPeakIndex <= 0 Or mDesignIndex <= 0 Or index - mPeakIndex < 3 Or index - mDesignIndex < 3 Then Exit Function
    If mPeak - factor <= mPolicy.PeakTolerance(mPeak) Then Exit Function
    Dim first() As Double, earlier() As Double, previous() As Double, current() As Double
    first = mFields(index - 3): earlier = mFields(index - 2)
    previous = mFields(index - 1): current = mFields(index)
    Dim earlyLength As Double, middleLength As Double, latestLength As Double
    earlyLength = mSolver.SpatialFieldDistance(first, earlier)
    middleLength = mSolver.SpatialFieldDistance(earlier, previous)
    latestLength = mSolver.SpatialFieldDistance(previous, current)
    If latestLength <= 0# Or latestLength >= middleLength Or middleLength >= earlyLength Or _
            STEP_GROWTH * latestLength > earlyLength Then Exit Function
    Dim cut As Long
    For cut = 1 To MAX_STEP_CUTS
        If firstWidth / (2# ^ cut) <= latestLength / STEP_GROWTH Then
            ContractedDescendingCut = cut
            Exit Function
        End If
    Next cut
End Function

' Считает пробу вперёд от принятой истории, поскольку обратный ход может пересечь другую ветвь материала.
Private Function CompressionBelowBandOnDecline(ByVal material As CCoupledFieldMaterialControl, _
        ByRef anchor() As Double, ByVal current As Double, ByVal bandFloor As Double, ByVal stepsToOrigin As Double) As Boolean
    Dim previous() As Double, trial() As Double, fraction As Double, i As Long, gain As Double, trialMeasure As Double
    previous = mFields(mFields.Count - 1): trial = anchor
    fraction = GeomMin(0.5, stepsToOrigin)
    For i = 1 To UBound(anchor)
        trial(i) = anchor(i) + fraction * (anchor(i) - previous(i))
    Next i
    If Not material.TryValueAt(trial, trialMeasure) Then Exit Function
    gain = (trialMeasure - current) / fraction
    CompressionBelowBandOnDecline = (current + gain * stepsToOrigin < bandFloor * material.LimitValue)
End Function

' Оценивает длину шага до середины полосы локализации по росту меры одной точки.
' Обе меры читаются на одной принятой истории. Прогноз не подтверждает достижение предела.
Private Function MaterialApproachStep(ByVal material As CCoupledFieldMaterialControl, ByRef anchor() As Double) As Double
    Dim previous() As Double, current As Double, increase As Double, gap As Double
    previous = mFields(mFields.Count - 1)
    current = material.ValueAt(anchor)
    gap = 1# - 0.5 * mPolicy.MaterialStrainRelativeTolerance - current / material.LimitValue
    If gap <= 0# Then Exit Function
    increase = (current - material.ValueAt(previous)) / material.LimitValue
    If increase <= gap Then Exit Function
    MaterialApproachStep = (gap / increase) * mSolver.SpatialFieldDistance(previous, anchor)
End Function

' Уточняет техническую границу между принятым полем и равновесной пробой за ней.
' Материальная ветвь у предельной деформации сохраняет прежний поиск.
Private Function TryAcceptSearchBound(ByRef anchor() As Double, ByRef outside() As Double, _
        ByVal outsideFactor As Double, ByVal distance As Double, ByRef factor As Double) As Boolean
    If mDesignIndex = 0 Or factor >= mMaximum Or mBudget.IsExpired Then Exit Function
    If mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then Exit Function
    Dim target() As Double: mPath.TargetSix mMaximum, target
    Dim portion As Double: portion = (mMaximum - factor) / (outsideFactor - factor)
    mSolver.DiscardStep
    If Not mSolver.TryFixedOffsetBoundary(target, anchor, outside, portion, distance, _
            mAbsolute, mRelative, mIterations) Then Exit Function
    Dim use As Double: use = mSolver.GoverningMaterialUse(False)
    If mBudget.IsExpired Or use > 1# Or mPolicy.IsMaterialStrainLocalized(use) Or _
            mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then
        mSolver.DiscardStep
        Exit Function
    End If
    Dim field() As Double: mSolver.CopyTrial field, mActual
    CacheTrialPrefix mFields.Count + 1, True
    mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, mMaximum: mAccepted = mAccepted + 1
    factor = mMaximum: mPeak = factor: mPeakIndex = mFields.Count: mPeakActual = mActual
    TryAcceptSearchBound = True
End Function

' Публикует выдержанную техническую границу без предельной нагрузки и запаса.
Private Function FinishSearchBound(ByVal factor As Double) As Boolean
    If factor <> mMaximum Then Exit Function
    mLastFailure = vbNullString
    mMeta.SetResult rsNumericalFailure, rcSearchBoundReached, rkCapacity, _
        "Достигнута техническая граница поиска " & ChrW$(&H3BB) & " = " & CStr(mMaximum) & ". Предел не подтверждён.", Diagnostics()
    NotifyProgress
    FinishSearchBound = True
End Function

' Отрицательное скалярное произведение приращений определяем в той же метрике, что и шаг поля.
' Убывание нагрузки при развитии повреждения или пластичности не блокируем.
Private Function IsReverseUnloading(ByRef previous() As Double, ByRef trial() As Double, _
        ByVal last As Double, ByVal moved As Double, ByVal factor As Double) As Boolean
    If mTrace.Count <= mVariableStart Then Exit Function
    Dim fraction As Double, prior As Double
    mTrace.ReadPoint mTrace.Count - 1, fraction, prior
    If fraction <> 1# Or prior >= factor Then Exit Function
    If Not IsBackwardFieldStep(previous, trial, last, moved) Then Exit Function
    IsReverseUnloading = mSolver.HasReversibleASDStep
End Function

' Определяет знак скалярного произведения приращений по трём длинам в тензорной метрике.
Private Function IsBackwardFieldStep(ByRef previous() As Double, ByRef trial() As Double, _
        ByVal last As Double, ByVal moved As Double) As Boolean
    Dim chord As Double
    chord = mSolver.SpatialFieldDistance(previous, trial)
    IsBackwardFieldStep = (chord * chord < last * last + moved * moved)
End Function

' Сохраняет подтверждённую нисходящую пробу при отказе локального силового продолжения.
' Оба прогноза проверяются на немного увеличенной нагрузке от той же принятой истории.
Private Function TryKeepRisingPath(ByRef previous() As Double, ByRef anchor() As Double, ByVal prior As Double, _
        ByVal factor As Double, ByVal last As Double, ByRef phase() As Double, ByRef target As Double, _
        ByRef h As Double, ByRef found As Double, ByRef original() As Double) As Boolean
    Dim increment As Double, ahead As Double, delta() As Double, forecast() As Double, i As Long
    Dim forward() As Double, span As Double, coordinate As Double
    increment = 0.25 * GeomMin(mPolicy.PeakTolerance(factor), factor - prior) ' Проба короче принятого прироста и допуска оценки пика.
    ahead = factor + increment
    If ahead <= factor Or ahead > mMaximum Then TryKeepRisingPath = True: Exit Function
    delta = anchor: forecast = anchor
    For i = 1 To UBound(anchor)
        delta(i) = anchor(i) - previous(i)
        forecast(i) = anchor(i) + increment / (factor - prior) * delta(i)
    Next i
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, delta, forward, coordinate, span) Then _
        TryKeepRisingPath = True: Exit Function
    If mBudget.IsExpired Then Exit Function
    mSolver.DiscardStep
    mRisingForceAttempts = mRisingForceAttempts + 1
    Dim load() As Double, initial As Variant, fallback As Variant
    mPath.TargetSix ahead, load: initial = forecast: fallback = original
    If mSolver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), mAbsolute, mRelative, mIterations, _
            initialField:=initial, fallbackField:=fallback) Then
        Dim trial() As Double, forces() As Double, projection As Double, distance As Double, use As Double
        mSolver.CopyTrial trial, forces
        distance = mSolver.SpatialFieldDistance(anchor, trial)
        For i = 1 To UBound(anchor): projection = projection + forward(i) * (trial(i) - anchor(i)): Next i
        use = mSolver.GoverningMaterialUse(False)
        ' Требуем шаг короче половины принятого и отклонение от его направления не более 60 градусов.
        If distance > 0# And distance <= 0.5 * last And projection >= 0.5 * distance And _
                use < 1# And Not mPolicy.IsMaterialStrainLocalized(use) Then
            If Not mBudget.IsExpired And mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1# Then
                found = ahead: h = distance: phase = forward: target = coordinate + projection
                mRisingForceAccepted = mRisingForceAccepted + 1
                TryKeepRisingPath = True
                Exit Function
            End If
        End If
    End If
    mSolver.DiscardStep
    If Not mBudget.IsExpired Then _
        TryKeepRisingPath = mSolver.TryRestoreControlledTrial(mOffset, mDirection, phase, target, found, original, mAbsolute, mRelative)
End Function

' Продолжает поле вдоль последней секущей. При конфликте прогнозов отдельная проба
' ищет ближайшее равновесие с множителем от последнего принятого значения и выше.
Private Function TryForwardSecant(ByRef previous() As Double, ByRef anchor() As Double, ByVal factor As Double, _
        ByRef phase() As Double, ByRef target As Double, ByRef h As Double, ByRef found As Double, _
        Optional ByVal requireNondecreasingLoad As Boolean = False, Optional ByVal maximumLengthFactor As Double = 0.5) As Boolean
    Dim delta() As Double, forecast() As Double, i As Long, origin As Double, length As Double, guess As Double
    Dim prior As Double, fraction As Double, plane As New CCoupledFieldPhaseControl, selected As ICoupledFieldConstraint
    mTurnChecks = mTurnChecks + 1
    mSolver.DiscardStep
    If mBudget.IsExpired Then Exit Function
    delta = anchor: forecast = anchor
    For i = 1 To UBound(anchor): delta(i) = anchor(i) - previous(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, delta, phase, origin, length) Then Exit Function
    mTrace.ReadPoint mTrace.Count - 1, fraction, prior
    h = GeomMin(h, maximumLengthFactor * length): target = origin + h
    For i = 1 To UBound(anchor): forecast(i) = anchor(i) + h / length * delta(i): Next i
    guess = factor + h / length * (factor - prior)
    plane.Initialize phase, target: Set selected = plane
    If requireNondecreasingLoad Then
        mRectangularAttempts = mRectangularAttempts + 1
        If Not mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, target, guess, found, forecast, _
                h, mAbsolute, mRelative, mIterations, constraint:=selected, refinedControl:=True, _
                acceptedFieldRadius:=h, acceptedLambda:=factor, rectangularFieldCorrection:=True, requireNondecreasingLoad:=True) Then Exit Function
        mRectangularAccepted = mRectangularAccepted + 1
    Else
        If Not TryCorrection(phase, target, guess, found, forecast, h, factor, selected) Then Exit Function
    End If
    If Not TryLocateMaterialCrossing(phase, target, h, factor, found) Then Exit Function
    If requireNondecreasingLoad And found < factor Then Exit Function
    mTurnSolved = mTurnSolved + 1
    TryForwardSecant = True
End Function

' Ограничивает ошибку линейного прогноза нагрузки по двум последним секущим физической длины поля.
' Это управление шагом; точность результата отдельно проверяет независимый полный путь.
Private Function CurvatureStepLimit(ByVal factor As Double) As Double
    CurvatureStepLimit = 1E+30
    If mFields.Count < mVariableStart + 2 Or factor <= 0# Then Exit Function
    Dim a() As Double, b() As Double, c() As Double, first As Double, second As Double
    Dim fraction As Double, left As Double, middle As Double, right As Double, curvature As Double
    a = mFields(mFields.Count - 2): b = mFields(mFields.Count - 1): c = mFields(mFields.Count)
    first = mSolver.SpatialFieldDistance(a, b): second = mSolver.SpatialFieldDistance(b, c)
    If first <= 0# Or second <= 0# Then Exit Function
    mTrace.ReadPoint mTrace.Count - 2, fraction, left
    If fraction <> 1# Then Exit Function
    mTrace.ReadPoint mTrace.Count - 1, fraction, middle
    mTrace.ReadPoint mTrace.Count, fraction, right
    curvature = 2# * Abs((right - middle) / second - (middle - left) / first) / (first + second)
    If curvature > 0# Then CurvatureStepLimit = Sqr(2# * mStepErrorShare * mPolicy.PeakTolerance(factor) / curvature)
End Function

' Наблюдённый спад завершает прослеживание; выдача предела требует отдельной оценки точности.
Private Function StopAtObservedDrop(ByVal factor As Double) As Boolean
    If Not mPolicy.StopAfterFirstPeak Then Exit Function
    If Not mPolicy.HasRequiredPeakDrop(mPeak, 0#, factor, 0#) Then Exit Function
    StopUnfinished False, "Проверяется спад с учётом погрешности равновесий."
    StopAtObservedDrop = True
End Function

' Продвигает реальное правое плечо, когда наблюдённый спад ещё не отделён от неопределённости равновесий.
Friend Function AdvanceDropWitness() As Boolean
    If Not mReady Or Not mFollowed Or Not mPolicy.StopAfterFirstPeak Then _
        InvalidInput "Для уточнения спада нужна начатая ветвь поиска первого пика."
    If mMaterialEnd Then Exit Function
    If mBudget.IsExpired Then StopUnfinished True: Exit Function
    Dim fraction As Double, factor As Double
    mTrace.ReadPoint mTrace.Count, fraction, factor
    If fraction <> 1# Or factor = 0# Then Exit Function
    Do
        NotifyProgress
        If mBudget.IsExpired Then StopUnfinished True: Exit Function
        If Not AdvanceContinuation(factor) Then
            StopUnfinished mBudget.IsExpired
            Exit Function
        End If
        If FinishPathOrigin(factor) Then Exit Do
        If FinishMaterialEnd Then Exit Do
        If StopAtObservedDrop(factor) Then Exit Do
    Loop
    AdvanceDropWitness = True
End Function

' На устойчиво нисходящем участке допускает ровно нулевую переменную нагрузку в окрестности последнего хода.
' Граничное поле решается на постоянных шести усилиях после принятой материальной истории.
Private Function TryAdvanceToPathOrigin(ByRef factor As Double) As Boolean
    If mBudget.IsExpired Or factor <= 0# Or mFields.Count < mVariableStart + 2 Then Exit Function
    Dim fraction As Double, previousLoad As Double, olderLoad As Double, loadStep As Double
    mTrace.ReadPoint mFields.Count - 1, fraction, previousLoad
    If fraction <> 1# Then Exit Function
    loadStep = previousLoad - factor
    ' Нуль может лежать немного дальше одного шага при последовательном делении остатка нагрузки.
    If STEP_GROWTH * loadStep < factor Then Exit Function
    mTrace.ReadPoint mFields.Count - 2, fraction, olderLoad
    If fraction <> 1# Or olderLoad <= previousLoad Then Exit Function
    Dim anchor() As Double, previous() As Double, field() As Double, distance As Double, use As Double
    anchor = mFields(mFields.Count): previous = mFields(mFields.Count - 1)
    distance = mSolver.SpatialFieldDistance(previous, anchor)
    If distance <= 0# Then Exit Function
    If Not mSolver.TryFixedOffsetBoundary(mOffset, anchor, previous, -factor / loadStep, STEP_GROWTH * distance, _
            mAbsolute, mRelative, mIterations, verifyPredictionOnly:=True) Then Exit Function
    use = mSolver.GoverningMaterialUse(False)
    If mBudget.IsExpired Or use > 1# Or mPolicy.IsMaterialStrainLocalized(use) Then mSolver.DiscardStep: Exit Function
    mSolver.CopyTrial field, mActual
    CacheTrialPrefix mFields.Count + 1, False
    mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, 0#: mAccepted = mAccepted + 1
    factor = 0#: TryAdvanceToPathOrigin = True
End Function

' Отмечает граничное равновесие. Подтверждение заданного спада остаётся проверкой пика и правого плеча.
Private Function FinishPathOrigin(ByVal factor As Double) As Boolean
    If factor <> 0# Then Exit Function
    Dim declined As Boolean, descending As Boolean, best As Double
    Dim reason As String: reason = "Достигнуто " & ChrW$(&H3BB) & " = 0 при постоянной нагрузке"
    mTrace.ReadAcceptedStage mRelative, best, declined, descending
    mMeta.SetResult rsNumericalFailure, rcLoadPathReturnedToZero, rkCapacity, _
        mPolicy.UnfinishedComment(reason, declined, descending, False), Diagnostics()
    NotifyProgress
    FinishPathOrigin = True
End Function

' Перед новым пиком сохраняет ссылку на префикс предыдущей точки для проверки нижней границы максимума.
Private Sub CacheTrialPrefix(ByVal index As Long, ByVal newPeak As Boolean)
    If Not mPolicy.StopAfterFirstPeak Then
        If mWindowWidth > 0# And newPeak Then
            ' После длинного окна проверка вершины восстанавливает только сохранённый материальный префикс.
            Set mPeakBefore = mSolver.CaptureASDHistory: mPeakBeforeIndex = index
        End If
        Exit Sub
    End If
    If newPeak Then
        Set mSupportBefore = mTailBefore
        mSupportBeforeIndex = mTailBeforeIndex
    End If
    Set mTailBefore = mSolver.CaptureASDHistory: mTailBeforeIndex = index
    If newPeak Then Set mPeakBefore = mTailBefore: mPeakBeforeIndex = index
End Sub

' Возвращает снимок для точной проверки; решатель заново сверяет весь префикс, операторы и материалы.
Friend Function CheckpointBefore(ByVal index As Long) As CCoupledASDHistoryCheckpoint
    If index = mPeakBeforeIndex Then
        Set CheckpointBefore = mPeakBefore
    ElseIf index = mTailBeforeIndex Then
        Set CheckpointBefore = mTailBefore
    ElseIf index = mSupportBeforeIndex Then
        Set CheckpointBefore = mSupportBefore
    End If
End Function

' При пересечении заданной нагрузки принимает отдельное равновесие lambda=1.
' Прогноз служит только начальным полем; усилия, материал и срок проверяются заново.
Private Function TryAcceptDesignPoint(ByRef anchor() As Double, ByRef forecast() As Double, _
        ByVal left As Double, ByVal right As Double) As Boolean
    Dim seed() As Double, load() As Double, field() As Double, initial As Variant, i As Long, fraction As Double
    fraction = (1# - left) / (right - left): seed = anchor
    For i = 1 To UBound(seed): seed(i) = anchor(i) + fraction * (forecast(i) - anchor(i)): Next i
    initial = seed: mPath.TargetSix 1#, load: mSolver.DiscardStep
    mDesignAttempts = mDesignAttempts + 1
    If mBudget.IsExpired Then Exit Function
    If Not mDesignBranch Is Nothing Then
        TryAcceptDesignPoint = mDesignBranch.AcceptDesignFromField(mFields, mTrace, initial)
        If Not TryAcceptDesignPoint Then mSolver.DiscardStep
        Exit Function
    End If
    If mSolver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), _
            mAbsolute, mRelative, mIterations, initial) Then
        If Not mBudget.IsExpired And mSolver.GoverningMaterialUse(False) <= 1# And _
                mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1# Then
            mSolver.CopyTrial field, mActual
            CacheTrialPrefix mFields.Count + 1, (mPeak < 1#)
            mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, 1#: mAccepted = mAccepted + 1
            mDesignIndex = mFields.Count
            If mPeak < 1# Then mPeak = 1#: mPeakIndex = mDesignIndex: mPeakActual = mActual
            TryAcceptDesignPoint = True
            Exit Function
        End If
    End If
    mLastFailure = "Не подтверждено отдельное равновесие заданной нагрузки lambda=1. " & mSolver.ResultMeta.DiagnosticDetails
    mSolver.DiscardStep
End Function

' Сначала проверяет короткую обычную поправку; после отказа решает ту же систему независимым корректором.
' Обе стратегии имеют общий физический контроль и не принимают материальную историю.
Private Function TryCorrection(ByRef phase() As Double, ByVal coordinate As Double, ByVal guess As Double, _
        ByRef found As Double, ByRef forecast() As Double, ByVal h As Double, ByVal acceptedFactor As Double, _
        ByVal selected As ICoupledFieldConstraint, Optional ByVal affineForecast As Boolean = False, _
        Optional ByVal maximumCalls As Long = 0, Optional ByVal retryOriginalForecast As Boolean = False, _
        Optional ByVal stage As EFieldCorrectionStage = fcsUsual, Optional ByRef deferredSeed As Variant, _
        Optional ByVal deferRectangular As Boolean = False) As Boolean
    On Error GoTo Failed
    Dim guidedForecast() As Double, guidedGuess As Double, reusedForecast As Boolean
    guidedForecast = forecast: guidedGuess = guess
    If stage = fcsDeferredGuided Then
        If CLng(deferredSeed(0)) = mSolver.AcceptedRevision Then
            guidedForecast = deferredSeed(1): guidedGuess = deferredSeed(2): reusedForecast = deferredSeed(3)
        Else
            stage = fcsUsual
        End If
    End If
    If mTryOrdinary And Not affineForecast And stage <> fcsDeferredGuided Then
        Dim revision As Long, trial() As Double, anchor() As Double, resultants() As Double, valid As Boolean
        revision = mSolver.AcceptedRevision: mOrdinaryAttempts = mOrdinaryAttempts + 1
        mSolver.BeginFieldSeed selected
        valid = mSolver.TryDeformationStep(mOffset, mDirection, phase, coordinate, guess, found, _
            mAbsolute, mRelative, GeomMin(ORDINARY_CORRECTION_ITERATIONS, mIterations), consistentControl:=True, initialField:=forecast, fieldConstraint:=selected)
        Dim seed() As Double, seedLambda As Double, seedUse As Double, seedInitialUse As Double, hasSeed As Boolean
        hasSeed = mSolver.TryCopyFieldSeed(selected, seed, seedLambda, seedUse, seedInitialUse)
        If mSolver.AcceptedRevision <> revision Then InvalidInput "Обычная проба изменила принятую историю продолжения."
        If valid Then
            mSolver.CopyTrial trial, resultants: mSolver.CopyAccepted anchor
            valid = (found > 0# And found <= mMaximum And mSolver.GoverningMaterialUse(False) <= 1# And _
                mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1# And mSolver.SpatialFieldDistance(anchor, trial) <= 2# * h)
        End If
        If valid Then
            mOrdinaryAccepted = mOrdinaryAccepted + 1: TryCorrection = True
            Exit Function
        End If
        If hasSeed And seedUse < seedInitialUse And seedLambda > 0# And seedLambda <= mMaximum Then
            mSolver.CopyAccepted anchor
            If mSolver.SpatialFieldDistance(anchor, seed) <= 2# * h Then
                guidedForecast = seed: guidedGuess = seedLambda: reusedForecast = True
            End If
        End If
        mSolver.DiscardStep
    End If
    If stage = fcsOrdinaryOnly Then
        deferredSeed = Array(mSolver.AcceptedRevision, guidedForecast, guidedGuess, reusedForecast)
        Exit Function
    End If
    If mBudget.IsExpired Then Exit Function
    If reusedForecast Then mOrdinarySeedReused = mOrdinarySeedReused + 1
    If affineForecast Then mAffineAttempts = mAffineAttempts + 1
    TryCorrection = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guidedGuess, found, guidedForecast, _
        h, mAbsolute, mRelative, mIterations, constraint:=selected, refinedControl:=True, _
        acceptedFieldRadius:=h, acceptedLambda:=acceptedFactor, affineFieldForecast:=affineForecast, maximumFieldCalls:=maximumCalls)
    If Not TryCorrection And reusedForecast And retryOriginalForecast And Not mBudget.IsExpired Then
        mSolver.DiscardStep: mOriginalForecastAttempts = mOriginalForecastAttempts + 1 ' Меньшая начальная невязка не гарантирует удачного старта; принятое поле и условие остаются теми же.
        TryCorrection = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, found, forecast, _
            h, mAbsolute, mRelative, mIterations, constraint:=selected, refinedControl:=True, _
            acceptedFieldRadius:=h, acceptedLambda:=acceptedFactor, affineFieldForecast:=affineForecast, maximumFieldCalls:=maximumCalls)
        If TryCorrection Then mOriginalForecastAccepted = mOriginalForecastAccepted + 1
    End If
    If Not TryCorrection And retryOriginalForecast And Not deferRectangular And Not mBudget.IsExpired Then
        mSolver.DiscardStep: mRectangularAttempts = mRectangularAttempts + 1 ' После отказа квадратной системы уточнение проверяет все слабые строки и шесть сил прямоугольным корректором от исходного прогноза.
        TryCorrection = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, found, forecast, _
            h, mAbsolute, mRelative, mIterations, constraint:=selected, refinedControl:=True, _
            acceptedFieldRadius:=h, acceptedLambda:=acceptedFactor, affineFieldForecast:=affineForecast, _
            maximumFieldCalls:=maximumCalls, rectangularFieldCorrection:=True)
        If TryCorrection Then mRectangularAccepted = mRectangularAccepted + 1
    End If
    Exit Function
Failed:
    Dim number As Long, source As String, reason As String
    number = Err.Number: source = Err.Source: reason = Err.Description
    mSolver.DiscardFieldSeed
    Err.Raise number, source, reason
End Function

' Наблюдатель получает независимые снимки; изменяемая коллекция решателя наружу не передаётся.
Private Sub NotifyProgress()
    If mProgress Is Nothing Then Exit Sub
    Dim snapshot As New Collection, field() As Double, i As Long
    For i = 1 To mFields.Count
        field = mFields(i): snapshot.Add field
    Next i
    mProgress.Report snapshot, mTrace.CopyPrefix(mTrace.Count), mMeta.Clone
End Sub

' Медиана физических приращений не зависит от числа попыток Ньютона и единиц усилий.
Private Function MedianStep(ByVal window As Long) As Double
    Dim count As Long, i As Long, j As Long, value As Double, lengths() As Double, a() As Double, b() As Double
    count = GeomMin(window, mFields.Count - mVariableStart): ReDim lengths(1 To count)
    For i = 1 To count
        a = mFields(mFields.Count - count + i - 1): b = mFields(mFields.Count - count + i)
        value = mSolver.SpatialFieldDistance(a, b): j = i - 1
        Do While j > 0
            If lengths(j) <= value Then Exit Do
            lengths(j + 1) = lengths(j): j = j - 1
        Loop
        lengths(j + 1) = value
    Next i
    If count Mod 2 = 0 Then MedianStep = 0.5 * (lengths(count \ 2) + lengths(count \ 2 + 1)) Else MedianStep = lengths((count + 1) \ 2)
End Function

' Отделяет время, численный отказ и материальное окончание с непроверенным предшествующим максимумом.
Private Sub StopUnfinished(ByVal timedOut As Boolean, Optional ByVal reason As String = vbNullString)
    Dim declined As Boolean, descending As Boolean, best As Double, cause As String
    mTrace.ReadAcceptedStage mRelative, best, declined, descending
    cause = "NumFail"
    If timedOut Then cause = "TimeOut"
    mMeta.SetResult IIf(timedOut, rsTimeOut, rsNumericalFailure), IIf(timedOut, rcTimeLimitReached, rcNumericalFailure), rkCapacity, _
        mPolicy.UnfinishedComment(cause, declined, descending, False, materialAwaitingPeak:=mMaterialEnd), Diagnostics()
    If Not timedOut And mLastTrialAboveMaximum And Not mMaterialEnd Then
        mMeta.ResultComment = mMeta.ResultComment & " Последняя проба выше границы поиска " & ChrW$(&H3BB) & " = " & CStr(mMaximum) & "."
    End If
    If Len(reason) > 0 Then mMeta.ResultComment = mMeta.ResultComment & " " & reason
End Sub

' Формирует короткие проверяемые счётчики без доступа к Excel или файлам.
Friend Function Diagnostics() As String
    Diagnostics = "Продолжение полного поля: принято " & CStr(mAccepted) & ", отклонено " & CStr(mRejected) & _
        ", максимум lambda " & CStr(mPeak) & ", общий счётчик " & CStr(mBudget.ElapsedSeconds) & " с."
    If mTryOrdinary Then Diagnostics = Diagnostics & " Обычная поправка: " & CStr(mOrdinaryAccepted) & "/" & CStr(mOrdinaryAttempts) & "."
    If mWindowFirstIndex > 0 Then Diagnostics = Diagnostics & " Оконная фаза после поля " & CStr(mWindowFirstIndex) & _
        ": принято " & CStr(mWindowAccepted) & ", возвратов к обычному шагу " & CStr(mWindowReturns) & "."
    If mWidenedPhaseTried Then Diagnostics = Diagnostics & " Расширенная фаза: принято " & _
        CStr(Abs(CLng(mWidenedPhaseAccepted))) & " из 1."
    If mDistributedPhaseAttempts > 0 Then Diagnostics = Diagnostics & " Распределённая фаза: принято " & _
        CStr(mDistributedPhaseAccepted) & " из " & CStr(mDistributedPhaseAttempts) & " проб."
    If mWindowResultantRejections > 0 Then Diagnostics = Diagnostics & _
        " Отклонено по шести усилиям без повторной сборки " & CStr(mWindowResultantRejections) & "."
    If mCompressionAdvances > 0 Then Diagnostics = Diagnostics & " Шагов с контролем роста сжатия: " & CStr(mCompressionAdvances) & "."
    If mRisingCompressionProbes > 0 Then Diagnostics = Diagnostics & " Одиночные пробы при замедлении сжатия: принято " & _
        CStr(mRisingCompressionAccepted) & " из " & CStr(mRisingCompressionProbes) & "."
    If mTurnChecks > 0 Then Diagnostics = Diagnostics & " Обратимая разгрузка. Продолжено по секущей " & CStr(mTurnSolved) & " из " & CStr(mTurnChecks) & "."
    If mBoundedForecastAttempts > 0 Then Diagnostics = Diagnostics & " Поправки прогноза у максимума: " & _
        CStr(CLng(mBoundedForecastStage)) & " из " & CStr(mBoundedForecastAttempts) & "."
    If mShortSecantGrowthAttempts > 0 Then Diagnostics = Diagnostics & " Укрупнение короткой секущей: " & _
        CStr(mShortSecantGrowthAccepted) & " из " & CStr(mShortSecantGrowthAttempts) & " проб."
    If mSecantTrials > 0 Then Diagnostics = Diagnostics & " Поправок по секущей решено " & CStr(mSecantSolved) & " из " & CStr(mSecantTrials) & "."
    If mRisingForceAttempts > 0 Then Diagnostics = Diagnostics & " Продолжений роста при проверке спада: " & _
        CStr(mRisingForceAccepted) & " из " & CStr(mRisingForceAttempts) & "."
    If mApproachOrderProbes > 0 Then Diagnostics = Diagnostics & " Ранних четвертных проб у материала: " & CStr(mApproachOrderProbes) & "."
    If mOrdinarySeedReused > 0 Then Diagnostics = Diagnostics & " Прогнозов из обычной поправки: " & CStr(mOrdinarySeedReused) & "."
    If mOriginalForecastAttempts > 0 Then Diagnostics = Diagnostics & " Исходный прогноз при уточнении: принято " & _
        CStr(mOriginalForecastAccepted) & " из " & CStr(mOriginalForecastAttempts) & " повторов."
    If mRectangularAttempts > 0 Then Diagnostics = Diagnostics & " Прямоугольный резерв: принято " & _
        CStr(mRectangularAccepted) & " из " & CStr(mRectangularAttempts) & " проб."
    If mRefinementRebases > 0 Then Diagnostics = Diagnostics & " Начало фазового интервала перенесено к принятому полю: " & CStr(mRefinementRebases) & "."
    If mPredictionHistoryFallbacks > 0 Then Diagnostics = Diagnostics & " Выборов ненулевой секущей для прогноза: " & CStr(mPredictionHistoryFallbacks) & "."
    If mDesignAttempts > 0 Then Diagnostics = Diagnostics & " Точных проверок lambda=1: " & CStr(mDesignAttempts) & "."
    If mExtensionAttempts > 0 Then Diagnostics = Diagnostics & " Прогноз предельной деформации " & CStr(mExtensionAccepted) & _
        "/" & CStr(mExtensionAttempts) & ", с регуляризацией " & CStr(mDampedExtensions) & "."
    If mEventChecks > 0 Then Diagnostics = Diagnostics & " Материальных событий принято " & CStr(mEventAccepted) & "/" & CStr(mEventChecks) & "."
    If mMaterialCorrections > 0 Then Diagnostics = Diagnostics & " Уточнений равновесия при заданной деформации " & CStr(mMaterialCorrections) & "."
    If mMaterialCorrected Then Diagnostics = Diagnostics & " До уточнения ошибка lambda " & CStr(mInitialMaterialError) & _
        ", после уточнения невязка, МПа " & CStr(mCorrectionResidual) & ", оценка по невязке " & CStr(mUncertainty) & ", остаток до предела " & CStr(mRemainder) & "."
    If mAffineAttempts > 0 Then Diagnostics = Diagnostics & " Аффинный резерв: принято " & CStr(mAffineAccepted) & " из " & CStr(mAffineAttempts) & " проб."
    If mTensionPhaseAttempts > 0 Then Diagnostics = Diagnostics & " Поправки по фазе растяжения ASD: принято " & _
        CStr(mTensionPhaseAccepted) & " из " & CStr(mTensionPhaseAttempts) & " проб."
    If mDeferredCompressionTurns > 0 Then Diagnostics = Diagnostics & " Отложено проб сжатия после смены знака прироста: " & _
        CStr(mDeferredCompressionTurns) & "."
    If mEarlyCompressionAttempts > 0 Then Diagnostics = Diagnostics & " Ранние короткие цели сжатия: принято " & _
        CStr(mEarlyCompressionAccepted) & " из " & CStr(mEarlyCompressionAttempts) & " проб."
    If mContractedAttempts > 0 Then Diagnostics = Diagnostics & " Короткие поправки после сокращения шага: принято " & _
        CStr(mContractedAccepted) & " из " & CStr(mContractedAttempts) & " проб."
    If mAnchorRebalanceAttempts > 0 Then Diagnostics = Diagnostics & " Поправка равновесия принятой опоры: принято " & _
        CStr(Abs(CLng(mAnchorRebalanceUsed))) & " из " & CStr(mAnchorRebalanceAttempts) & " проб."
    If mMaterialEnd Then Diagnostics = Diagnostics & " Материал " & CStr(mEndKind) & ", точка " & CStr(mEndPoint) & _
        ", станция " & CStr(mEndSide) & ", использование " & CStr(mEndUse) & ", ошибка lambda " & CStr(mUncertainty + mRemainder) & "."
    Diagnostics = Diagnostics & mCompressionIntervalDetails
    If mMaterialEnd Then Diagnostics = Diagnostics & " Определяющая мера " & CStr(mEndMeasure) & ", физический предел " & CStr(mEndPhysicalLimit) & "."
    If Len(mLastFailure) > 0 Then Diagnostics = Diagnostics & " Последняя отклонённая проба: " & mLastFailure
End Function

' Возвращает принятую историю для штатной публикации и независимого повтора.
Friend Sub CopyAccepted(ByRef fields As Collection, ByRef trace As CCoupledLoadTrace)
    Set fields = mFields: Set trace = mTrace
End Sub

' Возвращает наибольший допустимый множитель, не называя его автоматически предельным.
Friend Property Get BestLambda() As Double
    BestLambda = mPeak
End Property

' Сообщает достигнутый материальный критерий отдельно от статуса максимума.
Friend Function ReadMaterialEnd(ByRef kind As ECoupledPhysicalLimitKind, ByRef point As Long, ByRef side As Long, _
        ByRef utilization As Double, ByRef errorBound As Double, Optional ByRef criticalMeasure As Double, _
        Optional ByRef physicalLimit As Double) As Boolean
    If Not mMaterialEnd Then Exit Function
    kind = mEndKind: point = mEndPoint: side = mEndSide: utilization = mEndUse
    errorBound = mUncertainty + mRemainder: criticalMeasure = mEndMeasure: physicalLimit = mEndPhysicalLimit
    ReadMaterialEnd = True
End Function

' Передаёт материальный конец только при совпадении с максимумом; решение относительно lambda=1 принимает CCapacityResult.
Friend Function CopyTerminalMaximum(ByRef factor As Double, ByRef actual() As Double, ByRef errorBound As Double, _
        ByRef designVerified As Boolean) As Boolean
    If Not mMaterialEnd Or mPeakIndex <> mFields.Count Then Exit Function
    ' У фазового корректора результатанты новой вершины сохранены вместе с её индексом.
    factor = mEndFactor: actual = mPeakActual: errorBound = mUncertainty + mRemainder
    designVerified = (mDesignIndex > 0 And mDesignIndex <= mPeakIndex)
    CopyTerminalMaximum = True
End Function

' Передаёт независимую метаинформацию без права изменить состояние регулятора.
Friend Property Get ResultMeta() As CResultMeta
    Set ResultMeta = mMeta.Clone
End Property

' Обозначает ошибку контракта, а не физическое разрушение.
Private Sub InvalidInput(ByVal reason As String)
    Err.Raise 5, "CCoupledFieldContinuation", reason
End Sub

' Проверяет приближение к ограничению. В знаковой оценке запас деформации включён в систему границ.
Private Function TryMaterialRemainder(ByVal material As CCoupledFieldMaterialControl, ByRef field() As Double, _
        ByVal factor As Double, ByVal priorFactor As Double, ByRef remainder As Double) As Boolean
    Dim value As Double, prior As Double, acceptedField() As Double
    value = material.ValueAt(field) / material.LimitValue
    If value > 1# Or Not mPolicy.IsMaterialStrainLocalized(value) Then Exit Function
    mSolver.CopyAccepted acceptedField
    prior = material.ValueAt(acceptedField) / material.LimitValue ' Текущая мера может быть ниже накопленного максимума при разгрузке этой точки.
    If value <= prior Then Exit Function
    remainder = 0#
    If Not (mUseSignedSteelTerminal And material.Kind = cplSteel) Then _
        remainder = (1# - value) * Abs(factor - priorFactor) / (value - prior)
    TryMaterialRemainder = True
End Function

' Считает единую оценку для проверки и уточнения стальной точки в выбранном режиме продолжения.
Private Function EstimateMaterialUncertainty(ByVal material As CCoupledFieldMaterialControl, ByRef estimate As Double, _
        Optional ByVal useMeasuredResidual As Boolean = False, Optional ByVal resolutionThreshold As Double = -1#, _
        Optional ByRef resolutionLower As Double = -1#, Optional ByVal projectedAllowance As Double = -1#) As Boolean
    resolutionLower = -1#
    If mUseSignedSteelTerminal And material.Kind = cplSteel Then
        EstimateMaterialUncertainty = mSolver.TrySignedSteelTerminalBound(mAbsolute, material, estimate, _
            resolutionThreshold, resolutionLower)
    ElseIf useMeasuredResidual Then
        EstimateMaterialUncertainty = mSolver.TrialMeasuredLambdaUncertainty(estimate)
    Else
        EstimateMaterialUncertainty = mSolver.TrialLambdaUncertainty(mAbsolute, 0#, estimate, componentwise:=True, _
            projectedAllowance:=projectedAllowance)
    End If
End Function

' Уточняет ту же материальную цель без принятия промежуточного состояния.
' Возвращает пригодность пробного поля. Если поправка не прошла проверку, восстанавливает исходное равновесие.
Private Function RefineMaterialEquilibrium(ByVal material As CCoupledFieldMaterialControl, ByRef phase() As Double, _
        ByVal coordinate As Double, ByVal priorFactor As Double, ByVal moved As Double, ByRef field() As Double, _
        ByRef factor As Double, ByRef use As Double, ByRef verified As Boolean) As Boolean
    Dim tolerance As Double, toleranceRatio As Double, absoluteUse As Double
    tolerance = mPolicy.MaterialTolerance(factor, factor)
    RefineMaterialEquilibrium = True
    If mRemainder >= tolerance Or mUncertainty <= 0# Or mBudget.IsExpired Then Exit Function
    toleranceRatio = (tolerance - mRemainder) / mUncertainty ' Доля исходного допуска, доступная равновесию после оценки оставшегося участка по секущей.
    absoluteUse = mSolver.CandidateEquilibriumUse(mAbsolute, 0#)
    If absoluteUse > 0# Then toleranceRatio = toleranceRatio * mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) / absoluteUse ' Перевод из абсолютного порога сопряжённой оценки в общий силовой допуск.
    If toleranceRatio <= 0# Or toleranceRatio >= 1# Then Exit Function
    Dim revised As Double, trial() As Double, actual() As Double, utilization As Double, point As Long, side As Long
    Dim kind As ECoupledPhysicalLimitKind, remainder As Double, measured As Double
    Dim attempt As Long, solved As Boolean
    For attempt = 1 To 2
        If mBudget.IsExpired Then Exit For
        mMaterialCorrections = mMaterialCorrections + 1
        If attempt = 1 Then
            solved = mSolver.TryDeformationStep(mOffset, mDirection, phase, coordinate, factor, revised, _
                mAbsolute * toleranceRatio, mRelative * toleranceRatio, GeomMin(mIterations, ORDINARY_CORRECTION_ITERATIONS), _
                consistentControl:=True, initialField:=field, fieldConstraint:=material)
        Else
            If priorFactor <= 0# Then Exit For
            ' Уточняет ту же меру и историю с контролем силовых и слабых уравнений в общей окрестности.
            mSolver.DiscardStep
            solved = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, factor, revised, field, moved, _
                mAbsolute * toleranceRatio, mRelative * toleranceRatio, GeomMin(mIterations, ORDINARY_CORRECTION_ITERATIONS), _
                constraint:=material, refinedControl:=True, acceptedFieldRadius:=2# * moved, acceptedLambda:=priorFactor, _
                rectangularFieldCorrection:=True)
        End If
        If Not solved Then GoTo NextCorrection
        If revised <= 0# Or revised > mMaximum Or Abs(revised - factor) >= tolerance Then GoTo NextCorrection
        If mDesignIndex = 0 And factor < 1# And revised >= 1# Then GoTo NextCorrection
        mSolver.CopyTrial trial, actual
        If mSolver.SpatialFieldDistance(field, trial) > moved Then GoTo NextCorrection
        utilization = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
        If utilization > 1# Or kind <> material.Kind Or point <> material.Point Or side <> material.Side Then GoTo NextCorrection
        If Not TryMaterialRemainder(material, trial, revised, priorFactor, remainder) Then GoTo NextCorrection
        If Not EstimateMaterialUncertainty(material, measured, useMeasuredResidual:=True) Then GoTo NextCorrection
        If measured + remainder > mPolicy.MaterialTolerance(revised, revised) Then GoTo NextCorrection
        mInitialMaterialError = mUncertainty + mRemainder
        mCorrectionResidual = mAbsolute * mSolver.CandidateEquilibriumUse(mAbsolute, 0#)
        mUncertainty = measured: mRemainder = remainder: mMaterialCorrected = True
        field = trial: mActual = actual: factor = revised: use = utilization: verified = True
        Exit Function
NextCorrection:
    Next attempt
    mSolver.DiscardStep
    RefineMaterialEquilibrium = False
    If mBudget.IsExpired Then Exit Function
    Dim load() As Double
    mPath.TargetSix factor, load
    RefineMaterialEquilibrium = mSolver.TryCheckForceField(load, field, mAbsolute, mRelative)
End Function

' Уточняет исходный кандидат до принятия истории. Сохраняет активное ограничение, равновесие и направление шага.
Private Function TryRefineMaterialEvent(ByVal material As CCoupledFieldMaterialControl, ByRef phase() As Double, _
        ByVal coordinate As Double, ByVal priorFactor As Double, ByRef field() As Double, ByRef factor As Double) As Boolean
    Dim correction() As Double, anchor() As Double, trial() As Double, verified() As Double, actual() As Double
    Dim width As Double, distance As Double, lower As Double, upper As Double, part As Double
    Dim i As Long, attempt As Long, candidate As Double, solved As Double, remaining As Double, estimate As Double
    Dim point As Long, side As Long, kind As ECoupledPhysicalLimitKind, utilization As Double
    Dim admissible As Boolean, advance As Double, extent As Double, tolerance As Double
    tolerance = mPolicy.MaterialTolerance(factor, factor)
    If mBudget.IsExpired Or mRemainder >= tolerance Then Exit Function
    If Not mSolver.TryControlledTrialDirection(correction) Then Exit Function
    mSolver.CopyAccepted anchor
    width = mSolver.SpatialFieldDistance(anchor, field)
    If width <= 0# Then Exit Function
    part = 1#: upper = 1#: trial = field
    ' Дробим одну поправку до допустимого поля. Затем уточняем границу допустимости,
    ' поскольку при смене активной ветви чувствительность нагрузки может меняться скачком.
    For attempt = 1 To 2 * MAX_STEP_CUTS
        If mBudget.IsExpired Then Exit Function
        candidate = factor + part * correction(UBound(correction))
        admissible = False
        If candidate <= 0# Or candidate > mMaximum Or Abs(candidate - factor) >= tolerance Then GoTo NextFraction
        If mDesignIndex = 0 And factor < 1# And candidate >= 1# Then GoTo NextFraction
        For i = 1 To UBound(field): trial(i) = field(i) + part * correction(i): Next i
        If mSolver.SpatialFieldDistance(field, trial) > width Then GoTo NextFraction
        ' Проекция изменения от исходного кандидата может быть отрицательной. Проверяем весь ход от принятого поля.
        mSolver.SpatialIncrementAdvances anchor, field, trial, advance, extent
        If extent <= 0# Then GoTo NextFraction
        distance = mSolver.SpatialFieldDistance(anchor, trial)
        If distance <= 0# Or distance > 2# * width Or advance + extent < 0.5 * distance Then GoTo NextFraction
        mSolver.DiscardStep
        mMaterialCorrections = mMaterialCorrections + 1
        If Not mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, candidate, solved, trial, width, _
                mAbsolute, mRelative, 0, checkSeed:=True, constraint:=material, refinedControl:=True) Then GoTo NextFraction
        If solved <> candidate Then GoTo NextFraction
        mSolver.CopyTrial verified, actual
        For i = 1 To UBound(field)
            If verified(i) <> trial(i) Then GoTo NextFraction
        Next i
        If mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then GoTo NextFraction
        utilization = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
        If utilization > 1# Or Not mPolicy.IsMaterialStrainLocalized(utilization) Then GoTo NextFraction
        If kind <> material.Kind Or point <> material.Point Or side <> material.Side Then GoTo NextFraction
        If Not TryMaterialRemainder(material, verified, candidate, priorFactor, remaining) Then GoTo NextFraction
        admissible = True
        If Not EstimateMaterialUncertainty(material, estimate) Then GoTo NextFraction
        If estimate + remaining > mPolicy.MaterialTolerance(candidate, candidate) Then GoTo NextFraction
        mInitialMaterialError = mUncertainty + mRemainder
        mCorrectionResidual = mAbsolute * mSolver.CandidateEquilibriumUse(mAbsolute, 0#)
        mUncertainty = estimate: mRemainder = remaining: mMaterialCorrected = True
        field = verified: mActual = actual: factor = candidate: TryRefineMaterialEvent = True
        Exit Function
NextFraction:
        If admissible Then
            If part = 1# Then Exit Function
            lower = part
        Else
            upper = part
        End If
        part = (lower + upper) * 0.5
    Next attempt
End Function

' Перед фиксацией быстро растущей деформации пробуем достичь цели на том же приращении.
' Предыдущее пробное равновесие остаётся резервом, принятую историю меняет только AdvanceField.
Private Function TryExtendMaterialStep(ByRef anchor() As Double, ByRef field() As Double, ByVal prior As Double, _
        ByRef found As Double, ByVal point As Long, ByVal side As Long, ByVal kind As ECoupledPhysicalLimitKind, _
        ByRef phase() As Double, ByVal coordinate As Double, ByRef active As CCoupledFieldMaterialControl) As Boolean
    Dim material As CCoupledFieldMaterialControl, before As Double, current As Double, aim As Double
    Dim seed() As Double, candidate() As Double, actual() As Double, load(1 To 6) As Double
    Dim length As Double, trialRatio As Double, predicted As Double, i As Long, pass As Long, revision As Long
    If mBudget.IsExpired Then Exit Function
    Set material = mSolver.CreateFieldMaterialControl(point, side, kind, field)
    If material Is Nothing Then Exit Function
    before = material.ValueAt(anchor) / material.LimitValue: current = material.ValueAt(field) / material.LimitValue
    aim = 1# - 0.5 * mPolicy.MaterialStrainRelativeTolerance
    If current <= before Or current >= aim Then Exit Function
    length = mSolver.SpatialFieldDistance(anchor, field)
    If length <= 0# Then Exit Function
    ' Уточняем только прогноз по материальной функции. Шаг за пробное поле ограничен половиной его длины.
    trialRatio = (aim - before) / (current - before): seed = field
    For pass = 1 To MAX_STEP_CUTS
        If trialRatio <= 1# Or trialRatio > 1.5 Then Exit Function
        For i = 1 To UBound(field): seed(i) = anchor(i) + trialRatio * (field(i) - anchor(i)): Next i
        predicted = material.ValueAt(seed) / material.LimitValue
        If Abs(predicted - aim) * material.LimitValue < 0.000000000001 Then Exit For
        If predicted <= current Or pass = MAX_STEP_CUTS Then Exit Function
        trialRatio = 1# + (trialRatio - 1#) * ((aim - current) / (predicted - current))
    Next pass
    Dim guess As Double, solved As Double, demand As Double, estimate As Double, remaining As Double, tolerance As Double
    Dim moves() As Double, trial() As Double, revised As Double, damping As Long, reduction As Long, part As Double
    guess = prior + trialRatio * (found - prior)
    If guess > mMaximum Or mBudget.IsExpired Then Exit Function
    revision = mSolver.AcceptedRevision: mExtensionAttempts = mExtensionAttempts + 1
    demand = 1#
    For pass = 1 To 2
        material.SetTarget aim * material.LimitValue
        mSolver.DiscardStep
        If Not mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, solved, seed, _
                length, demand * mAbsolute, demand * mRelative, mIterations, constraint:=material, refinedControl:=True, _
                acceptedFieldRadius:=length, acceptedLambda:=prior, rectangularFieldCorrection:=True, _
                maximumFieldCalls:=2 * mIterations) Then GoTo Restore
        mSolver.CopyTrial candidate, actual
        If Not MeasureMaterialStep(material, phase, coordinate, anchor, field, length, prior, found, _
                candidate, solved, estimate, remaining) Then GoTo Restore
        tolerance = mPolicy.MaterialTolerance(solved, solved)
        If estimate + remaining <= tolerance Then GoTo Verified
        If remaining >= tolerance Or estimate <= 0# Then GoTo Restore
        ' Уменьшаем невязку только на пробе, где не выполнена оценка ошибки нагрузки.
        demand = GeomMin(0.5, (tolerance - remaining) / estimate)
        seed = candidate: guess = solved
    Next pass
    ' На плохо обусловленной касательной точная поправка Ньютона может увести далеко от текущего поля.
    If Not mSolver.TryDampedFieldDirections(moves, MAX_STEP_CUTS) Then GoTo Restore
    trial = candidate
    For reduction = 0 To 2
        part = 1# / (2# ^ reduction)
        For damping = 1 To MAX_STEP_CUTS
            If mBudget.IsExpired Then GoTo Restore
            revised = solved + part * moves(UBound(moves, 1), damping)
            For i = 1 To UBound(trial): trial(i) = candidate(i) + part * moves(i, damping): Next i
            If mSolver.SpatialFieldDistance(candidate, trial) <= length Then
                If MeasureMaterialStep(material, phase, coordinate, anchor, field, length, prior, found, _
                        trial, revised, estimate, remaining) Then
                    If estimate + remaining <= mPolicy.MaterialTolerance(revised, revised) Then
                        solved = revised: mDampedExtensions = mDampedExtensions + 1
                        GoTo Verified
                    End If
                End If
            End If
        Next damping
    Next reduction
Restore:
    If revision <> mSolver.AcceptedRevision Then InvalidInput "Изменена история при прогнозе деформации."
    mSolver.DiscardStep
    If mBudget.IsExpired Then Exit Function
    For i = 1 To 6: load(i) = mOffset(i) + found * mDirection(i): Next i
    If Not mSolver.TryCheckForceField(load, field, mAbsolute, mRelative) Then InvalidInput "Не восстановлено исходное равновесие после прогноза."
    Exit Function
Verified:
    If revision <> mSolver.AcceptedRevision Then InvalidInput "Изменена история при проверке деформации."
    mSolver.CopyTrial field, mActual
    mUncertainty = estimate: mRemainder = remaining: found = solved: Set active = material
    mExtensionAccepted = mExtensionAccepted + 1
    TryExtendMaterialStep = True
End Function

' На каждой пробе проверяет исходные уравнения, фактическое определяющее ограничение и его чувствительность.
Private Function MeasureMaterialStep(ByVal material As CCoupledFieldMaterialControl, ByRef phase() As Double, _
        ByVal coordinate As Double, ByRef anchor() As Double, ByRef field() As Double, ByVal length As Double, _
        ByVal prior As Double, ByVal lower As Double, ByRef trial() As Double, ByVal factor As Double, _
        ByRef estimate As Double, ByRef remaining As Double, Optional ByVal resolutionThreshold As Double = -1#, _
        Optional ByRef resolutionLower As Double = -1#, Optional ByVal projectedTarget As Double = -1#) As Boolean
    If mBudget.IsExpired Or factor < lower Or factor > mMaximum Then Exit Function
    Dim value As Double, travel As Double, advance As Double, extent As Double, checked As Double
    Dim site As Long, station As Long, kind As ECoupledPhysicalLimitKind, use As Double
    travel = mSolver.SpatialFieldDistance(anchor, trial)
    If travel <= 0# Or travel > 2# * length Then Exit Function
    mSolver.SpatialIncrementAdvances anchor, field, trial, advance, extent
    If extent <= 0# Or advance + extent < 0.5 * travel Then Exit Function
    value = material.ValueAt(trial)
    If value <= 0# Or value > material.LimitValue Then Exit Function
    If Not mPolicy.IsMaterialStrainLocalized(value / material.LimitValue) Then Exit Function
    material.SetTarget value
    mSolver.DiscardStep
    If Not mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, factor, checked, trial, length, _
            mAbsolute, mRelative, 0, checkSeed:=True, constraint:=material, refinedControl:=True) Then Exit Function
    If checked <> factor Or mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then Exit Function
    use = mSolver.GoverningMaterialUse(False, site, kind, criticalStation:=station)
    If site <> material.Point Or station <> material.Side Or kind <> material.Kind Or use > 1# Then Exit Function
    If Not TryMaterialRemainder(material, trial, factor, prior, remaining) Then Exit Function
    MeasureMaterialStep = EstimateMaterialUncertainty(material, estimate, _
        resolutionThreshold:=resolutionThreshold, resolutionLower:=resolutionLower, projectedAllowance:=projectedTarget - remaining)
End Function

' Уточняет пробное равновесие в предельной полосе, когда обычная поправка не прошла проверку точности.
' Историю не принимаем. При отказе вызывающий метод восстанавливает исходное поле.
Private Function TryDampedMaterialEvent(ByVal material As CCoupledFieldMaterialControl, ByRef phase() As Double, _
        ByVal coordinate As Double, ByVal prior As Double, ByRef field() As Double, ByRef factor As Double) As Boolean
    Dim anchor() As Double, trial() As Double, moves() As Double, actual() As Double
    Dim length As Double, tolerance As Double, checked As Double, revised As Double, remaining As Double, estimate As Double
    Dim i As Long, direction As Long
    If mBudget.IsExpired Or mDesignIndex = 0 Or factor <= mPeak Or factor <= prior Then Exit Function
    tolerance = mPolicy.MaterialTolerance(factor, factor) ' Общая для всех путей граница изменения λ при уточнении пробного поля.
    If mRemainder >= tolerance Then Exit Function
    mSolver.CopyAccepted anchor
    length = mSolver.SpatialFieldDistance(anchor, field)
    If length <= 0# Then Exit Function
    material.SetTarget material.ValueAt(field) ' Восстанавливаем управляющую строку исходного кандидата после проб Ньютона.
    mSolver.DiscardStep
    If Not mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, factor, checked, field, length, _
            mAbsolute, mRelative, 0, checkSeed:=True, constraint:=material, refinedControl:=True) Then Exit Function
    If checked <> factor Then Exit Function
    If Not mSolver.TryDampedFieldDirections(moves, MAX_STEP_CUTS) Then Exit Function ' Все направления получены от одной касательной.
    trial = field
    For direction = 1 To MAX_STEP_CUTS
        If mBudget.IsExpired Then Exit Function
        revised = factor + moves(UBound(moves, 1), direction)
        If revised <= mPeak Or Abs(revised - factor) >= tolerance Then GoTo NextDirection ' Поправка остаётся на восходящем участке.
        For i = 1 To UBound(field): trial(i) = field(i) + moves(i, direction): Next i
        If mSolver.SpatialFieldDistance(field, trial) > length Then GoTo NextDirection
        mMaterialCorrections = mMaterialCorrections + 1
        ' Оцениваем достигнутую деформацию в той же точке и на той же станции. Линеаризованное
        ' приращение даёт лишь прогноз, поэтому предел и погрешность проверяются на полном отклике.
        If Not MeasureMaterialStep(material, phase, coordinate, anchor, field, length, prior, mPeak, _
                trial, revised, estimate, remaining) Then GoTo NextDirection
        If estimate + remaining > mPolicy.MaterialTolerance(revised, revised) Then GoTo NextDirection
        mInitialMaterialError = mUncertainty + mRemainder ' Сохраняем исходную оценку для сравнения с уточнённым равновесием.
        mCorrectionResidual = mAbsolute * mSolver.CandidateEquilibriumUse(mAbsolute, 0#)
        mUncertainty = estimate: mRemainder = remaining: mMaterialCorrected = True
        mSolver.CopyTrial field, actual
        mActual = actual: factor = revised
        TryDampedMaterialEvent = True
        Exit Function
NextDirection:
    Next direction
End Function

' Проверяет фактическое определяющее ограничение, даже когда шаг управлялся другой координатой.
Private Function TryCandidateMaterialEvent(ByRef field() As Double, ByRef factor As Double, ByRef phase() As Double, _
        ByVal coordinate As Double, ByVal h As Double, ByVal priorFactor As Double, _
        ByVal point As Long, ByVal side As Long, ByVal kind As ECoupledPhysicalLimitKind, _
        ByRef material As CCoupledFieldMaterialControl) As Boolean
    Dim revision As Long, seed As Variant, value As Double, checkedFactor As Double, checked() As Double, actual() As Double, i As Long
    revision = mSolver.AcceptedRevision: seed = field
    Set material = mSolver.CreateFieldMaterialControl(point, side, kind, seed)
    If material Is Nothing Then Exit Function
    value = material.ValueAt(field)
    If value <= 0# Or value > material.LimitValue Then Exit Function
    If Not mPolicy.IsMaterialStrainLocalized(value / material.LimitValue) Then Exit Function
    Dim remainder As Double
    If Not TryMaterialRemainder(material, field, factor, priorFactor, remainder) Then Exit Function
    material.SetTarget value: mEventChecks = mEventChecks + 1
    If mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, factor, checkedFactor, field, h, _
            mAbsolute, mRelative, mIterations, checkSeed:=True, constraint:=material, refinedControl:=True) Then
        If checkedFactor = factor And mSolver.GoverningMaterialUse(False) <= 1# Then
            mSolver.CopyTrial checked, actual
            Dim identical As Boolean: identical = True
            For i = 1 To UBound(field): identical = identical And (checked(i) = field(i)): Next i
            If identical Then
                If EstimateMaterialUncertainty(material, mUncertainty) Then
                    mRemainder = remainder
                    TryCandidateMaterialEvent = (mUncertainty + mRemainder <= mPolicy.MaterialTolerance(factor, factor))
                    If Not TryCandidateMaterialEvent Then
                        TryCandidateMaterialEvent = TryRefineMaterialEvent(material, phase, coordinate, priorFactor, field, factor)
                        If Not TryCandidateMaterialEvent Then
                            TryCandidateMaterialEvent = TryDampedMaterialEvent(material, phase, coordinate, priorFactor, field, factor)
                        End If
                    End If
                End If
            End If
        End If
    End If
    If revision <> mSolver.AcceptedRevision Then Err.Raise 5, "CCoupledFieldContinuation", "Проверка материального события изменила принятую историю."
    If TryCandidateMaterialEvent Then
        mEventAccepted = mEventAccepted + 1
        Exit Function
    End If
    mSolver.DiscardStep
    If mBudget.IsExpired Then Exit Function
    Dim load(1 To 6) As Double
    For i = 1 To 6: load(i) = mOffset(i) + factor * mDirection(i): Next i
    If Not mSolver.TryCheckForceField(load, field, mAbsolute, mRelative) Then _
        Err.Raise 5, "CCoupledFieldContinuation", "Не восстановлено исходное равновесие после проверки материального события."
End Function

' Прогноз по последней секущей проверяет приближение к активному ограничению перед дальнейшим делением шага.
Private Function ForecastReachesMaterial(ByRef previous() As Double, ByRef anchor() As Double, _
        ByVal forecastScale As Double, ByVal bandFloor As Double) As Boolean
    If mBudget.IsExpired Then Exit Function
    Dim material As CCoupledFieldMaterialControl, trial() As Double, value As Double, i As Long
    Set material = mSolver.CreateGoverningFieldControl()
    If material Is Nothing Then Exit Function
    trial = anchor
    For i = 1 To UBound(anchor)
        trial(i) = anchor(i) + forecastScale * (anchor(i) - previous(i))
    Next i
    If material.TryValueAt(trial, value) Then ForecastReachesMaterial = (value >= bandFloor * material.LimitValue)
End Function

' Проверяет локальное продолжение по совместной касательной или растягивающей координате ASD.
' Поправка остаётся в окрестности последнего поля и должна продвигаться по принятому направлению.
Private Function TryProjectedOutgoing(ByRef previous() As Double, ByRef anchor() As Double, _
        ByVal last As Double, ByVal factor As Double, ByVal lastLength As Double, _
        ByRef phase() As Double, ByRef coordinate As Double, ByRef h As Double, ByRef found As Double, _
        Optional ByVal tensilePhase As Boolean = False, Optional ByVal initialWidthFactor As Double = 0.5) As Boolean
    If mBudget.IsExpired Then Exit Function
    Dim motion() As Double, plane() As Double, slope As Double
    mSolver.DiscardStep
    If tensilePhase Then
        If Not mSolver.SelectTensilePhase(previous, anchor, last, factor, lastLength, motion, plane, slope) Then Exit Function
    ElseIf Not mSolver.SelectOutgoingTangentControl(mOffset, mDirection, previous, anchor, last, factor, motion, plane, slope) Then
        Exit Function
    End If

    Dim stepWidth As Double, guess As Double, target As Double, trialFactor As Double
    Dim predicted() As Double, field() As Double, actual() As Double, distance As Double, advance As Double, reference As Double
    Dim constraint As CCoupledFieldPhaseControl, i As Long, cut As Long, probeIndex As Long
    Dim firstProbe As Long, trustProbeCalls As Long
    firstProbe = 1
    If tensilePhase Then
        If initialWidthFactor <= 1# Then
            ' После отказов обычных плоскостей короткая проверка широкой фазы предшествует половинной.
            firstProbe = 0
        ElseIf ProjectedTensionTurn(previous, anchor, last, lastLength, slope, lastLength * initialWidthFactor) Then
            firstProbe = 0
        End If
    End If
    For probeIndex = firstProbe To MAX_STEP_CUTS \ 2
        If mBudget.IsExpired Then Exit Function
        cut = probeIndex: trustProbeCalls = 0
        ' После короткой пробы полной ширины проверяем половину. При отказе полная ширина получает весь бюджет.
        If probeIndex = 0 Then cut = 1: trustProbeCalls = TENSION_TRUST_PROBE_CALLS
        If firstProbe = 0 And probeIndex >= 1 And probeIndex <= 2 Then cut = 3 - probeIndex
        stepWidth = lastLength * initialWidthFactor / (2# ^ (cut - 1)): guess = factor + stepWidth * slope
        If guess > 0# And guess <= mMaximum Then
            predicted = anchor: target = 0#
            For i = 1 To UBound(anchor)
                predicted(i) = anchor(i) + stepWidth * motion(i): target = target + plane(i) * predicted(i)
            Next i
            Set constraint = New CCoupledFieldPhaseControl: constraint.Initialize plane, target
            If mSolver.TryGuidedEquilibrium(mOffset, mDirection, plane, target, guess, trialFactor, predicted, stepWidth, _
                    mAbsolute, mRelative, mIterations, constraint:=constraint, refinedControl:=True, _
                    acceptedFieldRadius:=stepWidth, acceptedLambda:=factor, rectangularFieldCorrection:=True, _
                    trustOnlyCalls:=trustProbeCalls) Then
                mSolver.CopyTrial field, actual
                distance = mSolver.SpatialFieldDistance(anchor, field)
                If trialFactor > 0# And trialFactor <= mMaximum And distance <= 2# * stepWidth And mSolver.GoverningMaterialUse(False) <= 1# Then
                    If mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1# Then
                        If mSolver.SpatialIncrementAdvances(previous, anchor, field, advance, reference) Then
                            If advance >= 0.5 * distance Then
                                phase = plane: coordinate = target: h = stepWidth: found = trialFactor
                                TryProjectedOutgoing = True
                                Exit Function
                            End If
                        End If
                    End If
                End If
            End If
            mSolver.DiscardStep
        End If
    Next probeIndex
End Function

' Определяет поворот по двум принятым шагам до прогноза очередной растягивающей фазы.
Private Function ProjectedTensionTurn(ByRef previous() As Double, ByRef anchor() As Double, _
        ByVal last As Double, ByVal lastLength As Double, ByVal slope As Double, ByVal width As Double) As Boolean
    If mFields.Count < mVariableStart + 3 Then Exit Function
    Dim earlier() As Double, advance As Double, reference As Double, earlierLength As Double
    earlier = mFields(mFields.Count - 2)
    If mSolver.SpatialIncrementAdvances(earlier, previous, anchor, advance, reference) Then
        ' При повороте свыше 45 градусов поперечная составляющая приращения больше продольной.
        If 2# * advance * advance < lastLength * lastLength Then ProjectedTensionTurn = True: Exit Function
    End If
    If slope >= 0# Then Exit Function
    Dim fraction As Double, older As Double, earlierSlope As Double, turningDistance As Double
    mTrace.ReadPoint mFields.Count - 2, fraction, older
    If fraction <> 1# Or older <= last Then Exit Function
    earlierLength = mSolver.SpatialFieldDistance(earlier, previous)
    If earlierLength <= 0# Then Exit Function
    earlierSlope = (last - older) / earlierLength
    If slope <= earlierSlope Then Exit Function
    ' Наклоны секущих относятся к серединам приращений. Расстояние до нулевого наклона отсчитывается от опоры.
    turningDistance = -slope * (lastLength + earlierLength) / (2# * (slope - earlierSlope)) - 0.5 * lastLength
    ProjectedTensionTurn = (2# * turningDistance <= width)
End Function

' Локализует пересечённый материал основного или уточняемого шага без принятия недопустимой фазовой пробы.
' Геометрическая фаза задаёт направление; только при пересечении физического предела конечную координату задаёт материал.
Private Function TryLocateMaterialCrossing(ByRef phase() As Double, ByVal coordinate As Double, _
        ByVal h As Double, ByVal priorFactor As Double, ByRef factor As Double) As Boolean
    TryLocateMaterialCrossing = True
    If factor <= 0# Or factor > mMaximum Then Exit Function
    Dim use As Double, point As Long, side As Long, kind As ECoupledPhysicalLimitKind
    use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
    If use <= 1# Then Exit Function
    If mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then Exit Function
    Dim field() As Double, actual() As Double, material As CCoupledFieldMaterialControl, selected As ICoupledFieldConstraint
    mSolver.CopyTrial field, actual
    Set material = mSolver.CreateFieldMaterialControl(point, side, kind, field)
    TryLocateMaterialCrossing = False
    If material Is Nothing Then mSolver.DiscardStep: Exit Function
    material.SetTarget (1# - 0.5 * mPolicy.MaterialStrainRelativeTolerance) * material.LimitValue
    Set selected = material
    Dim guess As Double: guess = factor
    If Not TryCorrection(phase, coordinate, guess, factor, field, h, priorFactor, selected, retryOriginalForecast:=True) Then Exit Function
    If mBudget.IsExpired Then mSolver.DiscardStep: Exit Function
    TryLocateMaterialCrossing = True
End Function

' Делит три интервала вокруг сохранённого максимума, сохраняя направление и конечную плоскость каждой фазы.
Friend Function RefinePeakPrefix(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal peak As Long, ByVal divisions As Long, ByRef refined As Collection, ByRef recorded As CCoupledLoadTrace) As Boolean
    If Not mReady Or mFollowed Then InvalidInput "Для разбиения нужен новый подготовленный регулятор."
    If fields Is Nothing Or trace Is Nothing Then InvalidInput "Не передана история уточняемого пика."
    If fields.Count <> trace.Count Or peak < 3 Or peak >= fields.Count Or divisions < 2 Then _
        InvalidInput "Для разбиения нужны оба плеча максимума и не менее двух частей."
    Dim i As Long, j As Long, k As Long, part As Double, fraction As Double, firstFactor As Double, lastFactor As Double
    Dim left() As Double, right() As Double, motion() As Double, phase() As Double, seed() As Double, field() As Double
    Dim anchor() As Double, actual() As Double, coordinate As Double, span As Double, target As Double, h As Double, found As Double, factor As Double, advance As Double, actualCoordinate As Double
    Dim plane As CCoupledFieldPhaseControl, selected As ICoupledFieldConstraint
    Set refined = New Collection: Set recorded = trace.CopyPrefix(peak - 2)
    For i = 1 To peak - 2: field = fields(i): refined.Add field: Next i
    mSolver.SetWallBudget mBudget
    If mBudget.IsExpired Then Exit Function
    If Not mSolver.ReplayAcceptedFields(refined, refined.Count) Then Exit Function
    mSolver.UseJointSpectralTangent
    recorded.ReadPoint recorded.Count, fraction, factor
    If fraction <> 1# Then Exit Function
    For i = peak - 1 To peak + 1
        left = fields(i - 1): right = fields(i): motion = left
        trace.ReadPoint i - 1, fraction, firstFactor
        If fraction <> 1# Then Exit Function
        trace.ReadPoint i, fraction, lastFactor
        If fraction <> 1# Then Exit Function
        For k = 1 To UBound(motion): motion(k) = right(k) - left(k): Next k
        If Not mSolver.SelectSpatialDirectionControl(left, right, motion, phase, coordinate, span) Then Exit Function
        mSolver.CopyAccepted anchor: actualCoordinate = 0#
        For k = 1 To UBound(phase): actualCoordinate = actualCoordinate + phase(k) * anchor(k): Next k
        If coordinate - (1# - 1# / divisions) * span <= actualCoordinate Then
            If coordinate <= actualCoordinate Then Exit Function ' Конечная плоскость уже позади: положительное продолжение этого интервала не подтверждено.
            left = anchor: firstFactor = factor: span = coordinate - actualCoordinate ' После смены фазы первая цель может остаться позади уточнённого поля; делится оставшийся положительный интервал.
            For k = 1 To UBound(motion): motion(k) = right(k) - left(k): Next k
            mRefinementRebases = mRefinementRebases + 1
        End If
        For j = 1 To divisions
            If mBudget.IsExpired Then Exit Function
            part = j / divisions: seed = left
            For k = 1 To UBound(seed): seed(k) = left(k) + part * motion(k): Next k
            mSolver.CopyAccepted anchor
            h = GeomMax(span / divisions, mSolver.SpatialFieldDistance(anchor, seed))
            target = coordinate - (1# - part) * span
            advance = target
            For k = 1 To UBound(phase): advance = advance - phase(k) * anchor(k): Next k
            If advance <= 0# Then Exit Function
            Set plane = New CCoupledFieldPhaseControl: plane.Initialize phase, target: Set selected = plane
            If Not TryCorrection(phase, target, firstFactor + part * (lastFactor - firstFactor), found, seed, h, factor, selected, retryOriginalForecast:=True) Then Exit Function
            If mBudget.IsExpired Then mSolver.DiscardStep: Exit Function
            If Not TryLocateMaterialCrossing(phase, target, h, factor, found) Then Exit Function
            If found <= 0# Or found > mMaximum Or mSolver.GoverningMaterialUse(False) > 1# Or _
                    mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then mSolver.DiscardStep: Exit Function
            mSolver.CopyTrial field, actual
            advance = 0#
            For k = 1 To UBound(phase): advance = advance + phase(k) * (field(k) - anchor(k)): Next k
            If advance <= 0# Then mSolver.DiscardStep: Exit Function
            Dim materialUse As Double, point As Long, side As Long, kind As ECoupledPhysicalLimitKind
            Dim material As CCoupledFieldMaterialControl
            materialUse = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
            If mPolicy.IsMaterialStrainLocalized(materialUse) Then
                If TryCandidateMaterialEvent(field, found, phase, target, h, factor, point, side, kind, material) Then
                    materialUse = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                    mSolver.CopyTrial field, actual: mActual = actual
                    mEndPhysicalLimit = material.LimitValue ' Контроль связан с принятой ревизией; его предел копируется до AcceptStep.
                    mSolver.AcceptStep: refined.Add field: recorded.Add 1#, found: factor = found
                    StoreAcceptedMaterialEnd found, materialUse, point, side, kind
                    RefinePeakPrefix = True: Exit Function
                End If
            End If
            mSolver.AcceptStep: refined.Add field: recorded.Add 1#, found: factor = found
        Next j
    Next i
    RefinePeakPrefix = True
End Function

' Дополнительная секущая применима при согласии двух масштабов прогноза нагрузки на одном шаге поля.
Private Function SecantPredictionsAgree(ByVal first As Long, ByVal factor As Double, ByVal priorFactor As Double, _
        ByVal lastLength As Double, ByVal span As Double, ByVal stepLength As Double) As Boolean
    If mTrace.Count - first < 2 Or lastLength <= 0# Or span <= 0# Or factor <= 0# Then Exit Function
    Dim fraction As Double, previous As Double, shortChange As Double, longChange As Double
    mTrace.ReadPoint mTrace.Count - 1, fraction, previous
    If fraction <> 1# Then Exit Function
    shortChange = stepLength * (factor - previous) / lastLength ' Короткая секущая последнего принятого шага.
    longChange = stepLength * (factor - priorFactor) / span ' Проекция по окну приращений той же тензорной метрики.
    If factor + longChange <= 0# Or factor + longChange > mMaximum Then Exit Function
    SecantPredictionsAgree = (Abs(shortChange - longChange) <= mPolicy.PeakTolerance(factor))
End Function

' Распознаёт резкий разворот по тензорной длине и проекции, сохраняя обычные повороты нагрузки.
Private Function IsCompressionAdvanceTurn(ByRef field() As Double, ByVal moved As Double, ByVal requested As Double) As Boolean
    If Not mSolver.HasPrincipalBoundaries Then Exit Function
    Dim previous() As Double, anchor() As Double, last As Double, forward As Double
    If moved <= 0# Or requested <= 0# Or moved <= STEP_GROWTH * requested Then Exit Function
    If mFields.Count <= mVariableStart Or mDesignIndex <= 0 Then Exit Function
    previous = mFields(mFields.Count - 1): anchor = mFields(mFields.Count)
    If Not mSolver.SpatialIncrementAdvances(previous, anchor, field, forward, last) Then Exit Function
    IsCompressionAdvanceTurn = (forward < 0.5 * moved And moved > last)
End Function

' Продолжает фазовый шаг с ростом сжатия. Приёмку ограничивают полное равновесие, направление и пределы материалов.
' Перед сменой фазы проверяет только номинальную ширину шага.
Private Function TryAdvanceCompression(ByRef factor As Double, Optional ByVal recheckTurn As Boolean = False, _
        Optional ByRef backboneAvailable As Boolean = False, Optional ByVal backboneOnly As Boolean = False) As Boolean
    Dim previous() As Double, anchor() As Double, trial() As Double, prior As Double, fraction As Double
    Dim last As Double, moved As Double, advance As Double, width As Double, nextFactor As Double
    Dim attempted As Long, ok As Boolean, use As Double, station As Long
    Dim point As Long, kind As ECoupledPhysicalLimitKind, revision As Long, done As Boolean
    Dim phase() As Double, target As Double, distance As Double, material As CCoupledFieldMaterialControl, motion() As Double
    Dim i As Long, checked() As Double, size As Double, seed As Variant
    If mFields.Count < 2 Or mDesignIndex = 0 Then Exit Function
    mTrace.ReadPoint mFields.Count - 1, fraction, prior
    If fraction <> 1# Then Exit Function
    anchor = mFields(mFields.Count): previous = mFields(mFields.Count - 1)
    revision = mSolver.AcceptedRevision
    Dim first As Long, lastAttempt As Long, guard As Boolean, candidate As Long, earlyGuard As Boolean
    Dim anchorUse As Double, directMaterialThreshold As Double
    first = 1
    If mCompressionSignPlanes Then first = 4
    earlyGuard = (mCompressionAdvanceActive And Not mCompressionSignPlanes And factor < prior)
    lastAttempt = 6
    If backboneOnly Then first = 4: earlyGuard = False
    If recheckTurn Then
        lastAttempt = first
        anchorUse = mSolver.GoverningMaterialUse(True)
        directMaterialThreshold = GeomMax(0#, 1# - 5# * mPolicy.MaterialStrainRelativeTolerance)
    End If
    For attempted = first To lastAttempt
        If mBudget.IsExpired Then Exit Function
        candidate = attempted
        ' При спаде пробуем поправку со сменой знаков на номинальной ширине до перебора ширин.
        If earlyGuard Then candidate = Choose(attempted, 1, 4, 2, 3, 5, 6)
        guard = (candidate > 3)
        If guard Then
            width = Choose(candidate - 3, 1#, 0.5, 2#)
        ElseIf mCompressionAdvanceActive Then
            width = Choose(candidate, 1#, 0.5, 2#)
        Else
            width = Choose(candidate, 2#, 1#, 0.5)
        End If
        nextFactor = 0#: use = 0#: advance = 0#: moved = 0#: done = False
        mSolver.DiscardStep
        ok = mSolver.TryCompressionAdvanceTrial(mOffset, mDirection, previous, factor, prior, width, mAbsolute, mRelative, _
            trial, nextFactor, guard, backboneOnly, backboneAvailable)
        If ok Then
            moved = mSolver.SpatialFieldDistance(anchor, trial)
            use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=station)
            ok = mSolver.SpatialIncrementAdvances(previous, anchor, trial, advance, last)
            size = last * width
            ok = (ok And moved <= 2# * size And advance >= 0.5 * GeomMax(moved, size) And nextFactor > 0# And nextFactor <= mMaximum)
            If ok And mPolicy.IsMaterialStrainLocalized(use) Then
                ok = False
                seed = trial
                Set material = mSolver.CreateFieldMaterialControl(point, station, kind, seed)
                motion = trial
                For i = 1 To UBound(anchor): motion(i) = trial(i) - anchor(i): Next i
                If Not material Is Nothing And mSolver.SelectSpatialDirectionControl(anchor, trial, motion, phase, target, distance) Then
                    If MeasureMaterialStep(material, phase, target, anchor, trial, size, factor, 0#, trial, nextFactor, mUncertainty, mRemainder) Then
                        done = (mUncertainty + mRemainder <= mPolicy.MaterialTolerance(nextFactor, nextFactor))
                        If Not done Then done = TryRefineMaterialAdjoint(material, phase, target, anchor, previous, factor, last, width, trial, nextFactor)
                        If done Then
                            moved = mSolver.SpatialFieldDistance(anchor, trial)
                            use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=station)
                            done = mSolver.SpatialIncrementAdvances(previous, anchor, trial, advance, last)
                            done = (done And moved <= 2# * size And advance >= 0.5 * GeomMax(moved, size) And nextFactor > 0# And nextFactor <= mMaximum)
                            If done Then ok = True: mEndPhysicalLimit = material.LimitValue
                        End If
                    End If
                End If
            End If
        End If
        If revision <> mSolver.AcceptedRevision Then InvalidInput "Изменена принятая история в пробе."
        If recheckTurn And ok And Not done Then
            ' Вблизи материального ограничения сохраняем допустимое приближение к нему на нисходящей ветви.
            ok = (factor - nextFactor > mPolicy.PeakTolerance(factor)) Or _
                 (nextFactor < factor And anchorUse >= directMaterialThreshold And use > anchorUse)
        End If
        If ok And Not mBudget.IsExpired Then
            mSolver.CopyTrial checked, mActual
            For i = 1 To UBound(trial)
                If checked(i) <> trial(i) Then InvalidInput "Изменено проверенное поле."
            Next i
            CacheTrialPrefix mFields.Count + 1, (nextFactor > mPeak)
            mSolver.AcceptStep: mFields.Add checked: mTrace.Add 1#, nextFactor: mAccepted = mAccepted + 1
            If nextFactor > mPeak Then mPeak = nextFactor: mPeakIndex = mFields.Count: mPeakActual = mActual
            factor = nextFactor
            If done Then StoreAcceptedMaterialEnd factor, use, point, station, kind
            mContinueTensionPhase = False: mPreviousPhaseWidth = 0#: mPhaseStepOnBranch = False
            mCompressionAdvances = mCompressionAdvances + 1
            mCompressionSignPlanes = guard: mCompressionAdvanceActive = True: TryAdvanceCompression = True
            Exit Function
        End If
        mSolver.DiscardStep
    Next attempted
End Function

' Уточняет пробное конечное равновесие по чувствительным к нагрузке невязкам на неизменной предыстории.
Private Function TryRefineMaterialAdjoint(ByVal material As CCoupledFieldMaterialControl, ByRef phase() As Double, _
        ByVal coordinate As Double, ByRef anchor() As Double, ByRef older() As Double, ByVal prior As Double, _
        ByVal stepLength As Double, ByVal relativeWidth As Double, ByRef field() As Double, ByRef factor As Double, _
        Optional ByVal shortDistantSearch As Boolean = False) As Boolean
    Dim weighted() As Double, planes() As Double, bounds() As Double, widths() As Double, motion() As Double
    Dim trial() As Double, best() As Double, radius As Double, initial As Double, changed As Boolean
    Dim forecast As Double, current As Double, aim As Double, initialError As Double, strainTolerance As Double
    Dim reduction As Long, i As Long, attempt As Long, estimate As Double, requested As Double
    Dim remaining As Double, part As Double, advanced As Double, last As Double, distance As Double, value As Double
    Dim normals() As Double, margins() As Double, speeds() As Double, signCount As Long
    Dim proposed As Boolean
    If mBudget.IsExpired Or mRemainder >= mPolicy.MaterialTolerance(factor, factor) Then Exit Function
    aim = material.ValueAt(field): best = field: current = factor
    Dim referenceUse As Double, targetUse As Double, remainderSlope As Double, objective As Double
    targetUse = aim / material.LimitValue: referenceUse = material.ValueAt(anchor) / material.LimitValue
    If targetUse <= referenceUse Or targetUse > 1# Then Exit Function
    remainderSlope = (1# - targetUse) / (targetUse - referenceUse)
    requested = stepLength * relativeWidth ' Размер пробы и масштаб координат поля различаются при изменении шага.
    initial = mUncertainty + mRemainder: initialError = initial: radius = 0.02 * relativeWidth
    changed = True
    Dim maximumAttempts As Long
    maximumAttempts = 20
    ' Промежуточной цели достаточно короткой поправки. У самой границы относимся к ней как к конечной.
    If shortDistantSearch And (1# - targetUse > mPolicy.MaterialStrainRelativeTolerance ^ 2) Then maximumAttempts = 6
    For attempt = 1 To maximumAttempts
        If mBudget.IsExpired Or radius < 0.00000001 * relativeWidth Then Exit Function
        If changed Then
            If Not mSolver.TryPrepareMaterialAdjoint(stepLength, mAbsolute, mRelative, weighted, planes, bounds, widths, strainTolerance, _
                    current, prior, remainderSlope, objective) Then Exit Function
            If Not mSolver.TryPrepareAdjointPrincipalPlanes(stepLength, normals, margins, speeds, signCount) Then Exit Function
        End If
        changed = False
        proposed = mSolver.TryMaterialAdjointDirection(weighted, planes, bounds, widths, stepLength, radius, motion, normals, margins, speeds, signCount, objective)
        If proposed Then
            trial = best
            For reduction = 0 To 3
                If mBudget.IsExpired Then Exit Function
                part = 1# / (2# ^ reduction): forecast = current + part * motion(UBound(motion))
                If forecast <= 0# Or forecast > mMaximum Then GoTo Shorter
                For i = 1 To UBound(field): trial(i) = best(i) + part * motion(i): Next i
                If Not material.TryValueAt(trial, value) Then GoTo Shorter
                If Abs(value - aim) > strainTolerance Then GoTo Shorter
                If Not mSolver.SpatialIncrementAdvances(older, anchor, trial, advanced, last) Then GoTo Shorter
                distance = mSolver.SpatialFieldDistance(anchor, trial)
                If distance > 2# * requested Or advanced < 0.5 * GeomMax(distance, requested) Then GoTo Shorter
                If Not MeasureMaterialStep(material, phase, coordinate, anchor, field, requested, prior, 0#, _
                        trial, forecast, estimate, remaining) Then GoTo Shorter
                If estimate + remaining >= initial Then GoTo Shorter
                best = trial: current = forecast: initial = estimate + remaining: changed = True
                Exit For
Shorter:
            Next reduction
        End If
        If changed Then
            If initial <= mPolicy.MaterialTolerance(current, current) And Not mBudget.IsExpired Then
                field = best: factor = current: mUncertainty = estimate: mRemainder = remaining
                mInitialMaterialError = initialError: mMaterialCorrected = True
                mCorrectionResidual = mAbsolute * mSolver.CandidateEquilibriumUse(mAbsolute, 0#)
                TryRefineMaterialAdjoint = True
                Exit Function
            End If
            radius = radius * 1.35
        Else
            radius = radius * 0.45
        End If
    Next attempt
End Function

' Передаёт те же силовые допуски, которыми принимались поля основной траектории.
Friend Sub ReadEquilibriumTolerances(ByRef absolute As Double, ByRef relative As Double)
    absolute = mAbsolute: relative = mRelative
End Sub

' Указывает, что текущая фаза ветви использует ограниченное продвижение по сжатию.
Friend Property Get UsesCompressionAdvance() As Boolean
    UsesCompressionAdvance = mCompressionAdvanceActive
End Property

' По двум секущим снижения оценивает расстояние до разворота в тензорной метрике.
' В окрестности последнего шага берёт половинную ширину для уточнения поворота.
Private Function PostTurnPhaseWidth(ByVal factor As Double) As Double
    If mFields.Count < 3 Or factor <= 1# Then Exit Function
    Dim last() As Double, previous() As Double, earlier() As Double, recent As Double, preceding As Double
    Dim previousFactor As Double, earlierFactor As Double, fraction As Double, slope As Double, priorSlope As Double, distance As Double
    mTrace.ReadPoint mFields.Count - 1, fraction, previousFactor
    If fraction <> 1# Or previousFactor <= factor Then Exit Function
    mTrace.ReadPoint mFields.Count - 2, fraction, earlierFactor
    If fraction <> 1# Or earlierFactor <= previousFactor Then Exit Function
    last = mFields(mFields.Count): previous = mFields(mFields.Count - 1): earlier = mFields(mFields.Count - 2)
    recent = mSolver.SpatialFieldDistance(previous, last): preceding = mSolver.SpatialFieldDistance(earlier, previous)
    If recent <= 0# Or preceding <= 0# Then Exit Function
    slope = (previousFactor - factor) / recent: priorSlope = (earlierFactor - previousFactor) / preceding
    If priorSlope <= slope Then Exit Function
    distance = 0.5 * (recent + preceding) * slope / (priorSlope - slope)
    If distance <= recent Then PostTurnPhaseWidth = 0.5 * recent
End Function

' Продолжает после исчерпания шага по сжатию. Два корректора используют общую фазу и те же уравнения.
' После разворота сохраняет исходную ширину фазы и исключает линейные неизвестные в поправке.
Private Function TryAdvanceAfterCompression(ByRef factor As Double, Optional ByVal fixedWidth As Double = 0#) As Boolean
    Dim previous() As Double, anchor() As Double, motion() As Double, phase() As Double, forecast() As Double
    Dim field() As Double, actual() As Double, origin As Double, spacing As Double, width As Double, coordinate As Double
    Dim prior As Double, fraction As Double, share As Double, guess As Double, current As Double, moved As Double, advance As Double
    Dim point As Long, side As Long, kind As ECoupledPhysicalLimitKind, use As Double, previousUse As Double
    Dim i As Long, cut As Long, mode As Long, accepted As Boolean, done As Boolean, revision As Long
    Dim original() As Double, originalFactor As Double
    previous = mFields(mFields.Count - 1): anchor = mFields(mFields.Count): motion = anchor
    For i = 1 To UBound(anchor): motion(i) = anchor(i) - previous(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, motion, phase, origin, spacing) Then Exit Function
    mTrace.ReadPoint mFields.Count - 1, fraction, prior
    If fraction <> 1# Then Exit Function
    previousUse = mSolver.GoverningMaterialUse(True)
    revision = mSolver.AcceptedRevision
    Dim phaseSweep As Long, sweeps As Long, phaseIterations As Long, modes As Long, balanceLinear As Boolean
    balanceLinear = (fixedWidth > 0#)
    sweeps = 2: modes = 2
    If mPolicy.IsMaterialStrainLocalized(previousUse) Then sweeps = 1 ' Около материала сохраняем исходный порядок поправок.
    If balanceLinear Then sweeps = 1: modes = 1
    For phaseSweep = 1 To sweeps
        For cut = 0 To 3
            share = 0.5 ^ cut
            If balanceLinear Then
                width = fixedWidth * share: share = width / spacing
            Else
                width = spacing * share
            End If
            coordinate = origin + width
            forecast = anchor
            For i = 1 To UBound(anchor): forecast(i) = anchor(i) + share * motion(i): Next i
            guess = GeomMax(factor * 0.1, factor + share * (factor - prior))
            For mode = 1 To modes
                If phaseSweep = 2 And mode = 2 Then Exit For ' На этой плоскости метрическая поправка уже проверена.
                phaseIterations = 12
                If balanceLinear Then phaseIterations = 18
                If sweeps = 2 And phaseSweep = 1 And mode = 1 Then phaseIterations = 0 ' Нулевая квота оставляет шесть начальных проходов.
                If mBudget.IsExpired Then Exit Function
                field = forecast: current = 0#: moved = 0#: advance = 0#: use = 0#: done = False
                mSolver.DiscardStep
                accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, width, _
                    mAbsolute, mRelative, phaseIterations, fullSectionCorrection:=True, useStrainMetric:=(mode = 2 Or balanceLinear), _
                    scaledTrustRegion:=(mode = 1 And Not balanceLinear), balanceLinearPhase:=balanceLinear)
                If accepted Then
                    mSolver.CopyTrial field, actual
                    moved = mSolver.SpatialFieldDistance(anchor, field)
                    For i = 1 To UBound(phase): advance = advance + phase(i) * (field(i) - anchor(i)): Next i
                    use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                    accepted = (current > 0# And current <= mMaximum And moved > 0# And moved <= 2# * width And _
                        advance >= 0.5 * GeomMax(moved, width) And use <= 1# And mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1#)
                    If accepted And mPolicy.IsMaterialStrainLocalized(use) Then
                        original = field: originalFactor = current
                        done = TryConfirmPhaseMaterial(previous, anchor, phase, coordinate, width, spacing, factor, _
                            field, current)
                        If Not done Then
                            ' Продолжение сохраняет исходное допустимое равновесие, пока материальная точность не подтверждена.
                            field = original: current = originalFactor
                            mSolver.DiscardStep
                            accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, originalFactor, current, _
                                field, width, mAbsolute, mRelative, 0, checkSeed:=True, refinedControl:=True)
                            accepted = (accepted And current = originalFactor)
                        End If
                        If accepted Then use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                    End If
                End If
                If mSolver.AcceptedRevision <> revision Then InvalidInput "Фазовая проба изменила принятую историю."
                If accepted And Not mBudget.IsExpired Then
                    mSolver.CopyTrial field, actual
                    CacheTrialPrefix mFields.Count + 1, (current > mPeak)
                    mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, current: mAccepted = mAccepted + 1
                    If current > mPeak Then mPeak = current: mPeakIndex = mFields.Count: mPeakActual = actual
                    If done Then StoreAcceptedMaterialEnd current, use, point, side, kind
                    factor = current: TryAdvanceAfterCompression = True
                    Exit Function
                End If
                mSolver.DiscardStep
            Next mode
        Next cut
    Next phaseSweep
End Function

' Уточняет только конечное событие на текущей истории и проверяет допустимость полученного равновесия.
Private Function TryConfirmPhaseMaterial(ByRef previous() As Double, ByRef anchor() As Double, ByRef phase() As Double, _
        ByVal coordinate As Double, ByVal width As Double, ByVal spacing As Double, ByVal prior As Double, _
        ByRef field() As Double, ByRef factor As Double) As Boolean
    Dim point As Long, side As Long, kind As ECoupledPhysicalLimitKind, use As Double, seed As Variant
    Dim material As CCoupledFieldMaterialControl, moved As Double, advance As Double, i As Long
    Dim estimate As Double, remainder As Double, resolutionThreshold As Double, resolutionLower As Double, tolerance As Double
    use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
    seed = field: Set material = mSolver.CreateFieldMaterialControl(point, side, kind, seed)
    If material Is Nothing Then Exit Function
    tolerance = mPolicy.MaterialTolerance(factor, factor)
    resolutionThreshold = -1#
    If mUseSteelResolutionFloor And kind = cplSteel Then resolutionThreshold = tolerance
    Dim projectedTarget As Double: projectedTarget = -1#
    If kind = cplConcreteCompression Then projectedTarget = tolerance ' Остаток до предельной деформации исключается из этого бюджета.
    If Not MeasureMaterialStep(material, phase, coordinate, anchor, field, width, prior, 0#, _
        field, factor, estimate, remainder, resolutionThreshold, resolutionLower, projectedTarget) Then Exit Function
    mUncertainty = estimate: mRemainder = remainder
    ' У бетонного окончания сначала проверяем уже найденное поле по более строгому допуску равновесия.
    ' Запас до предельной деформации и заданный допуск нагрузки остаются прежними.
    If kind = cplConcreteCompression And mUncertainty + mRemainder > tolerance And Not mBudget.IsExpired Then
        Dim tightened As Double
        If mSolver.TryTightenMaterialTrialBound(mAbsolute, mUncertainty, tolerance - mRemainder, tightened) Then _
            mUncertainty = tightened
    End If
    If mUncertainty + mRemainder > tolerance Then
        If resolutionLower > tolerance Then
            ' Эта касательная превышает допуск даже без невязки. Вызывающий метод сохраняет допустимое поле и продолжает ветвь.
            mSteelResolutionSkips = mSteelResolutionSkips + 1
            mLastSteelResolutionRatio = resolutionLower / factor
            Exit Function
        End If
        If Not TryRefineMaterialAdjoint(material, phase, coordinate, anchor, previous, _
            prior, spacing, width / spacing, field, factor, shortDistantSearch:=True) Then Exit Function
    End If
    moved = mSolver.SpatialFieldDistance(anchor, field)
    For i = 1 To UBound(phase): advance = advance + phase(i) * (field(i) - anchor(i)): Next i
    use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
    If factor <= 0# Or factor > mMaximum Or moved <= 0# Or moved > 2# * width Or _
        advance < 0.5 * GeomMax(moved, width) Or use > 1# Then Exit Function
    If mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then Exit Function
    mEndPhysicalLimit = material.LimitValue
    TryConfirmPhaseMaterial = True
End Function

' Возвращает число пропущенных уточнений и долю lambda для последней подтверждённой нижней границы.
Friend Function ReadSteelResolutionSkips(ByRef lastRatio As Double) As Long
    lastRatio = mLastSteelResolutionRatio
    ReadSteelResolutionSkips = mSteelResolutionSkips
End Function

' Сравнивает принятый и пробный шаги в общей тензорной метрике. Порог угла равен 60 градусам.
Private Function IsAbruptFieldTurn(ByRef previous() As Double, ByRef anchor() As Double, ByRef trial() As Double, _
        ByVal moved As Double, ByVal last As Double, ByVal includeShort As Boolean) As Boolean
    If moved <= 0# Or last <= 0# Then Exit Function
    If moved <= last And (Not includeShort Or moved < 0.25 * last) Then Exit Function
    Dim chord As Double
    chord = mSolver.SpatialFieldDistance(previous, trial)
    IsAbruptFieldTurn = (chord ^ 2 - last ^ 2 - moved ^ 2 < last * moved) ' cos(theta) < 1/2.
End Function

' Ищет соседнее равновесие на более короткой секущей. При отказе восстанавливает проверенную длинную пробу.
Private Function TryResolveFieldTurn(ByRef previous() As Double, ByRef anchor() As Double, ByVal factor As Double, _
        ByRef phase() As Double, ByRef coordinate As Double, ByRef h As Double, ByRef found As Double, ByRef original() As Double) As Boolean
    Dim shortPhase() As Double, shortTarget As Double, width As Double, reached As Double, priorDistance As Double
    Dim fraction As Double, trial() As Double, actual() As Double, moved As Double, forward As Double
    Dim trialUse As Double, cut As Long, i As Long, accepted As Boolean, revision As Long
    revision = mSolver.AcceptedRevision
    priorDistance = mSolver.SpatialFieldDistance(previous, anchor)
    For cut = 1 To 3
        If mBudget.IsExpired Then Exit Function
        fraction = 0.5 ^ cut
        width = fraction * priorDistance ' Новая плоскость использует длину своего входящего шага.
        reached = 0#: moved = 0#: forward = 0#: trialUse = 0#
        accepted = TryForwardSecant(previous, anchor, factor, shortPhase, shortTarget, width, reached, _
            maximumLengthFactor:=fraction)
        If accepted Then
            mSolver.CopyTrial trial, actual
            moved = mSolver.SpatialFieldDistance(anchor, trial)
            For i = 1 To UBound(shortPhase): forward = forward + shortPhase(i) * (trial(i) - anchor(i)): Next i
            trialUse = mSolver.GoverningMaterialUse(False)
            accepted = (reached > 0# And reached <= mMaximum And moved > 0# And moved <= 2# * width And _
                forward >= 0.5 * GeomMax(moved, width) And trialUse <= 1# And _
                mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) <= 1#)
        End If
        If revision <> mSolver.AcceptedRevision Then InvalidInput "Локальная проба изменила материальный префикс."
        If accepted Then
            phase = shortPhase: coordinate = shortTarget: h = width: found = reached
            TryResolveFieldTurn = True
            Exit Function
        End If
    Next cut
    mSolver.DiscardStep
    If Not mBudget.IsExpired Then _
        TryResolveFieldTurn = mSolver.TryRestoreControlledTrial(mOffset, mDirection, phase, coordinate, found, original, mAbsolute, mRelative)
End Function

' Пробует промежуточную фазу при локализованном сжатии на нисходящей ветви.
' Замена остаётся в штатной записи принятого поля; неудачная проба восстанавливает исходное равновесие.
Private Sub ScheduleCompressionBridge(ByRef anchor() As Double, ByRef field() As Double, _
        ByVal prior As Double, ByVal priorUse As Double, ByRef found As Double, ByRef use As Double, _
        ByVal point As Long, ByVal station As Long)
    If mCompressionBridgeUsed Or mDesignIndex = 0 Or mBudget.IsExpired Then Exit Sub
    Dim entry As Double, target As Double
    entry = 1# - GeomMin(0.0002, mPolicy.MaterialStrainRelativeTolerance / 50#)
    target = CompressionIntervalTarget()
    If priorUse >= entry Or use < entry Or use >= target Then Exit Sub
    mCompressionBridgeUsed = True
    Dim bridge() As Double, bridgeLoad As Double
    If Not mSolver.TryCompressionTerminalBridge(mOffset, mDirection, field, prior, found, point, station, mAbsolute, mRelative, _
            bridge, bridgeLoad, mCompressionForecast, mCompressionForecastLoad, target, mCompressionReferenceRadius) Then Exit Sub
    If bridgeLoad > mMaximum Then
        RestoreCompressionTrial field, found
        Exit Sub
    End If
    mCompressionIncoming = anchor: mCompressionIncomingLoad = prior
    mCompressionPoint = point: mCompressionSide = station: mCompressionStepPending = True
    mSolver.CopyTrial field, mActual
    found = bridgeLoad: use = mSolver.GoverningMaterialUse(False)
End Sub

' Выполняет короткое продолжение только от действительно принятой промежуточной точки.
' Штатная проверка максимума выполняется после независимого подтверждения материального края.
Private Function TryAdvanceLocalizedCompression(ByRef factor As Double) As Boolean
    If Not mCompressionStepPending Or mBudget.IsExpired Then Exit Function
    mCompressionStepPending = False
    Dim anchor() As Double, field() As Double, found As Double, target As Double, resistance As Double, radius As Double
    anchor = mFields(mFields.Count): target = CompressionIntervalTarget()
    radius = mCompressionReferenceRadius / COMPRESSION_TERMINAL_RADIUS_DIVISOR
    If Not mSolver.TryCompressionTerminalStep(mOffset, mDirection, mCompressionIncoming, anchor, mCompressionIncomingLoad, factor, _
            mCompressionForecast, mCompressionForecastLoad, radius, mCompressionPoint, mCompressionSide, _
            mAbsolute, mRelative, target, field, found) Then Exit Function
    If found > mMaximum Or mBudget.IsExpired Then mSolver.DiscardStep: Exit Function
    Dim use As Double: use = mSolver.GoverningMaterialUse(False)
    Dim seed As Variant, material As CCoupledFieldMaterialControl, lower As Double, upper As Double, confirmed As Boolean
    seed = field
    Set material = mSolver.CreateFieldMaterialControl(mCompressionPoint, mCompressionSide, cplConcreteCompression, seed)
    If Not material Is Nothing Then
        resistance = material.LimitValue
        If mPolicy.IsMaterialStrainLocalized(use) Then
            If mSolver.TryCompressionTerminalInterval(material, anchor, factor, radius, _
                    mAbsolute, mRelative, mMaximum, lower, upper) Then
                Dim errorBound As Double
                errorBound = found * GeomMax(lower, upper)
                confirmed = (errorBound <= mPolicy.MaterialTolerance(found, found))
            End If
        End If
    End If
    If mBudget.IsExpired Then mSolver.DiscardStep: Exit Function
    mSolver.CopyTrial field, mActual
    CacheTrialPrefix mFields.Count + 1, (found > mPeak)
    mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, found: mAccepted = mAccepted + 1
    If found > mPeak Then mPeak = found: mPeakIndex = mFields.Count: mPeakActual = mActual
    factor = found
    If confirmed Then
        mUncertainty = errorBound: mRemainder = 0#
        mEndPhysicalLimit = resistance
        StoreAcceptedMaterialEnd found, use, mCompressionPoint, mCompressionSide, cplConcreteCompression
        mCompressionIntervalDetails = " Интервал изменения lambda у предельного сжатия " & _
            CStr(-100# * lower) & "…+" & CStr(100# * upper) & " %."
    End If
    TryAdvanceLocalizedCompression = True
End Function

' Уточняет конец на одной неизменённой истории и ограничивает изменение нагрузки в измеренной окрестности.
' При отказе возвращает исходное допустимое поле. Подтверждение и принятие остаются у продолжения.
Private Function TryConfirmCompressionEndpoint(ByRef anchor() As Double, ByRef field() As Double, _
        ByVal priorFactor As Double, ByRef found As Double, ByVal priorUse As Double, ByRef use As Double, _
        ByRef incomingPhase() As Double, ByVal incomingCoordinate As Double, ByVal point As Long, ByVal station As Long, _
        ByRef material As CCoupledFieldMaterialControl) As Boolean
    If mFields.Count < 2 Or mBudget.SecondsRemainingAt(Timer) < COMPRESSION_ENDPOINT_SECONDS Then Exit Function
    Dim revision As Long: revision = mSolver.AcceptedRevision
    If mCompressionEndpointAttempts > 0 And mCompressionEndpointRevision = revision Then Exit Function
    Dim chord As Double, secantRadius As Double, remainingRadius As Double, distance As Double
    Dim phase() As Double, coordinate As Double, motion() As Double, past() As Double, i As Long
    past = mFields(mFields.Count - 1): motion = field
    For i = 1 To UBound(field): motion(i) = field(i) - anchor(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(anchor, field, motion, phase, coordinate, chord) Then Exit Function
    chord = mSolver.SpatialFieldDistance(anchor, field)
    secantRadius = chord * (1# - use) / (use - priorUse)
    If secantRadius <= 0# Then Exit Function
    mCompressionEndpointRevision = revision: mCompressionEndpointAttempts = mCompressionEndpointAttempts + 1

    Dim child As New CCoupledWallBudget, trialRadius As Double
    Dim prediction() As Double, revised() As Double, best() As Double, actual() As Double
    Dim revisedFactor As Double, bestFactor As Double, revisedUse As Double, bestUse As Double
    Dim stationNow As Long, pointNow As Long, kindNow As ECoupledPhysicalLimitKind
    Dim share As Variant, target As Double, seed As Variant, forward As Double, extent As Double
    Dim lower As Double, upper As Double, uncertainty As Double
    child.Initialize COMPRESSION_ENDPOINT_SECONDS, mBudget
    best = field: bestFactor = found: bestUse = use
    mSolver.SetWallBudget child
    On Error GoTo FailedEndpoint
    For Each share In Array(0.1, 0.01, 0.001)
        If child.IsExpired Then GoTo RestoreEndpoint
        mSolver.DiscardStep
        seed = best: prediction = best
        Set material = mSolver.CreateFieldMaterialControl(point, station, cplConcreteCompression, seed)
        If material Is Nothing Then GoTo RestoreEndpoint
        target = 1# - CDbl(share) * (1# - use)
        material.SetTarget target * material.LimitValue
        If Not mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, bestFactor, revisedFactor, prediction, _
                chord, mAbsolute, mRelative, 48, constraint:=material, refinedControl:=True, _
                acceptedFieldRadius:=2# * chord, acceptedLambda:=priorFactor, rectangularFieldCorrection:=True, _
                trustOnlyCalls:=72, exactMaterialPhase:=True) Then GoTo RestoreEndpoint
        mSolver.CopyTrial revised, actual
        revisedUse = mSolver.GoverningMaterialUse(False, pointNow, kindNow, criticalStation:=stationNow)
        distance = mSolver.SpatialFieldDistance(field, revised)
        If kindNow <> cplConcreteCompression Or pointNow <> point Or stationNow <> station Or _
                revisedUse <= bestUse Or revisedUse > 1# Or Abs(revisedUse - target) > 0.2 * (1# - target) Or _
                revisedFactor <= 0# Or revisedFactor >= mPeak Or distance <= 0# Or distance > secantRadius Then GoTo RestoreEndpoint
        If mSolver.CandidateEquilibriumUse(mAbsolute, mRelative) > 1# Then GoTo RestoreEndpoint
        If Not mSolver.SpatialIncrementAdvances(past, anchor, revised, forward, extent) Then GoTo RestoreEndpoint
        best = revised: bestUse = revisedUse: bestFactor = revisedFactor
    Next share
    ' Радиус охватывает исходную и уточнённую пробы, а также оставшееся приращение по секущей.
    remainingRadius = distance + secantRadius * (1# - bestUse) / (1# - use)
    trialRadius = GeomMin(secantRadius, 2# * remainingRadius)
    For i = 1 To UBound(best): motion(i) = best(i) - anchor(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(anchor, best, motion, phase, coordinate, chord) Then GoTo RestoreEndpoint
    If Not mSolver.TryRestoreControlledTrial(mOffset, mDirection, phase, coordinate, bestFactor, best, mAbsolute, mRelative) Then GoTo RestoreEndpoint
    If Not mSolver.TryCompressionTerminalInterval(material, best, bestFactor, trialRadius, _
        mAbsolute, mRelative, mMaximum, lower, upper) Then GoTo RestoreEndpoint
    uncertainty = bestFactor * GeomMax(lower, upper)
    If uncertainty > mPolicy.MaterialTolerance(bestFactor, bestFactor) Or child.IsExpired Then GoTo RestoreEndpoint
    mSolver.CopyTrial field, mActual
    found = bestFactor: use = bestUse: mRemainder = 0#: mUncertainty = uncertainty
    mCompressionIntervalDetails = " Интервал изменения lambda у предельного сжатия " & _
        CStr(-100# * lower) & "…+" & CStr(100# * upper) & " %."
    TryConfirmCompressionEndpoint = True
    GoTo FinishEndpoint
RestoreEndpoint:
    mSolver.DiscardStep
    mSolver.SetWallBudget mBudget
    If Not mBudget.IsExpired Then
        If Not mSolver.TryRestoreControlledTrial(mOffset, mDirection, incomingPhase, incomingCoordinate, found, field, mAbsolute, mRelative) Then _
            RestoreCompressionTrial field, found
    End If
FinishEndpoint:
    mSolver.SetWallBudget mBudget
    If mSolver.AcceptedRevision <> revision Then InvalidInput "Локальная поправка сжатия изменила принятую историю."
    Exit Function
FailedEndpoint:
    If Err.Number = vbObjectError + 1874 And child.IsExpired Then Resume RestoreEndpoint
    Dim number As Long, source As String, description As String
    number = Err.Number: source = Err.Source: description = Err.Description
    mSolver.SetWallBudget mBudget
    Err.Raise number, source, description
End Function

' Оставляет положительный численный зазор до физического предела неизменной диаграммы.
Private Function CompressionIntervalTarget() As Double
    CompressionIntervalTarget = 1# - GeomMax(0.00000001, GeomMin(0.000001, mPolicy.MaterialStrainRelativeTolerance / 10000#))
End Function

' Возвращает исходную пробу после отказа промежуточной точки по границе пути.
Private Sub RestoreCompressionTrial(ByRef field() As Double, ByVal factor As Double)
    Dim loads(1 To 6) As Double, i As Long
    For i = 1 To 6: loads(i) = mOffset(i) + factor * mDirection(i): Next i
    If Not mSolver.TryCheckForceField(loads, field, mAbsolute, mRelative) Then _
        Err.Raise 5, "CCoupledFieldContinuation", "Не восстановлено исходное равновесие."
    Dim checked() As Double
    mSolver.CopyTrial checked, mActual
End Sub
