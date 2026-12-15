Attribute VB_Name = "CCoupledDeformationContinuation"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private mIncomingShoulderUncertainty As Double
Private mRequiresWholeFieldPeak As Boolean
Private mWholeFieldPrevious As Collection, mWholeFieldPreviousTrace As CCoupledLoadTrace

' ==========================================================================
' Поиск предела связанной ветви при управлении деформацией
' ==========================================================================
' Приращения меры деформации положительны. Плечи предполагаемого максимума
' проверяются повторно с меньшим шагом от восстановленной истории левого
' плеча. Численный отказ, плато и предел диапазона не считаются максимумом.
' В железобетоне локальный максимум может предшествовать набору нагрузки
' на трещиноватой ветви. Он сохраняется в диагностике, поиск идёт дальше.

Private Type TBranchPoint
    coordinate As Double
    Lambda As Double
    uncertainty As Double
    historyIndex As Long
End Type

Private Type TMaterialCrossing
    Admissible As TBranchPoint
    Exceeded As TBranchPoint
    AdmissibleRatio As Double
    ExceededRatio As Double
    criticalPoint As Long
    criticalKind As ECoupledPhysicalLimitKind
    NumericallyLocalized As Boolean
End Type

Private mTurnSource As CCoupledSectionAnalysis, mTurnSpec As CMaterialModelSpec, mTurnTried As Boolean
Private mFollowFirstSpatialDecline As Boolean, mFirstSpatialDeclineTried As Boolean
Private mSmallReboundTried As Boolean
Private mTurnAnchor As Collection, mTurnAnchorTrace As CCoupledLoadTrace
Private mRecoveryEntryIndex As Long, mRecoveryStages As Long
Private mTurnFields As Collection, mTurnTrace As CCoupledLoadTrace, mTurnHighest As Double
Private mTurnMaterialEnded As Boolean, mTurnMaterialAdvance As String
Private mFirstDeclineTailRetained As Boolean

Private Const COMPONENT_COUNT As Long = 6
Private Const STEP_LIMIT As Long = 32
Private Const PROBE_LIMIT As Long = 96 ' Общий бюджет продолжения для закона без спектральных границ.
Private Const ASD_PROBE_LIMIT As Long = 256 ' Бюджет ASD для прохождения посттрещинной ветви и локализации стали.
Private mDeferPeakPrecision As Boolean, mGoverningPeakUnresolved As Boolean, mRefinesGoverningPeak As Boolean
Private mRefinesTransversePeak As Boolean
Private mIndependentStartReason As String
Private mProbeBudget As Long ' Неизменный на одну прослеживаемую ветвь бюджет выбранного закона.
Private Const FIXED_YIELD_RECOVERY_LIMIT As Long = 4 ' Проверки перехода без смены меры за одно продолжение.
Private Const YIELD_RECOVERY_LIMIT As Long = 4 ' Для CDP на весь участок, для знаковых границ ASD на одну ревизию принятой истории; общий бюджет проб сохраняется.
Private Const MIN_STEP_RATIO As Double = 0.015625
Private Const NEAR_ONE_TOLERANCE As Double = 0.0001
Private Const STEP_GROWTH As Double = 1.25
Private Const MATERIAL_STEP_GROWTH As Double = 1.25
Private Const ENVELOPE_INITIAL_STEP_RATIO As Double = 0.0001 ' Начальный численный масштаб H относительно уже накопленного уровня, не допуск материала.
Private Const ENVELOPE_MAXIMUM_STEP_RATIO As Double = 0.02 ' Верхний относительный шаг H ограничивает рост после лёгких решений, не меняя материальные огибающие.
Private Const POST_PEAK_STEP_RATIO As Double = 2# ' Верхний шаг относительно шага, выбранного при смене меры.
Private Const POST_PEAK_EXTENDED_RATIO As Double = 4# ' Верхний шаг после шести гладких приращений подряд.
Private Const TRANSVERSE_STEP_RATIO As Double = 32# ' Ограничивает рост сдвигового шага относительно различимой начальной секущей.
Private Const POST_PEAK_SECANT_TOLERANCE As Double = 0.02 ' Допустимое отклонение приращений поля и множителя от секущей.

Private mSolver As CCoupledNewtonSolver, mReinforcement As CCoupledReinforcedResponse
Private mTensionSeen As Long, mTensionLastIndex As Long, mTensionLastField() As Double
Private mTensionTried As Boolean, mTensionDistributedTried As Boolean
Private mTensionHighest(1 To 4) As Double, mTensionPoint(1 To 4) As Long
Private mCrackPrefix As Collection, mCrackPrefixTrace As CCoupledLoadTrace, mCrackNominal As Double
Private mTensionValues(1 To 4) As Double, mTensionLoads(1 To 4) As Double
Private mProgressGuard As CCoupledProgressGuard
Private mOffset() As Double, mDirection() As Double, mProjection() As Double
Private mAbsTol As Double, mRelTol As Double, mLambdaTolerance As Double
Private mSearchAccuracy As CCoupledSearchAccuracy
Private mMaxIterations As Long, mMaximumLambda As Double, mBestLambda As Double
Private mBestBeforeCurrent As Double ' Наибольший множитель до последнего принятого поля.
Private mControlName As String, mProbeDetails As String, mMeta As CResultMeta
Private mPeak As TBranchPoint, mPeakAccuracy As Double
Private mHasPeak As Boolean
Private mVerifiedPeak As TBranchPoint, mVerifiedPeakAccuracy As Double
Private mVerifiedPeakFields As Collection, mVerifiedPeakTrace As CCoupledLoadTrace
Private mVerifiedPeakDesignIndex As Long
Private mDesignHistoryIndex As Long ' Индекс правого принятого узла, подтверждающего сочетание.
Private mLocalPeak As Double, mLocalPeakAccuracy As Double
Private mFollowingLocalPeak As Boolean, mRecoveredPeaks As Long
Private mReusedRightPoints As Long
Private Const PEAK_PRECISION_RETRY_LIMIT As Long = 4 ' Уточняются только полностью сошедшиеся плечи с неразличимым максимумом; общий бюджет проб сохраняется.
Private mShoulderProbes As Long
Private mShoulderFieldPredictions As Long, mShoulderPredictionFallbacks As Long
Private mStoredDropAttempted As Boolean, mRisingDropAttempted As Boolean
Private mPeakShouldersUnresolved As Boolean
Private mStrainMetricTried As Boolean
Private mPeakNeedsEarlierAnchor As Boolean
Private mPeakEndpointBlocked As Boolean
Private mPeakVerificationDetails As String ' Причина и фактические пробы последней повторной проверки максимума.
Private mMaterialLow As Double, mMaterialHigh As Double, mMaterialPoint As Long
Private mMaterialEventPoint As Long, mMaterialEventDetails As String
Private mMaterialKind As ECoupledPhysicalLimitKind, mMaterialEventKind As ECoupledPhysicalLimitKind
Private mMaterialProximityReached As Boolean, mMaterialProximityDetails As String
Private mFirstPeakDropReached As Boolean, mFirstPeakActualDrop As Double
Private mProvisionalPeakOutgrown As Boolean
Private mFirstPeakShoulderFields As Collection, mFirstPeakShoulderTrace As CCoupledLoadTrace
Private mProbeCount As Long
Private mYieldRecoveryProbes As Long, mYieldRecoveredPoints As Long
Private mSpatialReversalsRejected As Long
Private mPrincipalCornerProbes As Long, mPrincipalCorners As Long
Private mPrincipalDepartureFailed As Boolean
Private mCornerAttemptRevision As Long, mCornerAttemptsAtRevision As Long
Private mHasCornerReference As Boolean, mCornerReferenceRevision As Long
Private mCornerDirection() As Double, mCornerLambdaDirection As Double, mCornerReferenceIncrement As Double
Private mHasCornerProbe As Boolean, mCornerProbe() As Double, mCornerProbeLambda As Double, mCornerProbeCoordinate As Double
Private mCornerProbeSeeds As Long
Private mMaterialGrowthActive As Boolean, mMaterialGrowthProjection() As Double
Private mMaterialStepExpansions As Long, mMaterialMaximumStep As Double
Private mMaterialRecoveryRevision As Long, mMaterialRecoveryAtRevision As Long
Private mFixedYieldRecoveryProbes As Long
Private mArcRecoveryTried As Boolean, mArcRecoveryProbes As Long
Private mUsesYieldControl As Boolean
Private mBranchTangentControl As Boolean ' Согласованные с ветвью разности нужны для восстановления CDP; спектральный ASD использует свою касательную.
Private mPostPeakControlName As String, mPostPeakControlPoints As Long
Private mPostPeakWidePoints As Long
Private mLimitFields As Collection, mLimitSolver As CCoupledNewtonSolver
Private mLimitResultants() As Double
Private mCurrentResultants() As Double
Private mTrace As CCoupledLoadTrace, mLimitTrace As CCoupledLoadTrace
Private mCurrentFields As Collection ' Принятый путь для воспроизводимой диагностики незавершённого поиска.
Private mUsesTransverseControl As Boolean, mUnverifiedDecline As Boolean
Private mUsesFieldControl As Boolean, mFieldControlChanges As Long
Private mSteelControlSelected As Boolean, mSteelControlProjection() As Double ' Единственная автоматическая смена после фактического пластического нагружения.
Private mUsesPostPeakSpatialArc As Boolean, mPostPeakArcRevision As Long
Private mTensionContinuationTried As Boolean, mLoadRecoveredAfterPeak As Boolean
Private mRecoveryDeclineSteps As Long, mRecoveryMinimumLambda As Double, mRecoveryMaximumLambda As Double
Private mPostPeakArcTried As Boolean, mPostPeakArcStartIndex As Long, mPostPeakArcReason As String
Private mPostPeakArcProjections As Long, mPostPeakArcPoints As Long
Private mSpatialRadiusProbes As Long, mSpatialRadiusPoints As Long
Private Const POST_PEAK_ARC_EQUILIBRIUM_SCALE As Double = 0.1
Private mTransverseArcSeconds As Double, mTransverseArcIterations As Long
Private Const POST_PEAK_NEAR_EQUILIBRIUM_SCALE As Double = 1#
Private mNearArcProbes As Long
Private Const ARC_LOCALITY_RECOVERY_RATIO As Double = 2#
Private Const ARC_LOCALITY_RECOVERY_CEILING As Double = 4#
Private mArcLocalityRecoveryRevision As Long, mArcLocalityRecoveryRequests As Long
Private mLastFieldControlRevision As Long
Private mLastHybridRevision As Long, mLastHybridProjection() As Double
Private mLastHybridTarget As Double
Private mHybridRecoveryProbes As Long, mHybridRecoveredPoints As Long
Private mFailedProbeRevision As Long, mFailedProbeProjection() As Double
Private mFailedProbeTarget As Double, mFailedProbeCode As EResultCode
Private mUnresolvedLoadRetries As Long
Private mUnverifiedReference As Double, mUnverifiedDips As Long, mRecoveredDips As Long
Private mObserver As ICoupledContinuationProgress
Private mSphereTurnAttempted As Boolean, mCanFollowSphereTurn As Boolean
Private mExplorationFields As Collection, mExplorationTraces As Collection, mExplorationOrigins As Collection
Private Const DEFERRED_CRACK_BUDGET_SHARE As Double = 0.1
Private mDeferredCrackSecondsRemaining As Double, mDeferredCrackBudgetStarted As Boolean

Private mReachedFields As Collection, mReachedTrace As CCoupledLoadTrace, mReachedLambda As Double
Private mReachedAfterPeak As Boolean, mReachedDescending As Boolean
Private mSpatialPeakAttempted As Boolean
Private mTestCapturePeak As Boolean, mTestPeakReplay As Long
Private mTestArcProbeRecords As Collection, mTestArcProbeGroup As Long ' ДЛЯ ТЕСТОВ: приёмник численных значений без вмешательства в продолжение.
Private mEnvelopePrevious As Double, mEnvelopeCurrent As Double, mEnvelopeLastIncrement As Double
Private mEnvelopeHistoryIndex As Long, mEnvelopeAttemptRevision As Long, mEnvelopeAttemptsAtRevision As Long
Private mEnvelopeProbes As Long, mEnvelopeRecoveries As Long
Private mUsesEnvelopeControl As Boolean
Private mEnvelopeResolution As Double
Private mEnvelopeDepartures As Long, mEnvelopeDepartureRevision As Long
Private mDepartureRecoveryRevision As Long, mDepartureRecoveryProbes As Long, mDepartureRecoveredPoints As Long ' Отдельный резерв не повторяется на той же принятой истории и расходует общий бюджет.
Private mGuideRecoveryProbes As Long, mGuideRecoverySolutions As Long ' Численные направляющие пробы и успешные возвраты; материал принимает общий путь контроллера.
Private mForceGuideRevision As Long, mForceGuideProbes As Long, mForceGuideReturns As Long
Private mCompressionControlProbes As Long, mCompressionControlPoints As Long, mCompressionSmallAdvances As Long
Private mCompressionGrowthIndex As Long, mCompressionGrowthPoint As Long, mCompressionGrowthSide As Long
Private mCompressionGrowthCount As Long, mCompressionProjectionIndex As Long
Private mCompressionGrowthMeasure As Double, mCompressionGrowth As Double
Private mSteelCompressionRevision As Long
Private mCompressionLastUse As Double, mCompressionLastPoint As Long, mCompressionLastSide As Long
Private mCompressionCorners As Long, mCompressionQuarterCorners As Long
Private mCompressionFiniteRevision As Long, mCompressionFiniteProbes As Long, mCompressionFinitePoints As Long
Private Const COMPRESSION_STEP_LIMIT_FACTOR As Double = 1# ' Штатный верхний шаг равен масштабу материальной локализации; укрупнение проверяется отдельным опытом.
Private mCompressionLargeSteps As Long, mCompressionMaximumStep As Double
Private mCompressionControlDetails As String

' Начинает деформационный участок после двух принятых силовых точек.
' Выбор меры производится по их фактической разности. История первых
' точек принадлежит той же траектории, что и текущий решатель.
Friend Sub trace(ByVal solver As CCoupledNewtonSolver, ByVal reinforcement As CCoupledReinforcedResponse, _
        ByRef offset() As Double, ByRef direction() As Double, ByVal history As Collection, _
        ByVal previousLambda As Double, ByVal currentLambda As Double, ByRef initialResultants() As Double, _
        ByVal maximumLambda As Double, ByVal LambdaTolerance As Double, ByVal maximumIterations As Long, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, Optional ByVal loadTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal observer As ICoupledContinuationProgress = Nothing, Optional ByVal searchAccuracy As CCoupledSearchAccuracy = Nothing, _
        Optional ByVal deferPeakPrecision As Boolean = False, Optional ByVal remainingProbes As Long = -1, _
        Optional ByVal materialWitness As Variant, Optional ByVal canFollowSphereTurn As Boolean = False)
    Set mSolver = solver: Set mReinforcement = reinforcement
    mCanFollowSphereTurn = canFollowSphereTurn
    Set mExplorationFields = Nothing: Set mExplorationTraces = Nothing: Set mExplorationOrigins = Nothing
    Set mTurnAnchor = Nothing: Set mTurnAnchorTrace = Nothing: mTurnTried = False: mRecoveryEntryIndex = 0: mRecoveryStages = 0
    mFirstSpatialDeclineTried = False
    mSmallReboundTried = False
    mTurnMaterialEnded = False: mTurnMaterialAdvance = vbNullString
    mSphereTurnAttempted = False
    mFirstDeclineTailRetained = False
    Set mTurnFields = Nothing: Set mTurnTrace = Nothing: mTurnHighest = 0#
    mDeferredCrackSecondsRemaining = 0#: mDeferredCrackBudgetStarted = False
    Set mReachedFields = Nothing: Set mReachedTrace = Nothing: mReachedLambda = -1#
    mRequiresWholeFieldPeak = False: Set mWholeFieldPrevious = Nothing: Set mWholeFieldPreviousTrace = Nothing
    mReachedAfterPeak = False: mReachedDescending = False
    Set mCrackPrefix = Nothing: Set mCrackPrefixTrace = Nothing: mCrackNominal = 0#
    mTensionSeen = 0: mTensionLastIndex = 0: Erase mTensionHighest: Erase mTensionPoint: mTensionTried = False: mTensionDistributedTried = False: Erase mTensionLastField
    mProbeBudget = PROBE_LIMIT
    If Not mSolver Is Nothing Then
        If mSolver.HasPrincipalBoundaries Then mProbeBudget = ASD_PROBE_LIMIT
    End If
    If remainingProbes >= 0 Then mProbeBudget = GeomMin(mProbeBudget, remainingProbes)
    mIndependentStartReason = vbNullString
    mRefinesGoverningPeak = (remainingProbes >= 0)
    mDeferPeakPrecision = deferPeakPrecision: mGoverningPeakUnresolved = False
    Set mObserver = observer
    mOffset = offset: mDirection = direction
    mMaxIterations = maximumIterations: mMaximumLambda = maximumLambda
    mLambdaTolerance = LambdaTolerance: mAbsTol = absoluteTolerance: mRelTol = relativeTolerance
    If searchAccuracy Is Nothing Then
        Set mSearchAccuracy = New CCoupledSearchAccuracy: mSearchAccuracy.Initialize LambdaTolerance
    Else
        Set mSearchAccuracy = searchAccuracy
    End If
    mBestBeforeCurrent = previousLambda: mBestLambda = currentLambda ' Начальный силовой участок монотонно возрастает.
    mDesignHistoryIndex = 0
    mHasPeak = False: mMaterialPoint = 0: mProbeCount = 0: mSpatialPeakAttempted = False
    Set mVerifiedPeakFields = Nothing: Set mVerifiedPeakTrace = Nothing
    mVerifiedPeakAccuracy = 0#: mVerifiedPeakDesignIndex = 0
    mMaterialEventPoint = 0: mMaterialEventDetails = vbNullString
    mMaterialKind = cplNone: mMaterialEventKind = cplNone
    mMaterialProximityReached = False: mMaterialProximityDetails = vbNullString
    Set mLimitSolver = Nothing
    mFirstPeakDropReached = False: mFirstPeakActualDrop = 0#
    mProvisionalPeakOutgrown = False
    Set mFirstPeakShoulderFields = Nothing: Set mFirstPeakShoulderTrace = Nothing
    mYieldRecoveryProbes = 0: mYieldRecoveredPoints = 0: mFixedYieldRecoveryProbes = 0
    mSpatialReversalsRejected = 0
    mPrincipalCornerProbes = 0: mPrincipalCorners = 0: mHasCornerReference = False
    mHasCornerProbe = False: Erase mCornerProbe: mCornerProbeSeeds = 0
    mMaterialGrowthActive = False: Erase mMaterialGrowthProjection
    mMaterialStepExpansions = 0: mMaterialMaximumStep = 0#
    mEnvelopePrevious = 0#: mEnvelopeCurrent = 0#: mEnvelopeLastIncrement = 0#: mEnvelopeHistoryIndex = 0
    mEnvelopeAttemptRevision = -1: mEnvelopeAttemptsAtRevision = 0: mEnvelopeProbes = 0: mEnvelopeRecoveries = 0
    mUsesEnvelopeControl = False: mEnvelopeResolution = 0#
    mEnvelopeDepartures = 0: mEnvelopeDepartureRevision = -1
    mDepartureRecoveryRevision = -1: mDepartureRecoveryProbes = 0: mDepartureRecoveredPoints = 0
    mCornerAttemptRevision = -1: mCornerAttemptsAtRevision = 0
    mMaterialRecoveryRevision = -1: mMaterialRecoveryAtRevision = 0
    mArcRecoveryTried = False: mArcRecoveryProbes = 0
    mUsesYieldControl = False
    mBranchTangentControl = False
    mUsesTransverseControl = False: mUnverifiedDecline = False
    mUsesFieldControl = False: mFieldControlChanges = 0
    mSteelControlSelected = False: Erase mSteelControlProjection
    mUsesPostPeakSpatialArc = False: mPostPeakArcRevision = -1
    mTransverseArcSeconds = 0#: mTransverseArcIterations = 0
    mTensionContinuationTried = False: mLoadRecoveredAfterPeak = False: mRecoveryDeclineSteps = 0
    mRecoveryMinimumLambda = 0#: mRecoveryMaximumLambda = 0#
    mPostPeakArcTried = False: mPostPeakArcStartIndex = 0: mPostPeakArcReason = vbNullString
    mPostPeakArcProjections = 0: mPostPeakArcPoints = 0: mNearArcProbes = 0
    mSpatialRadiusProbes = 0: mSpatialRadiusPoints = 0
    mArcLocalityRecoveryRevision = -1: mArcLocalityRecoveryRequests = 0
    mLastFieldControlRevision = -1
    mLastHybridRevision = -1: Erase mLastHybridProjection
    mLastHybridTarget = 0#
    mHybridRecoveryProbes = 0: mHybridRecoveredPoints = 0
    mFailedProbeRevision = -1: Erase mFailedProbeProjection
    mFailedProbeTarget = 0#: mFailedProbeCode = rcNone: mUnresolvedLoadRetries = 0
    mUnverifiedReference = 0#: mUnverifiedDips = 0: mRecoveredDips = 0
    mPostPeakControlName = vbNullString: mPostPeakControlPoints = 0
    mPostPeakWidePoints = 0
    mLocalPeak = 0#: mLocalPeakAccuracy = 0#
    mFollowingLocalPeak = False: mRecoveredPeaks = 0
    mGuideRecoveryProbes = 0: mGuideRecoverySolutions = 0
    mForceGuideRevision = -1: mForceGuideProbes = 0: mForceGuideReturns = 0
    mPrincipalDepartureFailed = False
    mCompressionControlProbes = 0: mCompressionControlPoints = 0: mCompressionSmallAdvances = 0
    mCompressionGrowthIndex = 0: mCompressionGrowthCount = 0: mCompressionProjectionIndex = 0
    mCompressionGrowthPoint = 0: mCompressionGrowthSide = 0: mCompressionGrowthMeasure = 0#: mCompressionGrowth = 0#
    mSteelCompressionRevision = -1
    mCompressionLastUse = 0#: mCompressionLastPoint = 0: mCompressionLastSide = 0
    mCompressionCorners = 0: mCompressionQuarterCorners = 0
    mCompressionFiniteRevision = -1: mCompressionFiniteProbes = 0: mCompressionFinitePoints = 0
    mCompressionLargeSteps = 0: mCompressionMaximumStep = 0#
    mCompressionControlDetails = vbNullString
    mReusedRightPoints = 0
    mShoulderFieldPredictions = 0: mShoulderPredictionFallbacks = 0
    mStoredDropAttempted = False: mRisingDropAttempted = False
    mShoulderProbes = 0: mPeakShouldersUnresolved = False: mPeakVerificationDetails = vbNullString
    mStrainMetricTried = False
    Set mLimitFields = Nothing: Erase mLimitResultants
    Set mTrace = Nothing: Set mLimitTrace = Nothing
    Set mCurrentFields = Nothing
    If Not loadTrace Is Nothing Then Set mTrace = loadTrace.CopyPrefix(loadTrace.count)
    mCurrentResultants = initialResultants
    mProbeDetails = vbNullString
    Set mMeta = New CResultMeta
    If Not mReinforcement Is Nothing Then
        If mReinforcement.HasConcreteLimits And mSolver.GoverningMaterialUse(True) > 1# Then
            mBestLambda = -1#: mBestBeforeCurrent = -1#
            mMeta.SetSolverFailure sfcInvalidInput, rkCapacity, "Исходная история нарушает явно заданные ограничения материала.", False
            Exit Sub
        End If
    End If
    If history Is Nothing Then
        StopSearch "Для продолжения не сохранены принятые поля."
        Exit Sub
    End If
    If history.count < 2 Or previousLambda >= currentLambda Then
        StopSearch "Для продолжения нужны две последовательные точки возрастающей силовой ветви."
        Exit Sub
    End If
    If Not mTrace Is Nothing Then
        If mTrace.count <> history.count Then
            StopSearch "Количество записей нагрузочной траектории не совпадает с принятой историей полей."
            Exit Sub
        End If
        mBestBeforeCurrent = PrefixMaximumLambda(history.count - 1)
        mBestLambda = GeomMax(mBestBeforeCurrent, currentLambda) ' Сохраняемый префикс может содержать ранее пройденный локальный максимум.
    End If

    Set mCurrentFields = history
    mDesignHistoryIndex = InitialDesignHistoryIndex(history.count, previousLambda, currentLambda)

    Dim left As TBranchPoint, current As TBranchPoint, trial As TBranchPoint
    Dim previousField() As Double, field() As Double, increment As Double, minimum As Double, nominal As Double
    left.historyIndex = history.count - 1: left.Lambda = previousLambda
    current.historyIndex = history.count: current.Lambda = currentLambda
    SelectInitialAnchor history, current, left
    previousField = history(left.historyIndex): field = history(current.historyIndex)
    Dim selected As Boolean
    If mSolver.UsesSpatialHistory Then selected = mSolver.SelectTransverseDeformationControl(previousField, field, _
        mDirection, mProjection, current.coordinate, nominal, mControlName)
    mUsesTransverseControl = selected
    If Not selected Then selected = mSolver.SelectDeformationControl(previousField, field, mProjection, current.coordinate, nominal, mControlName)
    If Not selected Then
        StopSearch "Не удалось выбрать меняющуюся меру деформации."
        Exit Sub
    End If
    left.coordinate = CoordinateOf(previousField)
    nominal = current.coordinate - left.coordinate
    If nominal <= 0# Then
        StopSearch "Приращение начальной меры деформации не различается в принятом поле."
        Exit Sub
    End If
    increment = nominal * 0.5
    minimum = increment * MIN_STEP_RATIO
    SelectInitialEnvelopeControl left, current, previousLambda, nominal, increment, minimum

    Set mProgressGuard = New CCoupledProgressGuard
    mProgressGuard.Initialize mSolver, mLambdaTolerance
    Dim initialMaterialUse As Double
    If Not mReinforcement Is Nothing Then initialMaterialUse = mSolver.GoverningMaterialUse(True)
    Dim initialObservation As Boolean
    initialObservation = mProgressGuard.Observe(current.Lambda, initialMaterialUse, field, current.historyIndex, mFieldControlChanges)

    Dim attempt As Long, reinforced As Boolean, probed As Boolean, changedControl As Boolean
    Dim lastProbeFailed As Boolean, lastNoProgress As Boolean, lastLoadUnresolved As Boolean
    Dim unresolvedMaterial As Boolean, hybridRecovery As Boolean, envelopeRecovered As Boolean, departureRecovered As Boolean
    Dim targetCoordinate As Double
    Dim smoothTrial As Boolean, smoothSteps As Long, stepCeiling As Double, designAtTrial As Boolean, allowMaterialRecovery As Boolean
    Dim recoveryProjection() As Double
    Dim arcFields As Collection
    Dim widerArcRequested As Boolean, widerArcStep As Double
    Dim testRawProbe As Long, testEmptySeed As Variant, testInitialSeed As Variant, testInitialLambda As Double
    Dim spatialRadiusSolved As Boolean, continueByRadius As Boolean, shearTrialOvershot As Boolean
    Dim initialShearRadius As Double
    Dim forceGuideRecovered As Boolean
    Dim zeroProbeIndex As Long
    Dim initialHistoryIndex As Long: initialHistoryIndex = current.historyIndex
    If Not reinforcement Is Nothing Then reinforced = reinforcement.HasSteel
    For attempt = 1 To mProbeBudget
        If TryMeanTensionPeak(history, current) Then Exit Sub
        hybridRecovery = False: envelopeRecovered = False: departureRecovered = False: spatialRadiusSolved = False
        forceGuideRecovered = False: shearTrialOvershot = False: initialShearRadius = 0#
        widerArcRequested = False: widerArcStep = 0#
        If mUsesPostPeakSpatialArc Then
            If Not RefreshPostPeakSpatialArc(history, left, current, nominal, increment, minimum) Then
                StopSearch "Не удалось обновить пространственный резерв по точной принятой истории."
                Exit Sub
            End If
            If mFollowingLocalPeak And zeroProbeIndex <> current.historyIndex Then
                If TryApproachZeroLoad(history, current, trial, increment, zeroProbeIndex) Then
                    FinishZeroLoadPoint history, current, trial
                    Exit Sub
                End If
            End If
        End If
        If mProbeCount >= mProbeBudget Then Exit For
        If mUsesEnvelopeControl And mProbeCount + 2 > mProbeBudget Then
            StopSearch "Остатка общего бюджета недостаточно для следующего материального шага с обязательной проверкой поворота."
            Exit Sub
        End If
        If attempt > 1 And (attempt - 1) Mod STEP_LIMIT = 0 Then
            If current.historyIndex = initialHistoryIndex And mLocalPeak = 0# And mUnverifiedDips = 0 And Not mUsesEnvelopeControl And _
                    mEnvelopeDepartures = 0 And mDepartureRecoveredPoints = 0 Then
                StopSearch "На начальном участке за " & CStr(STEP_LIMIT) & " попыток не принято новое равновесное состояние."
                Exit Sub
            End If
            initialHistoryIndex = current.historyIndex
        End If
        If increment < minimum Then
            If mUsesPostPeakSpatialArc Then
                TestRecordArcProbe 5, history, left, current, trial, nominal, increment, minimum, current.coordinate + increment, current.Lambda, testEmptySeed, rejection:=10
                Dim enteredArcCorner As Boolean
                Dim crossedArcCorner As Boolean
                If lastProbeFailed And Not unresolvedMaterial And Not mSolver.WallTimeExpired Then _
                    crossedArcCorner = TryCrossPrincipalCorner(history, left, current, nominal, increment, minimum, enteredArcCorner)
                If Not crossedArcCorner And Not enteredArcCorner And Not unresolvedMaterial Then _
                    forceGuideRecovered = TryForceGuidedSpatialStep(history, left, current, trial, nominal, increment, minimum)
                If Not crossedArcCorner And Not forceGuideRecovered Then
                    If Not enteredArcCorner And Not unresolvedMaterial Then
                        If TryContinueASDCompression(history, left, current, True) Then Exit Sub
                    End If
                    If enteredArcCorner Then
                        StopSearch "Пространственный резерв не подтвердил продолжение после материального перехода."
                    Else
                        StopSearch "Пространственный резерв исчерпал различимый шаг до подтверждения материального предела."
                    End If
                    Exit Sub
                End If
                lastProbeFailed = False: lastNoProgress = False: lastLoadUnresolved = False: smoothSteps = 0
            ElseIf mUsesEnvelopeControl Then
                If unresolvedMaterial Then Exit For ' Наблюдавшееся пересечение предела материала нельзя обходить сменой численной координаты.
                If Not TryLeaveEnvelopeControl(history, left, current, nominal, increment, minimum) Then
                    StopSearch "Материальное продолжение потребовало шаг ниже различимого масштаба до подтверждения предела."
                    Exit Sub
                End If
                lastProbeFailed = False: lastNoProgress = False: lastLoadUnresolved = False: smoothSteps = 0
            Else
                If Not (lastProbeFailed Or lastNoProgress Or lastLoadUnresolved) Or unresolvedMaterial Then Exit For
                If lastProbeFailed Then
                    If TryCompressionAfterSteelFailure(history, left, current) Then Exit Sub
                End If
                Dim enteredCorner As Boolean
                If PrepareHybridRecovery(lastProbeFailed, lastLoadUnresolved, current.coordinate, increment) Then
                    hybridRecovery = True
                ElseIf TryCrossPrincipalCorner(history, left, current, nominal, increment, minimum, enteredCorner) Then
                    lastProbeFailed = False: lastNoProgress = False: smoothSteps = 0
                ElseIf enteredCorner Then
                    If TryStartPostPeakSpatialArc(history, left, current, nominal, increment, minimum, _
                            "исчерпан переход главной границы") Then
                        lastProbeFailed = False: lastNoProgress = False: lastLoadUnresolved = False: smoothSteps = 0
                    Else
                        StopSearch "Материальный переход не удалось завершить с проверенным направлением продолжения."
                        Exit Sub
                    End If
                ElseIf Not TryChangePostPeakControl(history, left, current, nominal, increment, minimum, lastNoProgress) Then
                    If Not TryChangeStalledFieldControl(history, left, current, nominal, increment, minimum) Then
                        If mSolver.HasPrincipalBoundaries Then
                            If Not TryStartPostPeakSpatialArc(history, left, current, nominal, increment, minimum, _
                                    "исчерпаны штатные пространственные меры") Then
                                forceGuideRecovered = TryForceGuidedSpatialStep(history, left, current, trial, nominal, increment, minimum)
                                If Not forceGuideRecovered Then
                                    If TryContinueASDCompression(history, left, current, True, True) Then Exit Sub
                                    Exit For
                                End If
                            End If
                            lastProbeFailed = False: lastNoProgress = False: lastLoadUnresolved = False: smoothSteps = 0
                        Else
                            Dim enteredMaterialReserve As Boolean
                            If TryCrossPrincipalCorner(history, left, current, nominal, increment, minimum, enteredMaterialReserve, True) Then
                                lastProbeFailed = False: lastNoProgress = False: smoothSteps = 0
                            ElseIf enteredMaterialReserve Then
                                StopSearch "Материальный переход не удалось завершить с проверенным направлением продолжения."
                                Exit Sub
                            Else
                                envelopeRecovered = TryEnvelopeRecovery(history, left, current, trial, nominal, increment, minimum)
                                If Not envelopeRecovered Then
                                    If reinforced Then departureRecovered = TryRecoverEnvelopeDeparture(history, current, trial)
                                    If Not departureRecovered Then Exit For
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
        Dim seed As Variant, seedLambda As Double
        If envelopeRecovered Or departureRecovered Or forceGuideRecovered Then
            targetCoordinate = trial.coordinate: probed = True
        Else
            targetCoordinate = current.coordinate + increment
            If targetCoordinate <= current.coordinate Then Exit For
            trial.coordinate = targetCoordinate
            Set arcFields = Nothing
            If Not mUsesEnvelopeControl And Not mArcRecoveryTried And Not mUsesYieldControl And Not mFollowingLocalPeak And mDesignHistoryIndex > 0 Then _
                Set arcFields = history ' Повтор точного lambda=1 уже принят, поэтому новая цель не перерешается.
            allowMaterialRecovery = MayRecoverMaterialBoundary()
            If PrepareSecantSeed(history, left, current, trial.coordinate, seed, seedLambda) Then
                testInitialSeed = seed: testInitialLambda = seedLambda
                TestRecordArcProbe 0, history, left, current, trial, nominal, increment, minimum, trial.coordinate, seedLambda, seed
                If continueByRadius And mUsesPostPeakSpatialArc Then
                    mSpatialRadiusProbes = mSpatialRadiusProbes + 1
                    probed = probe(trial, seedLambda, initialField:=seed, allowHybridRecovery:=True, _
                        acceptedLambda:=current.Lambda, spatialArcRadius:=increment)
                    spatialRadiusSolved = probed
                Else
                    probed = probe(trial, seedLambda, allowMaterialRecovery, _
                        arcFields:=arcFields, initialField:=seed, allowHybridRecovery:=hybridRecovery, acceptedLambda:=current.Lambda)
                End If
                If Not probed And mUsesPostPeakSpatialArc And Not continueByRadius And Not unresolvedMaterial And _
                        mProbeCount < mProbeBudget And Not mSolver.WallTimeExpired Then
                    trial.coordinate = targetCoordinate
                    mSpatialRadiusProbes = mSpatialRadiusProbes + 1
                    probed = probe(trial, seedLambda, initialField:=seed, allowHybridRecovery:=True, _
                        acceptedLambda:=current.Lambda, spatialArcRadius:=increment)
                    spatialRadiusSolved = probed
                End If
            Else
                testInitialSeed = Empty: testInitialLambda = current.Lambda
                TestRecordArcProbe 0, history, left, current, trial, nominal, increment, minimum, trial.coordinate, current.Lambda, testEmptySeed
                probed = probe(trial, current.Lambda, allowMaterialRecovery, _
                    arcFields:=arcFields, allowHybridRecovery:=hybridRecovery, acceptedLambda:=current.Lambda)
            End If
        End If
        lastProbeFailed = Not probed
        testRawProbe = Abs(CLng(probed))
        TestRecordArcProbe 1, history, left, current, trial, nominal, increment, minimum, targetCoordinate, testInitialLambda, testInitialSeed, rawSolved:=testRawProbe, copyTrial:=probed
        lastNoProgress = False: lastLoadUnresolved = False
        changedControl = envelopeRecovered: smoothTrial = False
        If probed And Not envelopeRecovered And Not mUsesEnvelopeControl Then
            If mSolver.CopyRecoveredControl(recoveryProjection) Then
                probed = TryAdoptRecoveredControl(history, current, trial, recoveryProjection, nominal, increment, minimum)
                changedControl = probed
                If probed Then targetCoordinate = trial.coordinate Else mSolver.DiscardStep
            End If
        End If
        If probed And reinforced And Not envelopeRecovered And Not mUsesEnvelopeControl Then
            If Not BeyondMaterialLimit() And IsEnvelopeUnloading(current, trial) Then
                mSolver.DiscardStep
                envelopeRecovered = TryEnvelopeRecovery(history, left, current, trial, nominal, increment, minimum)
                probed = envelopeRecovered: changedControl = envelopeRecovered
                If probed Then targetCoordinate = trial.coordinate Else lastProbeFailed = True
            End If
        End If
        If probed Then
            probed = UpdateTrialCoordinate(trial, current.coordinate)
            If probed And Not envelopeRecovered And Not mUsesEnvelopeControl And _
                    (mSolver.HasPrincipalBoundaries Or mFieldControlChanges > 0 Or hybridRecovery) Then
                probed = SpatialTrialAdvances(history, current)
                If probed And mUsesPostPeakSpatialArc Then
                    Dim arcCheckField() As Double, arcCheckActual() As Double, arcCheckAccepted() As Double
                    mSolver.copyTrial arcCheckField, arcCheckActual: arcCheckAccepted = history(current.historyIndex)
                    If mSolver.SpatialFieldDistance(arcCheckAccepted, arcCheckField) > 3# * (trial.coordinate - current.coordinate) Then
                        If Not unresolvedMaterial Then widerArcRequested = TryExpandArcLocalityStep(history, current, increment, minimum, widerArcStep)
                        probed = False: mProbeDetails = "Пространственный шаг вышел за локальную область псевдодуги."
                    End If
                End If
                If Not probed Then mSolver.DiscardStep
            End If
            lastNoProgress = Not probed
            If probed And Not envelopeRecovered Then
                If mUsesEnvelopeControl Then
                    smoothTrial = (mSolver.IterationCount <= GeomMax(1, mMaxIterations \ 2)) ' Как в адаптивном управлении OpenSees, затраты предыдущего решения ограничивают рост следующего шага.
                ElseIf UsesASDGeometricControl() Then
                    smoothTrial = (mSolver.IterationCount <= GeomMax(1, mMaxIterations \ 2)) ' Малое число итераций разрешает рост численного шага; допуск равновесия сохраняется.
                ElseIf IsMaterialGrowthControl() Then
                    smoothTrial = FitsMaterialGrowthSecant(history, left, current, trial)
                ElseIf mFollowingLocalPeak And Len(mPostPeakControlName) > 0 Then
                    smoothTrial = FitsPostPeakSecant(history, left, current, trial)
                End If
            End If
        End If
        If probed And mUsesTransverseControl And mSolver.HasPrincipalBoundaries And mDesignHistoryIndex > 0 And _
                Not mFollowingLocalPeak And Not unresolvedMaterial Then
            If Not BeyondMaterialLimit() And trial.Lambda > current.Lambda Then
                initialShearRadius = ResolveTransverseTrialRadius(history, left, current, trial)
                If initialShearRadius > 0# Then
                    Dim originalTrial As TBranchPoint, originalField() As Double, originalForces() As Double
                    originalTrial = trial
                    mSolver.copyTrial originalField, originalForces
                    trial.coordinate = targetCoordinate
                    spatialRadiusSolved = TryReplaceTransverseTrial(history, left, current, trial, _
                        initialShearRadius, originalTrial.Lambda, originalField)
                    probed = spatialRadiusSolved
                    If spatialRadiusSolved Then
                        shearTrialOvershot = True: smoothTrial = False
                    ElseIf Not mSolver.WallTimeExpired Then
                        trial = originalTrial
                        probed = mSolver.TryRestoreControlledTrial(mOffset, mDirection, mProjection, targetCoordinate, _
                            trial.Lambda, originalField, mAbsTol, mRelTol)
                        shearTrialOvershot = Not probed
                        If probed Then mProbeDetails = "После отказа дуги подтверждено исходное равновесие среднего сдвига."
                    End If
                End If
            End If
        End If
        Dim atZero As Boolean: atZero = False
        If probed And current.Lambda > 0# And trial.Lambda <= 0# Then
            atZero = TryZeroLoadPoint(history, current, trial)
            If Not atZero Then
                If mSolver.WallTimeExpired Or increment <= minimum Or mProbeCount >= mProbeBudget Then
                    StopSearch "Равновесие на границе выбранного пути не подтверждено.", "Не подтверждена точка " & ChrW$(&H3BB) & " = 0"
                    Exit Sub
                End If
                probed = False: lastProbeFailed = False ' Уменьшаем собственный шаг от последнего принятого поля.
            ElseIf BeyondMaterialLimit() Then
                mSolver.DiscardStep
                probed = False: atZero = False: unresolvedMaterial = True ' Пересечение материала ищется внутри положительной части шага.
                lastProbeFailed = False
            End If
        End If
        TestRecordArcProbe 2, history, left, current, trial, nominal, increment, minimum, targetCoordinate, testInitialLambda, testInitialSeed, _
            rawSolved:=testRawProbe, retained:=Abs(CLng(probed)), smooth:=Abs(CLng(smoothTrial))
        If Not probed Then
            smoothSteps = 0
            TestRecordArcProbe 4, history, left, current, trial, nominal, increment, minimum, targetCoordinate, testInitialLambda, testInitialSeed, rawSolved:=testRawProbe, retained:=0, rejection:=1
            Dim enteredAfterFailure As Boolean, startedPostPeakArc As Boolean
            startedPostPeakArc = False
            If lastProbeFailed And Not unresolvedMaterial And Not mUsesPostPeakSpatialArc And Not mSolver.WallTimeExpired Then
                startedPostPeakArc = TryStartPostPeakSpatialArc(history, left, current, nominal, increment, minimum, _
                    "неудача штатной постпиковой меры после её численного резерва")
            End If
            If shearTrialOvershot Then
                increment = increment * 0.5
                lastProbeFailed = False: lastNoProgress = False: lastLoadUnresolved = False
            ElseIf widerArcRequested Then
                increment = widerArcStep
                lastNoProgress = False: lastLoadUnresolved = False
            ElseIf startedPostPeakArc Then
                lastProbeFailed = False: lastNoProgress = False: lastLoadUnresolved = False
            ElseIf Not unresolvedMaterial And Not UsesASDGeometricControl() Then
                If TryCrossPrincipalCorner(history, left, current, nominal, increment, minimum, enteredAfterFailure) Then
                    lastProbeFailed = False: lastNoProgress = False
                ElseIf enteredAfterFailure Then
                    StopSearch "Материальный переход не удалось завершить с проверенным направлением продолжения."
                    Exit Sub
                Else
                    increment = increment * 0.5
                End If
            Else
                increment = increment * 0.5
            End If
        ElseIf Not mUsesEnvelopeControl And (IsMaterialGrowthControl() Or (mFollowingLocalPeak And Len(mPostPeakControlName) > 0)) And _
                increment > nominal And Not smoothTrial Then
            If BeyondMaterialLimit() Then unresolvedMaterial = True ' Уточнение требует меньшей пробы на прослеженной ветви.
            TestRecordArcProbe 4, history, left, current, trial, nominal, increment, minimum, targetCoordinate, testInitialLambda, testInitialSeed, rawSolved:=testRawProbe, retained:=0, rejection:=2
            mSolver.DiscardStep ' На прежнем размере можно пройти изменение наклона без экстраполяции ветви.
            smoothSteps = 0
            increment = increment * 0.5
        ElseIf atZero Then
            FinishZeroLoadPoint history, current, trial
            Exit Sub
        ElseIf trial.Lambda > maximumLambda Then
            TestRecordArcProbe 4, history, left, current, trial, nominal, increment, minimum, targetCoordinate, testInitialLambda, testInitialSeed, rawSolved:=testRawProbe, retained:=0, rejection:=3
            StopAtSearchBound
            Exit Sub
        ElseIf BeyondMaterialLimit() Then
            TestRecordArcProbe 4, history, left, current, trial, nominal, increment, minimum, targetCoordinate, testInitialLambda, testInitialSeed, rawSolved:=testRawProbe, retained:=0, rejection:=4
            unresolvedMaterial = True ' Смена меры не может пропустить наблюдавшееся пересечение предела материала.
            If ResolveMaterialCrossing(history, current, trial) Then Exit Sub
            smoothSteps = 0
            increment = increment * 0.5
        ' Допуск равновесия не запрещает малое приращение нагрузки при изменении деформации ASD.
        ' Неопределённость и физический максимум по-прежнему проверяются повторными плечами; неизменное поле ограничивает монитор продвижения.
        ElseIf ((changedControl Or mUnverifiedDecline) And Not mUsesEnvelopeControl) Or mFollowingLocalPeak Or _
                (mSolver.HasPrincipalBoundaries And Not mUsesEnvelopeControl And trial.Lambda >= current.Lambda) Or _
                trial.Lambda > current.Lambda + LoadResolution(current.Lambda) Or _
                (mUsesEnvelopeControl And trial.Lambda >= current.Lambda - LoadResolution(current.Lambda)) Then
            designAtTrial = False
            If mDesignHistoryIndex = 0 And current.Lambda < 1# And trial.Lambda >= 1# And mProbeCount + 2 <= mProbeBudget Then
                If Not RepeatDesignTrial(current, trial, targetCoordinate, designAtTrial, changedControl And mSolver.HasPrincipalBoundaries) Then Exit Sub
            End If
            Dim acceptedIncrement As Double: acceptedIncrement = trial.coordinate - current.coordinate
            Dim steelProjection() As Double, steelCoordinate As Double, steelSpacing As Double, steelName As String, selectSteel As Boolean
            selectSteel = False
            If Not mSteelControlSelected And Not mUsesEnvelopeControl And _
                    (Not mFollowingLocalPeak Or mSolver.HasPrincipalBoundaries) Then _
                selectSteel = mSolver.SelectPlasticSteelControl(steelProjection, steelCoordinate, steelSpacing, steelName)
            Dim previousMaterialUse As Double
            If Not mReinforcement Is Nothing Then previousMaterialUse = mSolver.GoverningMaterialUse(True)
            AcceptPoint history, trial
            If mUsesPostPeakSpatialArc Then mPostPeakArcPoints = mPostPeakArcPoints + 1
            If spatialRadiusSolved Then mSpatialRadiusPoints = mSpatialRadiusPoints + 1
            If hybridRecovery Then mHybridRecoveredPoints = mHybridRecoveredPoints + 1
            If designAtTrial And trial.Lambda >= 1# Then mDesignHistoryIndex = trial.historyIndex
            unresolvedMaterial = False
            If changedControl And Not departureRecovered Then mYieldRecoveredPoints = mYieldRecoveredPoints + 1
            If departureRecovered Then mDepartureRecoveredPoints = mDepartureRecoveredPoints + 1
            If Len(mPostPeakControlName) > 0 Then
                If mPostPeakControlPoints = 0 Then mControlName = mPostPeakControlName
                mPostPeakControlPoints = mPostPeakControlPoints + 1
                If increment > nominal Then mPostPeakWidePoints = mPostPeakWidePoints + 1
            End If
            left = current: current = trial
            If shearTrialOvershot And spatialRadiusSolved And Not mUsesPostPeakSpatialArc Then
                continueByRadius = True: mUsesPostPeakSpatialArc = True: mPostPeakArcTried = True
                mPostPeakArcStartIndex = current.historyIndex: mPostPeakArcRevision = -1
                mPostPeakArcReason = "проверенная пространственная длина заменяет избыточный шаг сдвига"
                acceptedIncrement = initialShearRadius: nominal = initialShearRadius
                increment = nominal: minimum = nominal * MIN_STEP_RATIO
            End If
            TestRecordArcProbe 3, history, left, current, trial, nominal, increment, minimum, targetCoordinate, testInitialLambda, testInitialSeed, rawSolved:=testRawProbe, retained:=1, smooth:=Abs(CLng(smoothTrial))
            If mSolver.BuildsCapacityGuide Then
                If mSolver.GoverningMaterialUse(True) >= 0.97 Then
                    StopSearch "Опорная история достигла окрестности материального ограничения."
                    Exit Sub
                End If
            End If
            If TryCompleteNearMaterial(history, left, current, previousMaterialUse) Then Exit Sub
            If TryCompleteFirstPeak(history, current) Then Exit Sub
            If mSearchAccuracy.SmallReboundContinuation Then
                If TryFollowSmallRebound(history) Then Exit Sub
            End If
            Dim beforeTension As Long: beforeTension = current.historyIndex
            If TryTensionAfterRecoveredPeak(history, left, current) Then Exit Sub
            If current.historyIndex > beforeTension Then
                mPostPeakArcRevision = -1
                If Not RefreshPostPeakSpatialArc(history, left, current, nominal, increment, minimum) Then
                    StopSearch "После растягивающего продолжения не восстановлена пространственная мера."
                    Exit Sub
                End If
            End If
            ObserveCompressionGrowth current
            If TryContinueASDCompression(history, left, current) Then Exit Sub
            If IsArray(materialWitness) And mUsesPostPeakSpatialArc Then
                If RefinementArcContracts(history, current, previousMaterialUse, materialWitness) Then
                    StopSearch mIndependentStartReason
                    Exit Sub
                End If
            End If
            If mFollowingLocalPeak Then CheckRecovery current.Lambda
            If mUnverifiedDecline And current.Lambda > mUnverifiedReference + LoadResolution(mUnverifiedReference) Then
                mUnverifiedDecline = False: mRecoveredDips = mRecoveredDips + 1
            End If
            If smoothTrial And (mFollowingLocalPeak Or IsMaterialGrowthControl() Or UsesASDGeometricControl()) Then smoothSteps = smoothSteps + 1 Else smoothSteps = 0
            stepCeiling = nominal
            If mUsesPostPeakSpatialArc Then
                increment = acceptedIncrement
                If smoothSteps >= 2 Then
                    nominal = GeomMax(nominal, increment)
                    minimum = nominal * MIN_STEP_RATIO * MIN_STEP_RATIO
                    stepCeiling = MATERIAL_STEP_GROWTH * nominal
                End If
            ElseIf IsMaterialGrowthControl() Then
                increment = acceptedIncrement ' Доверенный масштаб и следующая цель относятся к фактически принятому полю, а не к прогнозу.
                mMaterialMaximumStep = GeomMax(mMaterialMaximumStep, increment)
                If smoothSteps >= 2 Then
                    If increment > nominal Then mMaterialStepExpansions = mMaterialStepExpansions + 1
                    nominal = GeomMax(nominal, increment) ' Новый доверенный масштаб получен из принятого равновесия с малой ошибкой прогноза.
                    minimum = nominal * MIN_STEP_RATIO * MIN_STEP_RATIO
                    stepCeiling = MATERIAL_STEP_GROWTH * nominal
                End If
            Else
                If smoothSteps >= 2 Then stepCeiling = POST_PEAK_STEP_RATIO * nominal
                If smoothSteps >= 6 Then stepCeiling = POST_PEAK_EXTENDED_RATIO * nominal
            End If
            If UsesASDGeometricControl() And Not mUsesPostPeakSpatialArc And smoothSteps >= 2 Then _
                stepCeiling = GeomMax(nominal, 0.25 * Abs(current.coordinate)) ' Относительный потолок не зависит от размерности выбранной меры.
            If mUsesTransverseControl Then stepCeiling = TRANSVERSE_STEP_RATIO * nominal
            If mUsesEnvelopeControl Then
                stepCeiling = GeomMin(stepCeiling, GeomMax(4# * mEnvelopeResolution, ENVELOPE_MAXIMUM_STEP_RATIO * current.coordinate))
                minimum = 2# * mEnvelopeResolution ' Растущий номинальный шаг не запрещает последующее уточнение до действительного разрешения H.
            End If
            If increment > stepCeiling Then increment = stepCeiling
            If mUsesPostPeakSpatialArc And mSolver.HasPrincipalBoundaries And Not smoothTrial Then
                Dim arcIterationTarget As Long, arcIterationRatio As Double
                arcIterationTarget = GeomMax(1, mMaxIterations \ 2) ' Используется существующий порог лёгкого шага, без отдельной пользовательской настройки.
                arcIterationRatio = CDbl(arcIterationTarget) / GeomMax(1, mSolver.IterationCount)
                increment = GeomMax(minimum, GeomMin(stepCeiling, increment * GeomMax(0.5, GeomMin(1#, arcIterationRatio)))) ' Трудное равновесие уменьшает следующую цель; полный силовой допуск и история сохраняются.
            ElseIf (IsMaterialGrowthControl() Or UsesASDGeometricControl()) And smoothSteps >= 2 Then
                increment = GeomMin(stepCeiling, increment * MATERIAL_STEP_GROWTH)
            ElseIf increment < stepCeiling / STEP_GROWTH Then
                increment = increment * STEP_GROWTH
            End If
            If selectSteel Then
                mUsesPostPeakSpatialArc = False
                mProjection = steelProjection: mSteelControlProjection = steelProjection: mControlName = steelName
                mSteelControlSelected = True: mUsesFieldControl = True: mUsesTransverseControl = False: mUsesYieldControl = False
                mBranchTangentControl = False: mFieldControlChanges = mFieldControlChanges + 1
                left.coordinate = steelCoordinate - steelSpacing: current.coordinate = steelCoordinate
                nominal = steelSpacing: increment = 0.5 * steelSpacing: minimum = increment * MIN_STEP_RATIO
                smoothSteps = 0 ' Масштаб взят из двух действительно принятых состояний, а не назначен по размеру сечения.
            End If
            If ExplorationStagnates(current) Then
                StopSearch mProgressGuard.reason
                Exit Sub
            End If
        ElseIf trial.Lambda < current.Lambda - LoadResolution(current.Lambda) Or _
                (mSolver.HasPrincipalBoundaries And Not mUsesEnvelopeControl And trial.Lambda < current.Lambda) Then
            Dim declinedField() As Double, declinedResultants() As Double
            If reinforced And (mUsesTransverseControl Or mUsesFieldControl Or UsesASDGeometricControl()) Then mSolver.copyTrial declinedField, declinedResultants
            mIncomingShoulderUncertainty = 0#
            If mSearchAccuracy.UsesDirectShearContinuation And Not mSearchAccuracy.StopAfterFirstPeak And _
                    mSolver.HasPrincipalBoundaries And Not mUsesEnvelopeControl Then
                Dim shoulderUncertainty As Double
                If mSolver.TrialLambdaUncertainty(mAbsTol, mRelTol, shoulderUncertainty) Then _
                    mIncomingShoulderUncertainty = shoulderUncertainty
            End If
            mSolver.DiscardStep
            If mCanFollowSphereTurn Then
                If TryFollowSpatialTurn(history, current, trial, declinedField) Then Exit Sub
            End If
            If current.Lambda - trial.Lambda <= LoadResolution(current.Lambda) Then
                If TryReducedCompressionAfterDecline(history, left, current) Then Exit Sub
            End If
            ' Допустимая проба опорного спада проверяется повторно по фактической истории целевой квадратуры.
            If mSolver.BuildsCapacityGuide And (mLocalPeak > 0# Or Not mSolver.ConfirmsFirstGuidePeak) And _
                (mUsesTransverseControl Or mUsesFieldControl Or UsesASDGeometricControl()) Then GoTo ContinueUnverifiedDecline
            If reinforced Then
                If Not mSearchAccuracy.BiaxialShearTurn Or (mDesignHistoryIndex > 0 And trial.Lambda > 0#) Then
                    If TryFollowFirstSpatialDecline(history) Then Exit Sub
                End If
            End If
            Dim peakVerified As Boolean
            peakVerified = VerifyPeak(history, left, current, trial, reinforced, declinedField)
            If RequestWholeFieldPeak(peakVerified, history) Then Exit Sub
            If peakVerified Then
                If mProvisionalPeakOutgrown Then Exit Sub
                If mFirstPeakDropReached Then Exit Sub
                If Not reinforced Then Exit Sub
                ResumeAfterLocalPeak history, current, trial
                If TryCompleteFirstPeak(history, current) Then Exit Sub
                increment = nominal * 0.25
                minimum = increment * MIN_STEP_RATIO
                Dim preShearIndex As Long: preShearIndex = current.historyIndex
                If TryContinueRefinedShear(history, left, current) Then Exit Sub
                If mRefinesTransversePeak Then
                    If current.historyIndex > preShearIndex Then

                        mPeakVerificationDetails = mPeakVerificationDetails & " | Приняты строгие нисходящие поля, поиск материала продолжается."
                    End If
                    mSolver.EnableLocalPrincipalSeedRecovery
                End If
                Dim triedArcBeforePeak As Boolean: triedArcBeforePeak = mPostPeakArcTried
                If TryStartPostPeakSpatialArc(history, left, current, nominal, increment, minimum, _
                        "продолжение после подтверждённого максимума ASD") Then
                    lastProbeFailed = False: lastNoProgress = False: lastLoadUnresolved = False: smoothSteps = 0
                Else
                    mPostPeakArcTried = triedArcBeforePeak ' Неприменимая ранняя проба не расходует резерв штатного продолжения.
                End If
            Else
ContinueUnverifiedDecline:
                If mSpatialPeakAttempted Then
                    StopSearch "Не подтверждены две пространственные проверки первого пика и спада."
                    Exit Sub
                End If
                If Not mSolver.ReplayAcceptedFields(history, current.historyIndex) Then
                    StopSearch "Не удалось восстановить историю возрастающей ветви."
                    Exit Sub
                End If
                If reinforced And (mUsesTransverseControl Or mUsesFieldControl Or UsesASDGeometricControl()) Then
                    Dim repeatSeed As Variant: repeatSeed = declinedField
                    If probe(trial, trial.Lambda, initialField:=repeatSeed, acceptedLambda:=current.Lambda) Then
                        If UpdateTrialCoordinate(trial, current.coordinate) And Not BeyondMaterialLimit() And trial.Lambda > 0# Then
                            Dim advances As Boolean: advances = True
                            If Not mUsesEnvelopeControl And (mSolver.HasPrincipalBoundaries Or mFieldControlChanges > 0) Then _
                                advances = SpatialTrialAdvances(history, current)
                            If advances Then
                                mUnverifiedDecline = True: mUnverifiedReference = mBestLambda
                                mUnverifiedDips = mUnverifiedDips + 1
                                AcceptPoint history, trial
                                left = current: current = trial
                                If ExplorationStagnates(current) Then
                                    StopSearch mProgressGuard.reason
                                    Exit Sub
                                End If
                            Else
                                mSolver.DiscardStep: increment = increment * 0.5
                            End If
                        Else
                            mSolver.DiscardStep: increment = increment * 0.5
                        End If
                    Else
                        lastProbeFailed = True
                        increment = increment * 0.5
                    End If
                Else
                    increment = increment * 0.5
                End If
            End If
        Else
            TestRecordArcProbe 4, history, left, current, trial, nominal, increment, minimum, targetCoordinate, testInitialLambda, testInitialSeed, rawSolved:=testRawProbe, retained:=0, rejection:=6
            lastLoadUnresolved = True ' Дальнейшее деление уже сошедшегося шага не делает малое изменение lambda различимым.
            mSolver.DiscardStep
            increment = increment * 0.5
        End If
    Next attempt
    If mProbeCount >= mProbeBudget Then
        StopSearch "Исчерпан общий лимит проб деформационного продолжения и проверки максимума."
    Else
        StopSearch "Деформационное продолжение остановилось до подтверждения физического предела."
    End If
End Sub

' Выбирает H сразу при различимом росте в последних двух принятых состояниях; без такой пары сохраняет выбранную геометрическую меру.
' Начальный масштаб и дальнейшая адаптация относятся к численному продолжению, не расширяют допустимую область материалов.
Private Sub SelectInitialEnvelopeControl(ByRef left As TBranchPoint, ByRef current As TBranchPoint, ByVal previousLambda As Double, _
        ByRef nominal As Double, ByRef increment As Double, ByRef minimum As Double)
    If Not mReinforcement Is Nothing Then
        If mReinforcement.HasSteel Then Exit Sub ' Между изменениями бетона сталь может воспринимать нагрузку при практически постоянном H; начальная геометрическая мера сохраняется.
    End If
    Dim field() As Double, before As Double, after As Double, baseline As Double, resolution As Double
    If Not mSolver.TryAcceptedEnvelopeSegment(field, before, after) Then Exit Sub
    If Not mSolver.TryEnvelopeControlState(mOffset, mDirection, current.Lambda, mAbsTol, mRelTol, baseline, resolution) Then Exit Sub
    If after <> baseline Or baseline <= 0# Or after - before <= 2# * resolution Then Exit Sub
    left.historyIndex = current.historyIndex - 1: left.coordinate = before: left.Lambda = previousLambda
    If Not mTrace Is Nothing Then
        Dim fraction As Double
        mTrace.ReadPoint left.historyIndex, fraction, left.Lambda
    End If
    current.coordinate = after
    nominal = GeomMax(after - before, GeomMax(8# * resolution, ENVELOPE_INITIAL_STEP_RATIO * baseline))
    increment = GeomMin(0.5 * nominal, GeomMax(4# * resolution, ENVELOPE_MAXIMUM_STEP_RATIO * baseline))
    minimum = 2# * resolution: mEnvelopeResolution = resolution
    mUsesEnvelopeControl = True: mUsesTransverseControl = False: mUsesFieldControl = True
    mMaterialGrowthActive = True: mEnvelopeLastIncrement = after - before
    mControlName = "материальная координата H огибающих"
End Sub

' Возвращает геометрическое управление после неразличимого роста H, не принимая отвергнутую пробу и не меняя нагрузочную траекторию.
' Направление задают последние принятые поля; масштаб берётся из ближайшего различимого участка той же истории.
Private Function TryLeaveEnvelopeControl(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint, _
        ByRef nominal As Double, ByRef increment As Double, ByRef minimum As Double) As Boolean
    If Not mUsesEnvelopeControl Or current.historyIndex < 2 Or current.historyIndex <> history.count Then Exit Function
    If mEnvelopeDepartureRevision = mSolver.acceptedRevision Then Exit Function
    Dim previous() As Double, accepted() As Double, movement() As Double, projection() As Double, coordinate As Double, spacing As Double
    previous = history.item(current.historyIndex - 1): accepted = history.item(current.historyIndex)
    ReDim movement(1 To UBound(accepted))
    Dim degree As Long
    For degree = 1 To mSolver.PhysicalDegreeCount: movement(degree) = accepted(degree) - previous(degree): Next degree
    If Not mSolver.SelectSpatialDirectionControl(previous, accepted, movement, projection, coordinate, spacing) Then Exit Function
    If spacing <= 0# Then Exit Function
    Dim reference() As Double, index As Long, fraction As Double, factor As Double
    If Not mTrace Is Nothing Then
        For index = current.historyIndex - 1 To 1 Step -1
            mTrace.ReadPoint index, fraction, factor
            If fraction <> 1# Then Exit For
            If Abs(current.Lambda - factor) > 8# * LoadResolution(current.Lambda) Then
                reference = history.item(index): spacing = GeomMax(spacing, mSolver.SpatialFieldDistance(reference, accepted))
                Exit For
            End If
        Next index
    End If
    mProjection = projection: current.coordinate = coordinate
    left.historyIndex = current.historyIndex - 1: left.coordinate = CoordinateOf(previous)
    If Not mTrace Is Nothing Then mTrace.ReadPoint left.historyIndex, fraction, left.Lambda
    nominal = spacing: increment = 0.5 * nominal: minimum = increment * MIN_STEP_RATIO
    mUsesEnvelopeControl = False: mUsesYieldControl = False: mUsesFieldControl = True: mUsesTransverseControl = False
    mBranchTangentControl = False: mMaterialGrowthActive = False: Erase mMaterialGrowthProjection
    mHasCornerReference = False: mHasCornerProbe = False: Erase mCornerProbe
    mFailedProbeRevision = -1: mLastHybridRevision = -1: Erase mFailedProbeProjection: Erase mLastHybridProjection
    mLastHybridTarget = 0#: mFailedProbeTarget = 0#: mFailedProbeCode = rcNone
    mPostPeakControlName = vbNullString: mControlName = "пространственная секущая после остановки H"
    mEnvelopeDepartures = mEnvelopeDepartures + 1: mEnvelopeDepartureRevision = mSolver.acceptedRevision
    mFieldControlChanges = mFieldControlChanges + 1: mLastFieldControlRevision = mSolver.acceptedRevision
    TryLeaveEnvelopeControl = True
End Function

' Проверяет один материальный резерв после выхода из H либо исчерпания его проб на той же принятой ревизии.
' Использует только прошлую нагрузочно различимую секущую; новую меру и поле принимает общий путь CopyRecoveredControl, а не эта проба.
Private Function TryRecoverEnvelopeDeparture(ByVal history As Collection, ByRef current As TBranchPoint, _
        ByRef trial As TBranchPoint) As Boolean
    If mUsesEnvelopeControl Then Exit Function
    If mEnvelopeDepartureRevision <> mSolver.acceptedRevision Then
        If mEnvelopeAttemptRevision <> mSolver.acceptedRevision Or mEnvelopeAttemptsAtRevision < YIELD_RECOVERY_LIMIT Then Exit Function ' Неудачные H-пробы также завершают этот способ продолжения, не меняя принятую историю.
    End If
    If mDepartureRecoveryRevision = mSolver.acceptedRevision Or mProbeCount >= mProbeBudget Then Exit Function
    If history Is Nothing Or mTrace Is Nothing Then Exit Function
    If current.historyIndex < 2 Or current.historyIndex <> history.count Or mTrace.count <> history.count Then Exit Function
    Dim previous() As Double, accepted() As Double, movement() As Double, projection() As Double
    previous = history(current.historyIndex - 1): accepted = history(current.historyIndex)
    ReDim movement(1 To UBound(accepted))
    Dim i As Long, index As Long, referenceIndex As Long, fraction As Double, factor As Double
    For i = 1 To mSolver.PhysicalDegreeCount: movement(i) = accepted(i) - previous(i): Next i
    Dim coordinate As Double, spacing As Double, reference() As Double, referenceCoordinate As Double
    If Not mSolver.SelectSpatialDirectionControl(previous, accepted, movement, projection, coordinate, spacing) Then Exit Function
    For index = current.historyIndex - 1 To 1 Step -1
        mTrace.ReadPoint index, fraction, factor
        If fraction <> 1# Then Exit For
        If Abs(current.Lambda - factor) > 8# * LoadResolution(current.Lambda) Then
            reference = history(index): spacing = GeomMax(spacing, mSolver.SpatialFieldDistance(reference, accepted)) ' Масштаб совпадает с выходом из H и не задаёт физический предел.
            Exit For
        End If
    Next index
    referenceIndex = current.historyIndex - 1
    For index = current.historyIndex - 1 To 1 Step -1
        mTrace.ReadPoint index, fraction, factor
        If fraction = 1# And current.Lambda - factor > 8# * LoadResolution(current.Lambda) Then
            reference = history(index): referenceCoordinate = 0#
            For i = 1 To mSolver.PhysicalDegreeCount: referenceCoordinate = referenceCoordinate + projection(i) * reference(i): Next i
            If coordinate > referenceCoordinate Then referenceIndex = index: Exit For
        End If
    Next index
    reference = history(referenceIndex): referenceCoordinate = 0#
    mTrace.ReadPoint referenceIndex, fraction, factor
    If fraction <> 1# Then Exit Function
    For i = 1 To mSolver.PhysicalDegreeCount: referenceCoordinate = referenceCoordinate + projection(i) * reference(i): Next i
    trial.coordinate = coordinate + spacing
    If coordinate <= referenceCoordinate Or trial.coordinate <= coordinate Then Exit Function
    Dim ratio As Double, seed() As Double, prediction As Variant, initialLambda As Double
    ratio = (trial.coordinate - coordinate) / (coordinate - referenceCoordinate): seed = accepted
    For i = 1 To mSolver.PhysicalDegreeCount: seed(i) = accepted(i) + ratio * (accepted(i) - reference(i)): Next i
    initialLambda = current.Lambda + ratio * (current.Lambda - factor): prediction = seed ' Служебные множители связей сохраняются из принятого поля.
    Dim originalProjection() As Double, recoveredProjection() As Double, solved As Boolean
    originalProjection = mProjection
    mDepartureRecoveryRevision = mSolver.acceptedRevision: mDepartureRecoveryProbes = mDepartureRecoveryProbes + 1
    Dim errorNumber As Long, errorSource As String, errorText As String
    On Error GoTo RestoreAfterError
    mProjection = projection
    solved = probe(trial, initialLambda, initialField:=prediction, allowHybridRecovery:=True, _
        acceptedLambda:=current.Lambda, robustDeparture:=True)
    mProjection = originalProjection
    If Not solved Then Exit Function
    If Not mSolver.CopyRecoveredControl(recoveredProjection) Then
        mSolver.DiscardStep
        mProbeDetails = "Материальный резерв после остановки H не предоставил новую подтверждённую меру управления."
        Exit Function
    End If
    TryRecoverEnvelopeDeparture = True ' Сталь, направление, диапазон lambda и принятие новой меры проверяет общий путь контроллера.
    Exit Function
RestoreAfterError:
    errorNumber = Err.number: errorSource = Err.source: errorText = Err.description
    mProjection = originalProjection
    Err.Raise errorNumber, errorSource, errorText
End Function

' Выбирает ближайшую принятую секущую с различимой нагрузкой, сохраняя все промежуточные состояния материала.
' Запас восьми разрешений нагрузки не позволяет первому полушагу заведомо затеряться в её погрешности.
Private Sub SelectInitialAnchor(ByVal history As Collection, ByRef current As TBranchPoint, ByRef left As TBranchPoint)
    If mTrace Is Nothing Then Exit Sub
    If mTrace.count <> history.count Then Exit Sub
    If current.Lambda - left.Lambda > 8# * LoadResolution(current.Lambda) Then Exit Sub
    Dim index As Long, fraction As Double, factor As Double
    For index = current.historyIndex - 1 To 1 Step -1
        mTrace.ReadPoint index, fraction, factor
        If fraction <> 1# Or factor >= current.Lambda Then Exit Sub
        If current.Lambda - factor > 8# * LoadResolution(current.Lambda) Then
            left.historyIndex = index: left.Lambda = factor
            Exit Sub
        End If
    Next index
End Sub

' Готовит начальное приближение из собственных полей либо касательной принятого материального перехода без изменения истории.
' Секущая использует механические координаты; касательная полной системы прогнозирует также вспомогательные множители связей.
Private Function PrepareSecantSeed(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint, _
        ByVal target As Double, ByRef seed As Variant, ByRef factor As Double) As Boolean
    If KeepsASDGradientControl() And Not mUsesFieldControl Then Exit Function ' Явная линейная мера допускает секущий прогноз; нелинейная материальная мера сохраняет собственную касательную. Равновесие и направление проверяются полностью.
    If Not mUsesEnvelopeControl And mEnvelopeDepartureRevision = mSolver.acceptedRevision Then Exit Function
    If left.historyIndex < 1 Or left.historyIndex >= current.historyIndex Or current.historyIndex <> history.count Then Exit Function
    Dim previous() As Double, accepted() As Double, field() As Double, oldControl As Double, control As Double, ratio As Double, i As Long
    previous = history(left.historyIndex): accepted = history(current.historyIndex)
    If mHasCornerReference And mCornerReferenceRevision = mSolver.acceptedRevision Then
        If mHasCornerProbe And target = mCornerProbeCoordinate Then
            seed = mCornerProbe: factor = mCornerProbeLambda
            mCornerProbeSeeds = mCornerProbeSeeds + 1
            PrepareSecantSeed = True: Exit Function
        End If
        control = CoordinateOf(accepted)
        Dim rate As Double
        For i = 1 To mSolver.PhysicalDegreeCount: rate = rate + mProjection(i) * mCornerDirection(i): Next i
        If target <= control Or rate <= 0# Then Exit Function
        ratio = (target - control) / rate: field = accepted
        For i = 1 To UBound(field): field(i) = accepted(i) + ratio * mCornerDirection(i): Next i ' Вспомогательные множители прогнозируются из полной касательной, не из материальных деформаций.
        seed = field: factor = current.Lambda + ratio * mCornerLambdaDirection
        PrepareSecantSeed = True
        Exit Function
    End If
    Dim previousLambda As Double: previousLambda = left.Lambda
    If Not mTrace Is Nothing Then
        Dim fraction As Double
        previous = history(current.historyIndex - 1)
        mTrace.ReadPoint current.historyIndex - 1, fraction, previousLambda
        If fraction <> 1# Then Exit Function
    End If
    If mUsesEnvelopeControl Then
        If Not mSolver.TryAcceptedEnvelopeSegment(previous, oldControl, control) Then Exit Function
    Else
        oldControl = CoordinateOf(previous): control = CoordinateOf(accepted)
    End If
    If control <= oldControl Or target <= control Then Exit Function
    ratio = (target - control) / (control - oldControl)
    field = accepted
    For i = 1 To mSolver.PhysicalDegreeCount: field(i) = accepted(i) + ratio * (accepted(i) - previous(i)): Next i
    seed = field: factor = current.Lambda + ratio * (current.Lambda - previousLambda)
    PrepareSecantSeed = True
End Function


' Повторно решает заданную цель плеча с прогнозом из допустимых полей того же оператора.
' Если прогноз не сошёлся, исходное начальное приближение проверяется от неизменной принятой истории.
Private Function ProbeShoulderWithPrediction(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef middle As TBranchPoint, ByRef right As TBranchPoint, ByRef point As TBranchPoint, _
        ByVal previousLambda As Double, ByVal keepRight As Boolean, ByVal toleranceScale As Double) As Boolean
    Dim seed As Variant, predictedLambda As Double, target As Double: target = point.coordinate
    If PrepareShoulderFieldPrediction(history, left, middle, right, target, seed, predictedLambda) Then
        mShoulderFieldPredictions = mShoulderFieldPredictions + 1
        If probe(point, predictedLambda, keepYieldControl:=keepRight, initialField:=seed, _
                allowHybridRecovery:=(toleranceScale < 1# And mSolver.SupportsHybridRecovery), _
                acceptedLambda:=previousLambda, equilibriumScale:=toleranceScale) Then
            ProbeShoulderWithPrediction = True: Exit Function
        End If
        mSolver.DiscardStep: point.coordinate = target
        mShoulderPredictionFallbacks = mShoulderPredictionFallbacks + 1
        If mProbeCount < mProbeBudget Then mShoulderProbes = mShoulderProbes + 1
    End If
    ProbeShoulderWithPrediction = probe(point, previousLambda, keepYieldControl:=keepRight, _
        allowHybridRecovery:=(toleranceScale < 1# And mSolver.SupportsHybridRecovery), _
        acceptedLambda:=previousLambda, equilibriumScale:=toleranceScale)
End Function

' Интерполирует только собственные принятые поля в пределах известного линейного деформационного интервала ASD.
' Материальные состояния не копируются; нелинейная мера H и неизвестное правое поле сохраняют штатный старт.
Private Function PrepareShoulderFieldPrediction(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef middle As TBranchPoint, ByRef right As TBranchPoint, ByVal target As Double, _
        ByRef seed As Variant, ByRef factor As Double) As Boolean
    If mUsesEnvelopeControl Or Not mSolver.HasPrincipalBoundaries Then Exit Function
    Dim first As TBranchPoint, last As TBranchPoint
    If target <= middle.coordinate Then
        first = left: last = middle
    Else
        first = middle: last = right
    End If
    If first.historyIndex < 1 Or last.historyIndex > history.count Or last.historyIndex <= first.historyIndex Then Exit Function
    Dim before() As Double, after() As Double, field() As Double, low As Double, high As Double, ratio As Double
    before = history(first.historyIndex): after = history(last.historyIndex)
    If UBound(before) <> UBound(after) Then Exit Function
    low = CoordinateOf(before): high = CoordinateOf(after)
    If high <= low Or target < low Or target > high Then Exit Function
    ratio = (target - low) / (high - low) ' Только интерполяция: прогноз не выходит за два известных допустимых поля.
    factor = first.Lambda + ratio * (last.Lambda - first.Lambda)
    If factor <= 0# Then Exit Function
    Dim degree As Long: field = before
    For degree = 1 To UBound(field): field(degree) = before(degree) + ratio * (after(degree) - before(degree)): Next degree
    seed = field: PrepareShoulderFieldPrediction = True
End Function

' Продолжает от уже проверенного правого плеча. Последняя уточняющая
' проходка завершилась именно в этом материальном состоянии.
Private Sub ResumeAfterLocalPeak(ByRef history As Collection, ByRef current As TBranchPoint, ByRef right As TBranchPoint)
    mLocalPeak = mPeak.Lambda: mLocalPeakAccuracy = mPeakAccuracy
    mHasPeak = False: mFollowingLocalPeak = True
    Set history = mLimitFields
    Set mCurrentFields = history
    Set mTrace = mLimitTrace: Set mLimitTrace = Nothing
    mCurrentResultants = mLimitResultants
    Set mLimitFields = Nothing: Erase mLimitResultants
    current = right
    mReusedRightPoints = mReusedRightPoints + current.historyIndex - mPeak.historyIndex
End Sub

' Передаёт завершённый допустимый путь через общий интерфейс, сохраняя независимость снимка от решателя.
Friend Sub ReportAcceptedProgress()
    NotifyProgress
End Sub

' Возвращает независимую числовую копию принятого пути; незавершённый путь не становится предельным НДС.
Friend Property Get AcceptedFields() As Collection
    Dim source As Collection
    If mHasPeak Or mMaterialPoint > 0 Then Set source = mLimitFields Else Set source = mCurrentFields
    If Not mReachedFields Is Nothing Then Set source = mReachedFields
    If TurnProvidesLowerBound() Then Set source = mTurnFields
    If source Is Nothing Then Exit Property
    Dim result As New Collection, i As Long, field() As Double
    For i = 1 To source.count: field = source(i): result.Add field: Next i
    Set AcceptedFields = result
End Property

' Один раз выбирает другую меру, если после подтверждённого спада
' численная проба потребовала шаг ниже минимального. Сохраняет принятое
' поле, историю и одностороннюю материальную касательную.
Private Function TryChangePostPeakControl(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint, ByRef nominal As Double, ByRef increment As Double, ByRef minimum As Double, _
        ByVal stalledOnCoordinate As Boolean) As Boolean
    If Len(mPostPeakControlName) > 0 Or Not mFollowingLocalPeak Or Not mUsesYieldControl Then Exit Function
    If history.count < 3 Or current.historyIndex <> history.count Or left.historyIndex <> history.count - 1 Then Exit Function
    Dim Code As EResultCode: Code = mSolver.ResultMeta.ResultCode
    If Not stalledOnCoordinate And Code <> rcNumericalFailure And Code <> rcSingularTangent Then Exit Function

    Dim oldest() As Double, previous() As Double, currentField() As Double, accepted() As Double
    oldest = history(history.count - 2): previous = history(left.historyIndex): currentField = history(current.historyIndex)
    mSolver.CopyAccepted accepted
    Dim alternate() As Double, currentCoordinate As Double, currentSpacing As Double, name As String
    If Not mSolver.SelectDeformationControl(previous, currentField, alternate, currentCoordinate, currentSpacing, name) Then Exit Function
    Dim i As Long, oldestCoordinate As Double, previousCoordinate As Double
    For i = 1 To UBound(alternate)
        If currentField(i) <> accepted(i) Then Exit Function
        previousCoordinate = previousCoordinate + alternate(i) * previous(i)
        oldestCoordinate = oldestCoordinate + alternate(i) * oldest(i)
    Next i
    Dim spacing As Double: spacing = GeomMin(currentCoordinate - previousCoordinate, previousCoordinate - oldestCoordinate)
    If spacing <= 0# Or currentCoordinate + 0.5 * spacing <= currentCoordinate Then Exit Function

    mProjection = alternate: mPostPeakControlName = name
    mUsesTransverseControl = False: mUsesFieldControl = False
    left.coordinate = previousCoordinate: current.coordinate = currentCoordinate
    nominal = spacing: increment = 0.5 * spacing: minimum = increment * MIN_STEP_RATIO
    TryChangePostPeakControl = True
End Function

' Меняет параметризацию после численного отказа до локального максимума или на неподтверждённом спаде нагрузки.
' Последняя отвергнутая поправка не принимается; новая цель решается из полной неизменной истории.
' На одну ревизию принятой истории разрешена одна смена; все пробы входят в общий бюджет.
Private Function TryChangeStalledFieldControl(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint, ByRef nominal As Double, ByRef increment As Double, ByRef minimum As Double) As Boolean
    If mLastFieldControlRevision = mSolver.acceptedRevision Then Exit Function
    If mFollowingLocalPeak Then Exit Function
    If Not mSolver.UsesSpatialHistory Or history.count < 2 Or current.historyIndex <> history.count Then Exit Function
    Dim Code As EResultCode: Code = mSolver.ResultMeta.ResultCode
    If Code <> rcNumericalFailure And Code <> rcSingularTangent Then Exit Function
    Dim previous() As Double, accepted() As Double, alternate() As Double, coordinate As Double, spacing As Double, name As String
    previous = history(history.count - 1): accepted = history(history.count)
    If Not mSolver.SelectRejectedDeformationControl(previous, accepted, alternate, coordinate, spacing, name) Then Exit Function
    If spacing <= 0# Or coordinate + 0.5 * spacing <= coordinate Then Exit Function
    mProjection = alternate: mControlName = name
    mUsesTransverseControl = False: mUsesFieldControl = True: mUsesYieldControl = False
    mBranchTangentControl = False
    mFieldControlChanges = mFieldControlChanges + 1
    mLastFieldControlRevision = mSolver.acceptedRevision
    left.historyIndex = history.count - 1: left.coordinate = coordinate - spacing
    If Not mTrace Is Nothing Then
        Dim fraction As Double
        mTrace.ReadPoint left.historyIndex, fraction, left.Lambda
    End If
    current.coordinate = coordinate
    nominal = spacing: increment = 0.5 * spacing: minimum = increment * MIN_STEP_RATIO
    TryChangeStalledFieldControl = True
End Function

' Запрашивает один повтор конкретной цели для неизменной истории и проекции после исчерпания деления.
' Если сошедшийся меньший шаг не различает нагрузку, повторяет только ранее численно отвергнутую большую цель.
' Условия равновесия, направления и материала проверяются обычной приёмкой; неуточнённый предел стали не обходится.
Private Function PrepareHybridRecovery(ByVal lastProbeFailed As Boolean, ByVal lastLoadUnresolved As Boolean, _
        ByVal acceptedCoordinate As Double, ByRef increment As Double) As Boolean
    If Not mSolver.SupportsHybridRecovery Then Exit Function
    Dim Code As EResultCode, target As Double, sameProjection As Boolean, i As Long
    If lastProbeFailed Then
        Code = mSolver.ResultMeta.ResultCode
        target = acceptedCoordinate + 2# * increment
    ElseIf lastLoadUnresolved Then
        If mFailedProbeRevision <> mSolver.acceptedRevision Then Exit Function
        If mFailedProbeTarget <= acceptedCoordinate + 2# * increment Then Exit Function
        For i = 1 To UBound(mProjection)
            If mFailedProbeProjection(i) <> mProjection(i) Then Exit Function
        Next i
        Code = mFailedProbeCode: target = mFailedProbeTarget
    Else
        Exit Function
    End If
    If Code <> rcNumericalFailure And Code <> rcSingularTangent Then Exit Function
    If target <= acceptedCoordinate Then Exit Function
    If mLastHybridRevision = mSolver.acceptedRevision Then
        sameProjection = True
        For i = 1 To UBound(mProjection)
            If mLastHybridProjection(i) <> mProjection(i) Then sameProjection = False: Exit For
        Next i
        If sameProjection And target = mLastHybridTarget Then Exit Function ' Другая правая часть задаёт другую задачу, даже при той же истории и проекции.
    End If
    mLastHybridRevision = mSolver.acceptedRevision: mLastHybridProjection = mProjection
    mLastHybridTarget = target
    mHybridRecoveryProbes = mHybridRecoveryProbes + 1
    If lastLoadUnresolved Then mUnresolvedLoadRetries = mUnresolvedLoadRetries + 1
    increment = target - acceptedCoordinate ' Возвращается конкретная отвергнутая цель, новая экстраполяция нагрузки не вводится.
    PrepareHybridRecovery = True
End Function

' Сравнивает приращения на двух соседних шагах одной нисходящей ветви.
' Не меняет ни поля, ни историю. Рост шага возможен при устойчивых
' наклонах нагрузки и механического поля.
Private Function FitsPostPeakSecant(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint, ByRef trial As TBranchPoint) As Boolean
    If left.historyIndex <> current.historyIndex - 1 Then Exit Function
    Dim spacing As Double: spacing = current.coordinate - left.coordinate
    If spacing <= 0# Or trial.Lambda <= 0# Then Exit Function
    Dim ratio As Double: ratio = (trial.coordinate - current.coordinate) / spacing
    Dim loadChange As Double: loadChange = ratio * (current.Lambda - left.Lambda)
    If loadChange >= -LoadResolution(current.Lambda) Then Exit Function
    If Abs(trial.Lambda - current.Lambda - loadChange) > Abs(loadChange) * POST_PEAK_SECANT_TOLERANCE Then Exit Function

    Dim previous() As Double, accepted() As Double, field() As Double, resultants() As Double
    previous = history(left.historyIndex): accepted = history(current.historyIndex)
    mSolver.copyTrial field, resultants
    FitsPostPeakSecant = FitsMechanicalSecant(previous, accepted, field, mSolver.PhysicalDegreeCount, ratio)
End Function

' Разрешает геометрическую адаптацию ASD при неизменной осевой, изгибной или крутильной мере.
' Материальные, сдвиговые и заменённые проекции сохраняют свои контроллеры.
Private Function UsesASDGeometricControl() As Boolean
    UsesASDGeometricControl = mSolver.HasPrincipalBoundaries And Not mUsesEnvelopeControl And _
        Not mUsesYieldControl And Not mUsesTransverseControl And (Not mUsesFieldControl Or UsesPlasticSteelControl() Or mUsesPostPeakSpatialArc)
End Function


' Сохраняет адаптацию только пока используется выбранная линейная деформация стали; другая смена меры прекращает этот режим.
Private Function UsesPlasticSteelControl() As Boolean
    If Not mSteelControlSelected Then Exit Function
    Dim degree As Long
    For degree = 1 To UBound(mProjection)
        If mProjection(degree) <> mSteelControlProjection(degree) Then Exit Function
    Next degree
    UsesPlasticSteelControl = True
End Function

' Разрешает адаптацию только для той же точной пространственной меры, установленной проверенным CDP-переходом.
' Смена меры автоматически прекращает этот режим; принятые состояния материала здесь не кэшируются.
Private Function IsMaterialGrowthControl() As Boolean
    If mUsesEnvelopeControl Then IsMaterialGrowthControl = True: Exit Function
    If Not mMaterialGrowthActive Or Not mUsesFieldControl Then Exit Function
    Dim i As Long
    For i = 1 To UBound(mProjection)
        If mProjection(i) <> mMaterialGrowthProjection(i) Then Exit Function
    Next i
    IsMaterialGrowthControl = True
End Function

' Проверяет прогноз принятой секущей по тензорной метрике трёх станций и множителю нагрузки.
' Неразличимое изменение lambda не препятствует росту шага; это проверка прогноза, а не ослабление силового равновесия.
Private Function FitsMaterialGrowthSecant(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint, ByRef trial As TBranchPoint) As Boolean
    If left.historyIndex <> current.historyIndex - 1 Or trial.Lambda <= 0# Then Exit Function
    Dim spacing As Double: spacing = current.coordinate - left.coordinate
    If spacing <= 0# Then Exit Function
    Dim ratio As Double: ratio = (trial.coordinate - current.coordinate) / spacing
    If ratio <= 0# Then Exit Function
    Dim predictedLoad As Double: predictedLoad = ratio * (current.Lambda - left.Lambda)
    If Abs(trial.Lambda - current.Lambda - predictedLoad) > _
            GeomMax(Abs(predictedLoad) * POST_PEAK_SECANT_TOLERANCE, LoadResolution(current.Lambda)) Then Exit Function
    Dim previous() As Double, accepted() As Double, field() As Double, predicted() As Double, resultants() As Double, i As Long
    previous = history(left.historyIndex): accepted = history(current.historyIndex)
    mSolver.copyTrial field, resultants
    predicted = accepted
    For i = 1 To mSolver.PhysicalDegreeCount: predicted(i) = accepted(i) + ratio * (accepted(i) - previous(i)): Next i
    Dim expectedLength As Double: expectedLength = mSolver.SpatialFieldDistance(accepted, predicted)
    If expectedLength <= 0# Then Exit Function
    FitsMaterialGrowthSecant = (mSolver.SpatialFieldDistance(field, predicted) <= POST_PEAK_SECANT_TOLERANCE * expectedLength)
End Function

' Проверяет относительное отклонение механических приращений от секущей.
' Множители кинематических связей лежат за границей mechanicalCount.
Friend Function FitsMechanicalSecant(ByRef previous() As Double, ByRef accepted() As Double, _
        ByRef field() As Double, ByVal mechanicalCount As Long, ByVal ratio As Double) As Boolean
    Dim i As Long, delta As Double, expectedDelta As Double, stepScale As Double, deviation As Double
    For i = 1 To mechanicalCount
        delta = field(i) - accepted(i)
        expectedDelta = ratio * (accepted(i) - previous(i))
        stepScale = GeomMax(stepScale, Abs(expectedDelta))
        deviation = GeomMax(deviation, Abs(delta - expectedDelta))
    Next i
    FitsMechanicalSecant = (stepScale > 0# And deviation <= stepScale * POST_PEAK_SECANT_TOLERANCE)
End Function

' Заменяет цель фактической мерой поля только при прямом движении ветви.
' Равновесный повтор на месте допустим как НДС и не образует нового шага.
Private Function UpdateTrialCoordinate(ByRef point As TBranchPoint, ByVal previousCoordinate As Double) As Boolean
    Dim field() As Double, resultants() As Double, coordinate As Double
    mSolver.copyTrial field, resultants
    If mUsesEnvelopeControl Then
        If Not mSolver.TryReadEnvelopeCoordinate(False, coordinate) Then Exit Function
    Else
        coordinate = CoordinateOf(field)
    End If
    If coordinate <= previousCoordinate Then
        mSolver.DiscardStep
        mProbeDetails = "Проба не продвинулась по мере деформации с " & CStr(previousCoordinate) & " до " & CStr(coordinate) & "."
        Exit Function
    End If
    point.coordinate = coordinate
    UpdateTrialCoordinate = True
End Function

' Считает восстановление после проверенного нисходящего плеча.
' Возвращённая нагрузка должна превышать максимум с учётом его погрешности.
Private Sub CheckRecovery(ByVal Lambda As Double)
    If Lambda <= mLocalPeak + mLocalPeakAccuracy Then Exit Sub
    mFollowingLocalPeak = False
    mRecoveredPeaks = mRecoveredPeaks + 1
End Sub

' Возвращает управление независимому старту при сокращении трёх последовательных постпиковых шагов.
' Геометрическая оценка оставшейся дуги служит только выбору следующей попытки.
Private Function RefinementArcContracts(ByVal history As Collection, ByRef current As TBranchPoint, _
        ByVal previousUse As Double, ByRef materialWitness As Variant) As Boolean
    If Not mFollowingLocalPeak Or mVerifiedPeakFields Is Nothing Or mPostPeakArcPoints < 3 Then Exit Function
    If mVerifiedPeakAccuracy > mSearchAccuracy.PeakTolerance(mVerifiedPeak.Lambda) Then Exit Function
    Dim last As Long: last = current.historyIndex
    If last < 4 Or last <> history.count Then Exit Function
    Dim fraction As Double, factor As Double, previous As Double, first As Double, index As Long
    For index = last - 3 To last
        mTrace.ReadPoint index, fraction, factor
        If fraction <> 1# Then Exit Function
        If index = last - 3 Then
            first = factor
        ElseIf factor >= previous Then
            Exit Function
        End If
        previous = factor
    Next index
    If current.Lambda <= 0# Then Exit Function
    If first - current.Lambda > mSearchAccuracy.PeakTolerance(current.Lambda) Then Exit Function
    Dim a() As Double, b() As Double, c() As Double, d() As Double, witness() As Double
    a = history(last - 3): b = history(last - 2): c = history(last - 1): d = history(last)
    Dim firstStep As Double, secondStep As Double, lastStep As Double, ratio As Double
    firstStep = mSolver.SpatialFieldDistance(a, b): secondStep = mSolver.SpatialFieldDistance(b, c)
    lastStep = mSolver.SpatialFieldDistance(c, d)
    If lastStep <= 0# Or lastStep >= secondStep Or secondStep >= firstStep Then Exit Function
    ratio = GeomMax(lastStep / secondStep, secondStep / firstStep)
    If ratio >= 1# Then Exit Function
    Dim remainingFactor As Double: remainingFactor = ratio / (1# - ratio)
    Dim use As Double: use = mSolver.GoverningMaterialUse(True)
    If use + Abs(use - previousUse) * remainingFactor >= 1# - mSearchAccuracy.MaterialStrainRelativeTolerance Then Exit Function
    witness = materialWitness
    Dim distance As Double: distance = mSolver.SpatialFieldDistance(d, witness)
    If lastStep * remainingFactor >= distance Then Exit Function
    mProbeDetails = "Коэффициент сокращения дуги: " & CStr(ratio) & "; оценка остатка дуги: " & _
        CStr(lastStep * remainingFactor) & "; расстояние до поля материального ограничения: " & CStr(distance) & _
        "; использование материала: " & CStr(use)
    mIndependentStartReason = "Уточняемая дуга сокращается вдали от локализованного материального ограничения. " & mProbeDetails
    RefinementArcContracts = True
End Function

' Указывает измеренную причину перехода к новому старту; пустая строка означает обычное завершение ветви.
Friend Property Get IndependentStartReason() As String
    IndependentStartReason = mIndependentStartReason
End Property

' Копирует только последнее допустимое поле, в котором уже локализовано материальное событие.
Friend Function UnresolvedMaterialWitness() As Variant
    If Not mGoverningPeakUnresolved Or mMaterialEventPoint <= 0 Or mCurrentFields Is Nothing Then Exit Function
    If mCurrentFields.count > 0 Then UnresolvedMaterialWitness = mCurrentFields(mCurrentFields.count)
End Function

' Остаток общего бюджета для уточнения пика, который действительно влияет на выдаваемую несущую.
Friend Function RemainingGoverningPeakProbes() As Long
    If mGoverningPeakUnresolved And mMeta.InternalStatus = rsNumericalFailure Then _
        RemainingGoverningPeakProbes = GeomMax(0, mProbeBudget - mProbeCount)
End Function

' Принимает уточнение, если его предел согласуется и с нагрузками, уже выдержанными на исходной истории.
Friend Function ResolvesGoverningPeak(ByVal earlierMaximum As Double) As Boolean
    Dim factor As Double
    If mHasPeak Then
        factor = mPeak.Lambda
    ElseIf mMaterialPoint > 0 Then
        factor = mMaterialLow
    Else
        Exit Function
    End If
    If factor > 0# Then ResolvesGoverningPeak = (factor + mSearchAccuracy.PeakTolerance(factor) >= earlierMaximum)
End Function

' Сохраняет причину незавершённого уточнения и общий лимит времени на обе истории.
Friend Sub RecordPeakRefinement(ByVal reason As String, Optional ByVal unfinished As Boolean = False)
    If unfinished Then
        StopSearch reason, materialAwaitingPeak:=True
    Else
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | " & reason
    End If
End Sub

' Максимальная равновесная допустимая нагрузка на этой истории, включая незавершённый поиск.
Friend Property Get BestAdmissibleLambda() As Double
    If mReachedFields Is Nothing Then BestAdmissibleLambda = mBestLambda Else BestAdmissibleLambda = mReachedLambda
    If TurnProvidesLowerBound() Then BestAdmissibleLambda = mTurnHighest
End Property

' Возврат к штатному полному поиску требуется, если ранний пик опровергнут принятыми равновесиями.
Friend Property Get ProvisionalPeakOutgrown() As Boolean
    ProvisionalPeakOutgrown = mProvisionalPeakOutgrown
End Property

' Возвращает историю выбранной ветви, исключая отменённые пробы плеч.
Friend Property Get SavedTrace() As CCoupledLoadTrace
    If mHasPeak Or mMaterialPoint > 0 Then Set SavedTrace = mLimitTrace Else Set SavedTrace = mTrace
    If Not mReachedTrace Is Nothing Then Set SavedTrace = mReachedTrace
    If TurnProvidesLowerBound() Then Set SavedTrace = mTurnTrace
End Property

' Передаёт подтверждённый максимум: для железобетона только после физического завершения допустимой ветви.
Friend Function CopyPeak(ByRef Lambda As Double, ByRef accuracy As Double, ByRef designVerified As Boolean) As Boolean
    If Not mHasPeak Then Exit Function
    Lambda = mPeak.Lambda: accuracy = mPeakAccuracy: designVerified = (mDesignHistoryIndex > 0)
    CopyPeak = True
End Function

' Отдельный численный проход нужен после законченного отказа уточнения; несходимость не становится физическим пределом.
Private Function RequestWholeFieldPeak(ByVal peakVerified As Boolean, ByVal history As Collection) As Boolean
    If Not mSearchAccuracy.StopAfterFirstPeak Or Not mSolver.HasPrincipalBoundaries Or mUsesEnvelopeControl Then Exit Function
    Dim needsRefinement As Boolean: needsRefinement = Not peakVerified
    If peakVerified And Not mVerifiedPeakFields Is Nothing Then _
        needsRefinement = (mVerifiedPeakAccuracy > mSearchAccuracy.PeakTolerance(mVerifiedPeak.Lambda))
    If Not needsRefinement Then Exit Function
    Set mWholeFieldPrevious = New Collection
    Dim i As Long, field() As Double
    For i = 1 To history.Count
        field = history(i): mWholeFieldPrevious.Add field
    Next i
    Set mWholeFieldPreviousTrace = mTrace.CopyPrefix(history.Count) ' Общие свойства результата могут выбрать уже уточнённую окрестность; здесь нужен именно исходный путь.
    mRequiresWholeFieldPeak = True
    StopSearch "Точность первого пика требует независимого уточнения всего допикового пути."
    RequestWholeFieldPeak = True
End Function

' Позволяет оркестратору безопасно сменить численное управление между законченными проверками.
Friend Property Get RequiresWholeFieldPeak() As Boolean
    RequiresWholeFieldPeak = mRequiresWholeFieldPeak
End Property

' Передаёт неизменяемый исходный путь запроса, не подменяя его общей выбранной историей результата.
Friend Sub CopyWholeFieldRequest(ByRef fields As Collection, ByRef trace As CCoupledLoadTrace)
    Set fields = mWholeFieldPrevious: Set trace = mWholeFieldPreviousTrace
End Sub

' Передаёт только поля до подтверждённой предельной точки и её
' фактические интегралы. Поздние точки нисходящего плеча не включаются.
Friend Function CopyLimitState(ByRef fields As Collection, ByRef resultants() As Double, _
        Optional ByRef producer As CCoupledNewtonSolver = Nothing) As Boolean
    If mLimitFields Is Nothing Then Exit Function
    Set fields = mLimitFields: Set producer = mLimitSolver
    resultants = mLimitResultants
    CopyLimitState = True
End Function

' Передаёт материальное ограничение, определяющее достигнутую нагрузку.
Friend Function CopyMaterialLimit(ByRef low As Double, ByRef high As Double, ByRef criticalPoint As Long, Optional ByRef criticalKind As ECoupledPhysicalLimitKind = cplNone) As Boolean
    If mMaterialPoint = 0 Then Exit Function
    low = mMaterialLow: high = mMaterialHigh: criticalPoint = mMaterialPoint: criticalKind = mMaterialKind
    CopyMaterialLimit = True
End Function

' Возвращает точку установленного материального события для пояснения в отчёте.
Friend Property Get MaterialEventPoint() As Long
    MaterialEventPoint = mMaterialEventPoint
End Property

' Возвращает независимый статус контролируемого участка.
Friend Property Get ResultMeta() As CResultMeta
    Set ResultMeta = mMeta.Clone
End Property

' Разрешает ограниченное число восстановлений на неизменной истории ASD; принятая новая история получает собственный запас попыток.
' Для CDP действует общий предел участка. Каждое решение остаётся внутри общего бюджета деформационных проб.
Private Function MayRecoverMaterialBoundary() As Boolean
    If Not mSolver.HasPrincipalBoundaries Then
        MayRecoverMaterialBoundary = (Not mFollowingLocalPeak And mYieldRecoveryProbes < YIELD_RECOVERY_LIMIT)
    ElseIf mMaterialRecoveryRevision <> mSolver.acceptedRevision Then
        MayRecoverMaterialBoundary = True
    Else
        MayRecoverMaterialBoundary = (mMaterialRecoveryAtRevision < YIELD_RECOVERY_LIMIT)
    End If
End Function

' Решает пробу при заданной мере. Проверки продвижения и касательной
' выполняются после выбора действующей проекции.
Private Function probe(ByRef point As TBranchPoint, ByVal initialLambda As Double, _
        Optional ByVal recoverYieldControl As Boolean = False, Optional ByVal keepYieldControl As Boolean = False, _
        Optional ByVal arcFields As Collection = Nothing, Optional ByRef initialField As Variant, _
        Optional ByVal allowHybridRecovery As Boolean = False, Optional ByVal acceptedLambda As Double = 0#, _
        Optional ByVal robustDeparture As Boolean = False, Optional ByVal equilibriumScale As Double = 1#, _
        Optional ByVal spatialArcRadius As Double = 0#) As Boolean
    ' Уточнение максимума и пространственная постпиковая дуга используют назначенную силовую точность без изменения материала или конечного критерия.
    If equilibriumScale <= 0# Or equilibriumScale > 1# Then Exit Function
    Dim recoveryAbs As Double, recoveryRel As Double
    If mUsesPostPeakSpatialArc And equilibriumScale = 1# And spatialArcRadius = 0# Then
        recoveryAbs = mAbsTol * POST_PEAK_NEAR_EQUILIBRIUM_SCALE: recoveryRel = mRelTol * POST_PEAK_NEAR_EQUILIBRIUM_SCALE
    End If
    If mUsesPostPeakSpatialArc Then equilibriumScale = GeomMin(equilibriumScale, POST_PEAK_ARC_EQUILIBRIUM_SCALE)
    Dim probeAbs As Double, probeRel As Double
    probeAbs = mAbsTol * equilibriumScale: probeRel = mRelTol * equilibriumScale
    If mProbeCount >= mProbeBudget Then Exit Function
    If mUsesEnvelopeControl And mProbeCount + 2 > mProbeBudget Then
        mProbeDetails = "Оставшегося бюджета недостаточно для полного материального шага и обязательной половинной проверки при повороте."
        Exit Function
    End If
    mProbeCount = mProbeCount + 1
    NotifyProgress
    point.uncertainty = 0#
    If mUsesEnvelopeControl Then
        probe = ProbeEnvelope(point, acceptedLambda, initialLambda, initialField)
        Exit Function
    End If
    Dim solved As Boolean, recoverSameControl As Boolean, recoveryReference As Double
    Dim geometricASD As Boolean: geometricASD = KeepsASDGradientControl()
    If mUsesTransverseControl And mSolver.HasPrincipalBoundaries Then geometricASD = True ' Средний сдвиг линейно зависит от поля; тот же доверительный резерв предшествует смене меры, без изменения материальной истории и конечных проверок.
    If geometricASD Then
        recoverYieldControl = False: allowHybridRecovery = True ' Полный резерв той же геометрической меры предшествует смене материальной координаты.
    End If
    Dim guideProbes As Long, guideReturned As Boolean, allowGuide As Boolean
    allowGuide = Not (geometricASD And mPrincipalCorners > 0 And mUsesFieldControl) And _
        mFollowingLocalPeak And Not robustDeparture And (mFieldControlChanges > 0 Or mBranchTangentControl) And _
        IsArray(initialField) And mProbeCount + 2 <= mProbeBudget ' Возврат после локального максимума не расходует бюджет ещё не прослеженной восходящей ветви.
    If mUsesPostPeakSpatialArc Then allowGuide = False ' Резерв использует проверенный прямой дуговой шаг; повторная направляющая смена задачи не выполняется.
    If robustDeparture Then recoveryReference = acceptedLambda
    recoverSameControl = keepYieldControl And mBranchTangentControl And mFixedYieldRecoveryProbes < FIXED_YIELD_RECOVERY_LIMIT
    If recoverYieldControl Or recoverSameControl Or allowGuide Or IsMaterialGrowthControl() Or robustDeparture Then
        recoveryAbs = 0#: recoveryRel = 0#
    End If
    solved = mSolver.TryDeformationStep(mOffset, mDirection, mProjection, point.coordinate, initialLambda, _
        point.Lambda, probeAbs, probeRel, mMaxIterations, recoverYieldControl, (mBranchTangentControl Or robustDeparture), recoverSameControl, _
        initialField:=initialField, allowSmallCorrection:=(mFieldControlChanges > 0), allowHybridRecovery:=allowHybridRecovery, _
        conditionHybridRecovery:=(robustDeparture Or geometricASD Or (mSolver.HasPrincipalBoundaries And keepYieldControl And allowHybridRecovery)), referenceLambda:=recoveryReference, _
        allowRefinedRestart:=(IsMaterialGrowthControl() Or robustDeparture), allowGuideRecovery:=allowGuide, _
        guideReferenceLambda:=acceptedLambda, guideProbes:=guideProbes, guideReturnSucceeded:=guideReturned, _
        recoveryAbsoluteTolerance:=recoveryAbs, recoveryRelativeTolerance:=recoveryRel, spatialArcRadius:=spatialArcRadius)
    If solved And mSolver.NearArcRecoveryUsed Then mNearArcProbes = mNearArcProbes + 1
    mProbeCount = mProbeCount + guideProbes: mGuideRecoveryProbes = mGuideRecoveryProbes + guideProbes
    If guideReturned Then mGuideRecoverySolutions = mGuideRecoverySolutions + 1
    If Not robustDeparture Then ' Резерв после H имеет отдельные счётчики при неизменном общем бюджете проб.
        If mSolver.SameControlRecoveryTried Then
            mFixedYieldRecoveryProbes = mFixedYieldRecoveryProbes + 1
        ElseIf mSolver.YieldRecoveryTried Then
            mYieldRecoveryProbes = mYieldRecoveryProbes + 1
            If mSolver.HasPrincipalBoundaries Then
                If mMaterialRecoveryRevision <> mSolver.acceptedRevision Then
                    mMaterialRecoveryRevision = mSolver.acceptedRevision: mMaterialRecoveryAtRevision = 0
                End If
                mMaterialRecoveryAtRevision = mMaterialRecoveryAtRevision + 1
            End If
        End If
    End If
    If Not solved And Not arcFields Is Nothing And mProbeCount + 2 <= mProbeBudget Then
        Dim extraProbes As Long
        solved = mSolver.TryRecoverDeformationByArc(arcFields, mTrace, initialLambda, probeAbs, probeRel, _
            mMaxIterations, point.Lambda, extraProbes)
        If extraProbes > 0 Then
            mArcRecoveryTried = True: mArcRecoveryProbes = extraProbes
            mProbeCount = mProbeCount + extraProbes
        End If
    End If
    If Not solved Then
        mProbeDetails = mSolver.ResultMeta.diagnosticDetails
        mFailedProbeRevision = mSolver.acceptedRevision: mFailedProbeProjection = mProjection
        mFailedProbeTarget = point.coordinate: mFailedProbeCode = mSolver.ResultMeta.ResultCode
        Exit Function
    End If
    probe = True
End Function

' Решает следующий уровень H от пары фактически принятых состояний, в том числе после повторного прохождения плеч.
' Прогноз использует только прошлые поля; обратная пространственная секущая проверяется половинным H-шагом в решателе.
Private Function ProbeEnvelope(ByRef point As TBranchPoint, ByVal acceptedLambda As Double, ByVal initialLambda As Double, _
        Optional ByRef initialField As Variant) As Boolean
    Dim previous() As Double, accepted() As Double, seed() As Double, projection() As Double
    Dim before As Double, after As Double, ratio As Double, degree As Long, probes As Long
    Dim baseline As Double
    If Not mSolver.TryEnvelopeControlState(mOffset, mDirection, acceptedLambda, mAbsTol, mRelTol, baseline, mEnvelopeResolution) Then Exit Function
    If Not mSolver.TryAcceptedEnvelopeSegment(previous, before, after) Then
        mProbeDetails = "Не сохранена последовательная пара принятых состояний для материального продолжения."
        Exit Function
    End If
    mSolver.CopyAccepted accepted
    If IsMissing(initialField) Then
        seed = accepted
        If after > before And point.coordinate > after Then ratio = (point.coordinate - after) / (after - before)
        For degree = 1 To mSolver.PhysicalDegreeCount: seed(degree) = accepted(degree) + ratio * (accepted(degree) - previous(degree)): Next degree
    Else
        seed = initialField
    End If
    ProbeEnvelope = mSolver.TryEnvelopeStep(mOffset, mDirection, previous, acceptedLambda, seed, initialLambda, _
        point.coordinate, point.Lambda, projection, mAbsTol, mRelTol, mMaxIterations, probes, True)
    mProbeCount = mProbeCount + GeomMax(0, probes - 1): mEnvelopeProbes = mEnvelopeProbes + probes
    If ProbeEnvelope Then
        mProjection = projection
    Else
        mProbeDetails = mSolver.ResultMeta.diagnosticDetails
    End If
End Function

' Передаёт наблюдателю только независимые копии принятого пути, без пробных состояний и ввода-вывода ядра.
' Полный снимок сохраняет смысл после замены хвоста при уточнении локального максимума.
Private Sub NotifyProgress(Optional ByVal verifiedTail As Collection = Nothing, Optional ByVal tailTrace As CCoupledLoadTrace = Nothing)
    If verifiedTail Is Nothing Then
        If FollowShortenedDecline() Then _
            Err.Raise vbObjectError + 1876, "CCoupledDeformationContinuation.SpatialTurn", "Подтверждена предельная деформация после смены меры на спаде."
    End If
    If verifiedTail Is Nothing And Not mTurnTried And Not mTurnSource Is Nothing Then
        Dim arcRecovered As Boolean, measuredRebound As Boolean
        arcRecovered = mUsesPostPeakSpatialArc And mPostPeakArcPoints >= 2 And mLocalPeak > 0# And _
            (Not mSearchAccuracy.StopAfterFirstPeak Or mSearchAccuracy.UserPeakRegrowth)
        measuredRebound = mSearchAccuracy.UserPeakRegrowth And mRecoveredDips > 0 And Not mUnverifiedDecline
        If arcRecovered Or measuredRebound Then
            Dim eligible As CCoupledLoadTrace, committed As Collection
            Set eligible = SavedTrace
            If Not eligible Is Nothing Then
                If Not mSearchAccuracy.StopAfterFirstPeak And HasRecoveredSpatialTurn(eligible) Then
                    mTurnTried = True: Set committed = AcceptedFields
                    Dim deferred As Boolean
                    If FollowRecoveredTurn(mTurnSource, mTurnSpec, committed, eligible, True, deferred) Then _
                        Err.Raise vbObjectError + 1876, "CCoupledDeformationContinuation.SpatialTurn", "Подтверждена предельная деформация на продолженной ветви."
                    If deferred Then
                        Set mTurnAnchor = committed: Set mTurnAnchorTrace = eligible.CopyPrefix(eligible.count)
                    End If
                ElseIf mRecoveryEntryIndex = 0 And HasRecoveredGrowth(eligible) Then
                    If CanReturnFastMaterialPeak(eligible) Then
                        If FollowRecoveredGrowth(AcceptedFields, eligible) Then _
                            Err.Raise vbObjectError + 1876, "CCoupledDeformationContinuation.SpatialTurn", "Подтверждена предельная деформация после возобновления роста."
                    End If
                End If
            End If
        End If
    End If
    If mObserver Is Nothing Then Exit Sub
    Dim fields As Collection, trace As CCoupledLoadTrace, sourceTrace As CCoupledLoadTrace, meta As CResultMeta
    If verifiedTail Is Nothing Then
        Set fields = AcceptedFields: Set sourceTrace = SavedTrace
    Else
        If tailTrace Is Nothing Then Exit Sub
        If tailTrace.count <> verifiedTail.count Then Exit Sub
        Set fields = New Collection
        Dim i As Long, field() As Double
        For i = 1 To verifiedTail.count: field = verifiedTail(i): fields.Add field: Next i
        Set sourceTrace = tailTrace
    End If
    If fields Is Nothing Or sourceTrace Is Nothing Then Exit Sub
    Set trace = sourceTrace.CopyPrefix(sourceTrace.count)
    Set meta = mMeta.clone: meta.diagnosticDetails = details()
    mObserver.report fields, trace, meta
End Sub

' Принимает новую координату подтверждённого материального перехода, даже когда изменение lambda меньше порога распознавания пика.
' До наблюдаемого спада не допускает уменьшения нагрузки сверх этого порога; проверки плеч и стали сохраняют выбранную меру.
Private Function TryAdoptRecoveredControl(ByVal history As Collection, ByRef current As TBranchPoint, _
        ByRef trial As TBranchPoint, ByRef projection() As Double, ByRef nominal As Double, _
        ByRef increment As Double, ByRef minimum As Double) As Boolean
    If trial.Lambda <= 0# Or trial.Lambda > mMaximumLambda Then Exit Function
    If Not mSolver.HasPrincipalBoundaries Then
        If trial.Lambda <= current.Lambda + LoadResolution(current.Lambda) Then Exit Function
    ElseIf Not mFollowingLocalPeak And Not mUnverifiedDecline Then
        If trial.Lambda < current.Lambda - LoadResolution(current.Lambda) Then Exit Function
    End If
    If BeyondMaterialLimit() Then Exit Function
    Dim previousField() As Double, acceptedField() As Double, field() As Double, resultants() As Double
    previousField = history(current.historyIndex - 1)
    acceptedField = history(current.historyIndex)
    mSolver.copyTrial field, resultants
    If mSolver.HasPrincipalBoundaries Then
        If Not SpatialTrialAdvances(history, current) Then Exit Function
    End If
    Dim i As Long, previousCoordinate As Double, oldCoordinate As Double, newCoordinate As Double
    For i = 1 To UBound(projection)
        previousCoordinate = previousCoordinate + projection(i) * previousField(i)
        oldCoordinate = oldCoordinate + projection(i) * acceptedField(i)
        newCoordinate = newCoordinate + projection(i) * field(i)
    Next i
    Dim difference As Double: difference = Abs(newCoordinate - oldCoordinate)
    If difference <= 0.000000000001 Then Exit Function
    If (oldCoordinate - previousCoordinate) * (newCoordinate - oldCoordinate) <= 0# Then Exit Function
    nominal = difference
    If newCoordinate < oldCoordinate Then
        For i = 1 To UBound(projection): projection(i) = -projection(i): Next i
        oldCoordinate = -oldCoordinate: newCoordinate = -newCoordinate
    End If
    mProjection = projection: mControlName = "мера деформации у перехода бетона"
    mUsesYieldControl = True
    mBranchTangentControl = mSolver.RecoveredControlRequiresBranchTangent
    mUsesTransverseControl = False: mUsesFieldControl = False
    current.coordinate = oldCoordinate: trial.coordinate = newCoordinate
    increment = 0.5 * nominal: minimum = increment * MIN_STEP_RATIO
    TryAdoptRecoveredControl = True
End Function

' Проверяет направление полного пространственного пробного поля, в том числе после смены управляющей координаты.
' Отказ требует дробления шага либо другой параметризации и не устанавливает физический предел сечения.
Private Function SpatialTrialAdvances(ByVal history As Collection, ByRef current As TBranchPoint) As Boolean
    Dim previous() As Double, accepted() As Double, trial() As Double, resultants() As Double
    If mUsesPostPeakSpatialArc Then
        previous = history(current.historyIndex - 1)
    Else
        ReadSpatialReference history, current.historyIndex, previous
    End If
    accepted = history(current.historyIndex)
    mSolver.copyTrial trial, resultants
    Dim signedAdvance As Double, referenceIncrement As Double
    SpatialTrialAdvances = mSolver.SpatialIncrementAdvances(previous, accepted, trial, signedAdvance, referenceIncrement)
    If SpatialTrialAdvances Then Exit Function
    mSolver.PreserveRejectedSpatialTrial previous
    mSpatialReversalsRejected = mSpatialReversalsRejected + 1
    mProbeDetails = "Пробное равновесие не продолжает направление предыдущего пространственного приращения." & _
        " Ход по секущей: " & CStr(signedAdvance) & "; предыдущее приращение: " & CStr(referenceIncrement) & "."
End Function

' Продвигает принятую материальную историю и фиксирует индекс её поля.
Private Sub AcceptPoint(ByVal history As Collection, ByRef point As TBranchPoint)
    Dim field() As Double
    mHasCornerReference = False: mHasCornerProbe = False: Erase mCornerProbe
    mSolver.copyTrial field, mCurrentResultants
    Dim before As Double, after As Double
    If mSolver.TryReadEnvelopeCoordinate(True, before) Then
        If mSolver.TryReadEnvelopeCoordinate(False, after) Then
            mEnvelopePrevious = before: mEnvelopeCurrent = after: mEnvelopeHistoryIndex = history.count + 1
            If after > before Then mEnvelopeLastIncrement = after - before
        End If
    End If
    mSolver.AcceptStep
    AppendAcceptedPoint history, point, field
End Sub

' Фиксирует уже принятое решателем поле и его нагрузку; промежуточная точка проверенного поворота использует тот же журнал.
Private Sub AppendAcceptedPoint(ByVal history As Collection, ByRef point As TBranchPoint, ByRef field() As Double)
    history.Add field
    If Not mTrace Is Nothing Then mTrace.Add 1#, point.Lambda
    point.historyIndex = history.count
    mBestBeforeCurrent = mBestLambda
    mBestLambda = GeomMax(mBestLambda, point.Lambda)
End Sub

' Выделяет снижение нагрузки без дальнейшего развития огибающих; это повод сменить параметризацию, не признак разрушения.
Private Function IsEnvelopeUnloading(ByRef current As TBranchPoint, ByRef trial As TBranchPoint) As Boolean
    If trial.Lambda >= current.Lambda - LoadResolution(current.Lambda) Then Exit Function
    Dim accepted As Double, candidate As Double
    If Not mSolver.TryReadEnvelopeCoordinate(True, accepted) Then Exit Function
    If accepted <= 0# Then Exit Function
    If Not mSolver.TryReadEnvelopeCoordinate(False, candidate) Then Exit Function
    IsEnvelopeUnloading = (candidate <= accepted)
End Function

' После исчерпания обычного шага либо на разгрузке ищет растущую материальную координату от той же истории.
' Принимает только новый кандидат; сталь, граница поиска и точное сочетание проверяются общим циклом до записи истории.
Private Function TryEnvelopeRecovery(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint, _
        ByRef trial As TBranchPoint, ByRef nominal As Double, ByRef increment As Double, ByRef minimum As Double) As Boolean
    If mEnvelopeDepartureRevision = mSolver.acceptedRevision Then Exit Function
    If mReinforcement Is Nothing Then Exit Function
    If Not mReinforcement.HasSteel Or mSolver.HasPrincipalBoundaries Or mProbeCount + 2 > mProbeBudget Then Exit Function
    Dim baseline As Double, resolution As Double
    If Not mSolver.TryEnvelopeControlState(mOffset, mDirection, current.Lambda, mAbsTol, mRelTol, baseline, resolution) Then Exit Function
    If baseline <= 0# Then Exit Function
    If mEnvelopeAttemptRevision <> mSolver.acceptedRevision Then
        mEnvelopeAttemptRevision = mSolver.acceptedRevision: mEnvelopeAttemptsAtRevision = 0
    End If
    Dim desired As Double: desired = GeomMax(mEnvelopeLastIncrement, GeomMax(4# * resolution, ENVELOPE_INITIAL_STEP_RATIO * baseline))
    Dim previous() As Double, accepted() As Double, seed() As Double, projection() As Double, field() As Double, actual() As Double
    ReadSpatialReference history, current.historyIndex, previous
    accepted = history(current.historyIndex)
    Dim last() As Double, pairBefore As Double, pairAfter As Double, hasPair As Boolean
    hasPair = mSolver.TryAcceptedEnvelopeSegment(last, pairBefore, pairAfter)
    If hasPair Then
        If pairAfter = baseline And pairAfter > pairBefore Then desired = GeomMax(desired, pairAfter - pairBefore)
    End If
    desired = GeomMin(desired, GeomMax(4# * resolution, ENVELOPE_MAXIMUM_STEP_RATIO * baseline))
    Dim ratio As Double, factor As Double, probes As Long, degree As Long, previousFactor As Double, fraction As Double
    previousFactor = left.Lambda
    If Not mTrace Is Nothing Then mTrace.ReadPoint current.historyIndex - 1, fraction, previousFactor
    Do While mEnvelopeAttemptsAtRevision < YIELD_RECOVERY_LIMIT And desired > 2# * resolution And mProbeCount + 2 <= mProbeBudget
        mEnvelopeAttemptsAtRevision = mEnvelopeAttemptsAtRevision + 1
        ratio = 0#
        If hasPair Then
            If pairAfter = baseline And pairAfter > pairBefore Then ratio = GeomMin(1024#, desired / (pairAfter - pairBefore))
        End If
        seed = accepted
        last = history(current.historyIndex - 1)
        For degree = 1 To mSolver.PhysicalDegreeCount: seed(degree) = accepted(degree) + ratio * (accepted(degree) - last(degree)): Next degree
        factor = current.Lambda + ratio * (current.Lambda - previousFactor)
        mProbeCount = mProbeCount + 1: NotifyProgress
        trial.uncertainty = 0#
        If mSolver.TryEnvelopeStep(mOffset, mDirection, previous, current.Lambda, seed, factor, baseline + desired, _
                trial.Lambda, projection, mAbsTol, mRelTol, mMaxIterations, probes, True) Then
            mProbeCount = mProbeCount + GeomMax(0, probes - 1): mEnvelopeProbes = mEnvelopeProbes + probes
            mSolver.copyTrial field, actual
            Dim oldCoordinate As Double, newCoordinate As Double, previousCoordinate As Double
            oldCoordinate = baseline
            If Not mSolver.TryReadEnvelopeCoordinate(False, newCoordinate) Then mSolver.DiscardStep: Exit Function
            If Not mSolver.TryAcceptedEnvelopeSegment(last, previousCoordinate, oldCoordinate) Then mSolver.DiscardStep: Exit Function
            If newCoordinate <= oldCoordinate Then mSolver.DiscardStep: Exit Function
            mProjection = projection: current.coordinate = oldCoordinate: trial.coordinate = newCoordinate
            left.historyIndex = current.historyIndex - 1: left.coordinate = previousCoordinate
            If Not mTrace Is Nothing Then mTrace.ReadPoint left.historyIndex, fraction, left.Lambda
            nominal = newCoordinate - oldCoordinate: increment = 0.5 * nominal: minimum = 2# * resolution
            mEnvelopeResolution = resolution
            mUsesEnvelopeControl = True
            mUsesYieldControl = False: mUsesFieldControl = True: mUsesTransverseControl = False: mBranchTangentControl = False
            mHasCornerReference = False: mHasCornerProbe = False: Erase mCornerProbe
            mPostPeakControlName = vbNullString: mControlName = "материальная координата H огибающих"
            mMaterialGrowthActive = True: mMaterialGrowthProjection = mProjection
            mFieldControlChanges = mFieldControlChanges + 1: mLastFieldControlRevision = mSolver.acceptedRevision
            If trial.Lambda < current.Lambda - LoadResolution(current.Lambda) And Not mFollowingLocalPeak Then
                If Not mUnverifiedDecline Then mUnverifiedDips = mUnverifiedDips + 1
                mUnverifiedDecline = True: mUnverifiedReference = GeomMax(mUnverifiedReference, mBestLambda)
            End If
            mEnvelopeRecoveries = mEnvelopeRecoveries + 1
            TryEnvelopeRecovery = True
            Exit Function
        End If
        mProbeCount = mProbeCount + GeomMax(0, probes - 1): mEnvelopeProbes = mEnvelopeProbes + probes
        mProbeDetails = mSolver.ResultMeta.diagnosticDetails
        mSolver.DiscardStep: desired = desired * 0.5
    Loop
End Function

' Повторяет правое поле после силовой пробы. Точка lambda = 1 должна
' принадлежать фактическому интервалу именно принятого повтора.
Private Function RepeatDesignTrial(ByRef current As TBranchPoint, ByRef trial As TBranchPoint, _
        ByVal targetCoordinate As Double, ByRef designVerified As Boolean, _
        Optional ByVal materialCoordinateProgress As Boolean = False) As Boolean
    Dim designCoordinate As Double
    Dim prediction As Variant
    If DesignLoadPrediction(current, trial, prediction) Then
        designVerified = VerifyDesignLoad(current.coordinate, trial.coordinate, designCoordinate, prediction)
    Else
        designVerified = VerifyDesignLoad(current.coordinate, trial.coordinate, designCoordinate)
    End If
    trial.coordinate = targetCoordinate
    If Not probe(trial, current.Lambda, keepYieldControl:=True, acceptedLambda:=current.Lambda) Then
        StopSearch "Не удалось повторить пробу после проверки заданных усилий."
        Exit Function
    End If
    If Not UpdateTrialCoordinate(trial, current.coordinate) Then
        StopSearch "Повторная проба после проверки заданных усилий не продвинулась по деформационной ветви."
        Exit Function
    End If
    If Not mUsesEnvelopeControl And (mSolver.HasPrincipalBoundaries Or mFieldControlChanges > 0) Then
        If Not SpatialTrialAdvances(mCurrentFields, current) Then
            mSolver.DiscardStep
            StopSearch "Повторная проба не подтвердила направление прослеживаемой ветви."
            Exit Function
        End If
    End If
    If trial.Lambda > mMaximumLambda Then
        StopAtSearchBound
        Exit Function
    End If
    If trial.Lambda <= 0# Then
        mSolver.DiscardStep
        StopSearch "Повторная проба не подтвердила допустимое изменение множителя нагрузки."
        Exit Function
    End If
    If Not mFollowingLocalPeak Then
        Dim admissibleChange As Boolean
        If materialCoordinateProgress Or mUsesEnvelopeControl Then
            admissibleChange = (trial.Lambda >= current.Lambda - LoadResolution(current.Lambda))
        Else
            admissibleChange = (trial.Lambda > current.Lambda + LoadResolution(current.Lambda))
        End If
        If Not admissibleChange Then
            mSolver.DiscardStep
            StopSearch "Повторная проба не подтвердила допустимое изменение множителя нагрузки."
            Exit Function
        End If
    End If
    If BeyondMaterialLimit() Then
        mSolver.DiscardStep
        StopSearch "Повторная проба не подтвердила допустимость материалов."
        Exit Function
    End If
    If designVerified Then designVerified = (designCoordinate >= current.coordinate And designCoordinate <= trial.coordinate)
    RepeatDesignTrial = True
End Function

' Готовит начальное поле точного сочетания между принятым левым и найденным правым узлами CDP.
' Интерполяция не является решением и не переносит пробную историю материала.
Private Function DesignLoadPrediction(ByRef left As TBranchPoint, ByRef right As TBranchPoint, ByRef prediction As Variant) As Boolean
    If Not mSolver.UsesSpatialHistory Or mSolver.HasPrincipalBoundaries Then Exit Function
    If right.Lambda <= left.Lambda Then Exit Function
    Dim ratio As Double: ratio = (1# - left.Lambda) / (right.Lambda - left.Lambda)
    If ratio < 0# Or ratio > 1# Then Exit Function
    Dim first() As Double, last() As Double, actual() As Double, degree As Long
    mSolver.CopyAccepted first: mSolver.copyTrial last, actual
    For degree = 1 To UBound(first)
        last(degree) = first(degree) + ratio * (last(degree) - first(degree))
    Next degree
    prediction = last
    DesignLoadPrediction = True
End Function

' Проверяет точное lambda = 1 от левого плеча перед продвижением истории.
' Контрольная мера должна попасть внутрь проверяемого участка.
Private Function VerifyDesignLoad(ByVal leftCoordinate As Double, ByVal rightCoordinate As Double, _
        Optional ByRef coordinate As Double = 0#, Optional ByRef prediction As Variant) As Boolean
    If mProbeCount >= mProbeBudget Then Exit Function
    mProbeCount = mProbeCount + 1
    Dim load(1 To COMPONENT_COUNT) As Double, i As Long
    For i = 1 To COMPONENT_COUNT: load(i) = mOffset(i) + mDirection(i): Next i
    Dim solved As Boolean
    If IsMissing(prediction) Then
        solved = mSolver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), mAbsTol, mRelTol, mMaxIterations)
    Else
        solved = mSolver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), mAbsTol, mRelTol, mMaxIterations, fallbackField:=prediction)
    End If
    If Not solved Then Exit Function
    Dim field() As Double, resultants() As Double
    mSolver.copyTrial field, resultants
    If mUsesEnvelopeControl Then
        If Not mSolver.TryReadEnvelopeCoordinate(False, coordinate) Then mSolver.DiscardStep: Exit Function
    Else
        coordinate = CoordinateOf(field)
    End If
    If Not BeyondMaterialLimit() Then VerifyDesignLoad = (coordinate >= leftCoordinate And coordinate <= rightCoordinate)
    mSolver.DiscardStep
End Function

' Читает точную силовую точку из сохранённой истории с полной постоянной частью.
' Без следа можно подтвердить только один из двух переданных конечных узлов.
Private Function InitialDesignHistoryIndex(ByVal historyCount As Long, _
        ByVal previousLambda As Double, ByVal currentLambda As Double) As Long
    If Not mTrace Is Nothing Then
        If mTrace.count = historyCount Then
            Dim i As Long, fraction As Double, factor As Double
            For i = 1 To historyCount
                mTrace.ReadPoint i, fraction, factor
                If fraction = 1# And factor = 1# Then
                    InitialDesignHistoryIndex = i
                    Exit Function
                End If
            Next i
            Exit Function
        End If
    End If
    If currentLambda = 1# Then
        InitialDesignHistoryIndex = historyCount
    ElseIf previousLambda = 1# Then
        InitialDesignHistoryIndex = historyCount - 1
    End If
End Function

' Проверяет точное сочетание от сохранённого уточнённого левого поля.
' Силовая проба отбрасывается, затем восстанавливается вся передаваемая история.
Private Function VerifyRefinedDesign(ByVal fields As Collection, ByVal leftIndex As Long, _
        ByRef designIndex As Long) As Boolean
    If Not mSolver.ReplayAcceptedFields(fields, leftIndex) Then Exit Function
    Dim leftField() As Double, rightField() As Double
    leftField = fields.item(leftIndex): rightField = fields.item(leftIndex + 1)
    Dim leftCoordinate As Double, rightCoordinate As Double
    If mUsesEnvelopeControl Then
        If Not mSolver.TryReadEnvelopeCoordinate(True, leftCoordinate) Then Exit Function
        If Not mSolver.TryEnvelopeCoordinateAt(rightField, rightCoordinate) Then Exit Function
    Else
        leftCoordinate = CoordinateOf(leftField): rightCoordinate = CoordinateOf(rightField)
    End If
    If VerifyDesignLoad(leftCoordinate, rightCoordinate) Then designIndex = leftIndex + 1
    VerifyRefinedDesign = mSolver.ReplayAcceptedFields(fields, fields.count)
End Function


' Повторяет оба плеча от одного принятого левого состояния и оценивает точность.
' Железобетон продолжает также от менее точного локального пика; определяющим он становится только при выполнении допуска.
Private Function VerifyPeak(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef middle As TBranchPoint, ByRef right As TBranchPoint, ByVal keepRight As Boolean, ByRef declinedField() As Double) As Boolean
    mPeakVerificationDetails = "Выбор левого плеча; lambda пика = " & CStr(middle.Lambda) & "; допуск = " & CStr(mLambdaTolerance)
    If Not SelectPeakAnchor(history, left, middle) Then Exit Function
    If keepRight And mSearchAccuracy.StopAfterFirstPeak And mSolver.HasPrincipalBoundaries And UsesPlasticSteelControl() Then
        ' Пока наблюдаемый спад меньше заданного, проверяем плечи на принятой стальной мере.
        If Not mSearchAccuracy.HasRequiredPeakDrop(middle.Lambda, 0#, right.Lambda, 0#) Then
            VerifyPeak = VerifyScalarPeak(history, left, middle, right, keepRight)
            Exit Function
        End If
    End If
    If keepRight And (mSearchAccuracy.StopAfterFirstPeak Or UsesSharedInitialPeak()) And mSolver.HasPrincipalBoundaries And Not mUsesEnvelopeControl Then
        Dim triedScalar As Boolean
        If mUsesTransverseControl Or mUsesFieldControl Or UsesASDGeometricControl() Then
            If CanPrepareDropWitness(history, middle, right) Then
                triedScalar = True
                Dim retainedTrace As CCoupledLoadTrace: Set retainedTrace = mLimitTrace
                If VerifyScalarPeak(history, left, middle, right, keepRight) Then VerifyPeak = True: Exit Function
                mSolver.DiscardStep: Set mLimitTrace = retainedTrace
                If Not mSolver.ReplayAcceptedFields(history, middle.historyIndex) Then Exit Function
                If TryPreparedDropWitness(history, middle, right, declinedField) Then VerifyPeak = True: Exit Function
            End If
        End If
        If UsesCombinedSpatialLoads() And Not UsesSharedInitialPeak() Then
            ' Если даже верхняя оценка наблюдаемого спада мала, проверяем сначала пространственные плечи.
            Dim couldReachDrop As Boolean: couldReachDrop = True
            If mSearchAccuracy.UserPeakRegrowth Then
                couldReachDrop = mSearchAccuracy.HasRequiredPeakDrop(middle.Lambda + middle.uncertainty, 0#, _
                    GeomMax(0#, right.Lambda - right.uncertainty), 0#)
            End If
            If couldReachDrop And Not mCrackPrefix Is Nothing Then
                If Not mSearchAccuracy.HasRequiredPeakDrop(middle.Lambda, middle.uncertainty, right.Lambda, right.uncertainty) Then
                    If TryDeferredCrackPeak(history, middle, beforeSpatial:=True) Then VerifyPeak = True: Exit Function
                    If mSolver.WallTimeExpired Then Exit Function
                End If
            End If
            If mSearchAccuracy.StopAfterFirstPeak Then
                Dim earlyAttempted As Boolean
                If VerifyEarlyPhasePair(history, left, middle, right, declinedField, earlyAttempted) Then
                    VerifyPeak = True
                    Exit Function
                End If
                If mSolver.WallTimeExpired Then Exit Function
                If earlyAttempted Then
                    mSolver.DiscardStep
                    If Not mSolver.ReplayAcceptedFields(history, middle.historyIndex) Then Exit Function
                End If
            End If
            Dim installed As Boolean
            mSpatialPeakAttempted = True
            mPeakVerificationDetails = mPeakVerificationDetails & " | spatial anchor=" & CStr(left.historyIndex)
            If VerifySpatialFirstPeak(history, left, installed) Then VerifyPeak = True: Exit Function
            If installed Or mSolver.WallTimeExpired Or mProbeCount + 4 > mProbeBudget Then Exit Function
            mSolver.DiscardStep
            If Not mSolver.ReplayAcceptedFields(history, middle.historyIndex) Then Exit Function
            mSpatialPeakAttempted = False
            mPeakVerificationDetails = mPeakVerificationDetails & " | Восстановлена исходная ветвь перед скалярной проверкой."
        End If
        mPeakVerificationDetails = mPeakVerificationDetails & " | Скалярная проверка исходных плеч."
    End If
    If Not triedScalar Then VerifyPeak = VerifyScalarPeak(history, left, middle, right, keepRight)
End Function

Private Function UsesSharedInitialPeak() As Boolean
    If mSearchAccuracy.StopAfterFirstPeak Or Not mUsesTransverseControl Or Not mSolver.HasPrincipalBoundaries Then Exit Function
    If mUsesEnvelopeControl Or Not mVerifiedPeakFields Is Nothing Then Exit Function
    If mSolver.MeanTensionEquation Is Nothing Then Exit Function
    Dim component As Long
    For component = 1 To COMPONENT_COUNT
        If mOffset(component) <> 0# Then UsesSharedInitialPeak = True: Exit Function
    Next component
End Function

' Уточняет вершину и оба плеча по скалярной координате от принятого левого поля.
Private Function VerifyScalarPeak(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef middle As TBranchPoint, ByRef right As TBranchPoint, ByVal keepRight As Boolean) As Boolean
    Dim sharedPrefix As Long: sharedPrefix = left.historyIndex ' При уточнении сохраняются поля по этот индекс.
    Dim shoulderStart As Double: shoulderStart = left.coordinate
    Dim first As TBranchPoint, second As TBranchPoint, tolerance As Double
    Dim checkedLeft As TBranchPoint, checkedRight As TBranchPoint
    checkedLeft = left: checkedRight = right
    ' Первый пик смешанной сдвиговой ветви уточняется и в полном режиме.
    mRefinesTransversePeak = UsesSharedInitialPeak()
    tolerance = mSearchAccuracy.PeakTolerance(middle.Lambda)
    Dim sampling As Double, refinedFields As Collection, actual As Variant
    Dim accuracy As Double, divisions As Long, refinedDesignLeft As Long
    Dim retainedMaximum As Double, retainedPreviousMaximum As Double
    Dim peakLeft As TBranchPoint, peakRight As TBranchPoint, checkedMiddle As TBranchPoint
    If keepRight Then
        Dim sourceFields As Collection, sourceTrace As CCoupledLoadTrace, refinement As Long
        Dim retainedLeft As TBranchPoint, retainedRight As TBranchPoint, retainedPeak As TBranchPoint
        Set sourceFields = history: Set sourceTrace = mTrace: checkedMiddle = middle: first = middle
        Dim probeToleranceScale As Double: probeToleranceScale = 1#
        If mSearchAccuracy.UsesDirectShearContinuation And Not mSearchAccuracy.StopAfterFirstPeak And _
                mSolver.HasPrincipalBoundaries And Not mUsesEnvelopeControl Then
            Dim observedShoulderDrop As Double: observedShoulderDrop = middle.Lambda - right.Lambda
            If mIncomingShoulderUncertainty > 0.2 * tolerance Or observedShoulderDrop <= tolerance Then
                ' Подбирает начальную точность плеч по измеренной неопределённости нагрузки.
                probeToleranceScale = 0.1
                If observedShoulderDrop > 0# And 2# * probeToleranceScale * mIncomingShoulderUncertainty > observedShoulderDrop Then _
                    probeToleranceScale = 0.1 * probeToleranceScale
            End If
        End If
        Dim precisionRetries As Long
        ' Сохраняет завершённую правую ветвь на время проверки более широкого интервала.
        Dim expandedReplay As Boolean, replayDivisions As Long, savedPrefix As Long, savedStart As Double
        replayDivisions = 2
        Dim mayTighten As Boolean: mayTighten = mSolver.HasPrincipalBoundaries And Not mUsesEnvelopeControl
        For refinement = 1 To STEP_LIMIT
            If Not ReplayShoulders(sourceFields, checkedLeft, checkedMiddle, checkedRight, replayDivisions, second, sampling, peakLeft, peakRight, _
                    refinedFields, actual, True, retainedMaximum, refinedDesignLeft, retainedPreviousMaximum, sourceTrace, probeToleranceScale) Then
                ' После уже подтверждённого восстановления нагрузки неразличимый промежуточный пик допускает продолжение с исходным силовым допуском.
                ' Максимум остаётся неподтверждённым; CompleteVerifiedPeak запрещает выдачу такого спада как физического предела.
                If expandedReplay Then
                    If Not mSolver.ReplayAcceptedFields(refinedFields, refinedFields.Count) Then Exit Function
                    sharedPrefix = savedPrefix: shoulderStart = savedStart
                    checkedLeft = retainedLeft: checkedRight = retainedRight: second = retainedPeak
                    mPeakVerificationDetails = mPeakVerificationDetails & " | Сохранена прежняя проверенная окрестность после отказа расширения."
                    Exit For
                End If
                If mPeakEndpointBlocked And Not mUsesEnvelopeControl Then
                    If TryMovePeakAnchorLeft(sourceFields, sourceTrace, checkedLeft) Then
                        If Not refinedFields Is Nothing And UsesRefinedTransverseShoulders() Then
                            If mProbeCount + 8 > mProbeBudget Then
                                If Not mSolver.ReplayAcceptedFields(refinedFields, refinedFields.Count) Then Exit Function
                                checkedLeft = retainedLeft: checkedRight = retainedRight: second = retainedPeak
                                Exit For
                            End If
                            savedPrefix = sharedPrefix: savedStart = shoulderStart
                            replayDivisions = 4: expandedReplay = True
                            If mPeakNeedsEarlierAnchor Then probeToleranceScale = 0.1 * probeToleranceScale
                            mPeakVerificationDetails = mPeakVerificationDetails & " | Расширенная окрестность проверяется четырьмя шагами на плечо."
                        Else
                            Set refinedFields = Nothing: probeToleranceScale = 1#
                        End If
                        sharedPrefix = checkedLeft.historyIndex: shoulderStart = checkedLeft.coordinate
                        first = checkedMiddle: precisionRetries = 0
                        mPeakVerificationDetails = mPeakVerificationDetails & " | Интервал расширен к более раннему принятому состоянию: " & CStr(sharedPrefix)
                        GoTo NextPeakRefinement ' Все плечи решаются заново от нового точного префикса; прежний близкий конец не принимается за пик.
                    End If
                End If
                If mPeakShouldersUnresolved And MayDeferLocalPeakPrecision(keepRight) Then _
                    mPeakVerificationDetails = mPeakVerificationDetails & " | Уточнение неразличимого локального пика отложено; продолжается допустимая ветвь без подтверждения максимума."
                If mPeakShouldersUnresolved And mayTighten And (mRefinesTransversePeak Or Not MayDeferLocalPeakPrecision(keepRight)) And _
                        precisionRetries < PEAK_PRECISION_RETRY_LIMIT And mProbeCount + 4 <= mProbeBudget Then
                    precisionRetries = precisionRetries + 1: probeToleranceScale = 0.1 * probeToleranceScale
                    mPeakVerificationDetails = mPeakVerificationDetails & " | Силовое уточнение неразличимых плеч: " & CStr(precisionRetries) & "; масштаб допуска=" & CStr(probeToleranceScale)
                    GoTo NextPeakRefinement ' Тот же левый префикс восстанавливается в ReplayShoulders; неудачная проба не принимается.
                End If
                If refinedFields Is Nothing Then Exit Function
                If Not mSolver.ReplayAcceptedFields(refinedFields, refinedFields.count) Then Exit Function
                checkedLeft = retainedLeft: checkedRight = retainedRight: second = retainedPeak
                Exit For ' Неудача следующего уточнения не отменяет уже проверенные плечи и их фактическую погрешность.
            End If
            expandedReplay = False: replayDivisions = 2
            accuracy = Abs(first.Lambda - second.Lambda)
            If sampling > accuracy Then accuracy = sampling
            accuracy = accuracy + first.uncertainty + second.uncertainty
            mPeakVerificationDetails = mPeakVerificationDetails & " | Погрешность=" & CStr(accuracy) & "; дискретизация=" & CStr(sampling)
            If retainedMaximum - second.Lambda > accuracy Then accuracy = retainedMaximum - second.Lambda
            retainedLeft = checkedLeft: retainedRight = checkedRight: retainedPeak = second
            If mSearchAccuracy.IsRelative Then tolerance = mSearchAccuracy.PeakTolerance(second.Lambda)
            ' Различимые восходящее и нисходящее плечи задают направление. Точность определяющей вершины проверяется при выдаче.
            If mDeferPeakPrecision And Not mRefinesTransversePeak And mDesignHistoryIndex > 0 Then Exit For
            If accuracy <= tolerance Then Exit For
            If mProbeCount + 4 > mProbeBudget Then Exit For
            If first.uncertainty + second.uncertainty >= tolerance And Not mayTighten Then Exit For
            Dim uncertaintyBudget As Double: uncertaintyBudget = 0.2 * tolerance ' Численная чувствительность получает часть заданного допуска пика; сумма дискретизации и обеих неопределённостей по-прежнему обязана укладываться в полный допуск.
            If mayTighten And second.uncertainty > uncertaintyBudget Then
                probeToleranceScale = probeToleranceScale * (uncertaintyBudget / second.uncertainty)
            End If
            first = second
            Set sourceFields = refinedFields: Set sourceTrace = mLimitTrace
            checkedLeft = peakLeft: checkedMiddle = second: checkedRight = peakRight ' Вне новой окрестности сохраняются уже принятые поля, а не пересчитываются широкие плечи.
            precisionRetries = 0 ' Успешно принята новая окрестность; повторы её точности не расходуются неразличимостью уже завершённого интервала.
NextPeakRefinement:
        Next refinement
        If Not mLimitTrace Is Nothing Then refinedDesignLeft = RefinedDesignLeftIndex(mLimitTrace)
    Else
        If Not ReplayShoulders(history, left, middle, right, 2, first, sampling, peakLeft, peakRight) Then Exit Function
        divisions = 4
        Do
            If Not ReplayShoulders(history, left, middle, right, divisions, second, sampling, peakLeft, peakRight, refinedFields, actual, _
                    retainedMaximum:=retainedMaximum, designLeftIndex:=refinedDesignLeft, _
                    retainedPreviousMaximum:=retainedPreviousMaximum) Then Exit Function
            accuracy = Abs(first.Lambda - second.Lambda)
            If sampling > accuracy Then accuracy = sampling
            accuracy = accuracy + first.uncertainty + second.uncertainty
            If mBestLambda - second.Lambda > accuracy Then accuracy = mBestLambda - second.Lambda
            If mSearchAccuracy.IsRelative Then tolerance = mSearchAccuracy.PeakTolerance(second.Lambda)
            If accuracy <= tolerance Then Exit Do
            first = second
            divisions = divisions * 2
        Loop While divisions <= 16
        If accuracy > tolerance Then Exit Function
    End If
    Dim designIndex As Long: designIndex = mDesignHistoryIndex
    If designIndex > sharedPrefix Then designIndex = 0
    If designIndex = 0 And refinedDesignLeft > 0 And mProbeCount < mProbeBudget Then
        If Not VerifyRefinedDesign(refinedFields, refinedDesignLeft, designIndex) Then
            Set mLimitTrace = Nothing
            Exit Function
        End If
    End If
    If keepRight Then left = checkedLeft: right = checkedRight
    mDesignHistoryIndex = designIndex
    mPeak = second: mPeakAccuracy = accuracy: mHasPeak = True
    Set mLimitFields = refinedFields: mLimitResultants = actual
    If keepRight Then RetainVerifiedPeak sharedPrefix, second, accuracy, refinedFields, designIndex
    mBestBeforeCurrent = retainedPreviousMaximum
    mBestLambda = retainedMaximum ' Равновесие удалённого крупного шага остаётся только в оценке погрешности.
    mMeta.SetResult rsSuccess, rcCheckPassed, rkCapacity, _
        "Подтверждён первый максимум прослеженной ветви.", details() & " | Оценка погрешности lambda: " & CStr(accuracy) & _
        " | Координаты плеч: " & CStr(shoulderStart) & ", " & CStr(right.coordinate)
    VerifyScalarPeak = True
End Function

' Выбирает различимое восходящее плечо пологого пика по фактически принятому следу, без интерполяции равновесий.
' Для H используются значения того же принятого пути; координата старого поля не пересчитывается от новой материальной истории.
Private Function SelectPeakAnchor(ByVal history As Collection, ByRef left As TBranchPoint, ByRef middle As TBranchPoint) As Boolean
    If middle.Lambda > left.Lambda + LoadResolution(middle.Lambda) Then SelectPeakAnchor = True: Exit Function
    If mTrace Is Nothing Then Exit Function
    If mTrace.count <> history.count Or middle.historyIndex <> history.count Then Exit Function
    Dim index As Long, fraction As Double, factor As Double, coordinate As Double, field() As Double
    For index = middle.historyIndex - 1 To 1 Step -1
        mTrace.ReadPoint index, fraction, factor
        If fraction <> 1# Then Exit Function
        If middle.Lambda > factor + LoadResolution(middle.Lambda) Then
            If mUsesEnvelopeControl Then
                If Not mSolver.TryReadAcceptedEnvelopeAt(index, history.count, coordinate) Then Exit Function
            Else
                field = history.item(index): coordinate = CoordinateOf(field)
            End If
            If coordinate < middle.coordinate Then
                left.historyIndex = index: left.Lambda = factor: left.coordinate = coordinate: left.uncertainty = 0#
                SelectPeakAnchor = True
                Exit Function
            End If
        End If
    Next index
End Function

' Воспроизводит левые принятые поля, затем рассчитывает более мелкие
' шаги только вперёд. Сравнивает пик с обоими концами с учётом невязки.
' При сохранении спада передаёт последнюю пару точек уточнённой истории.
Private Function ReplayShoulders(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef middle As TBranchPoint, ByRef right As TBranchPoint, ByVal divisions As Long, _
        ByRef peak As TBranchPoint, ByRef sampling As Double, ByRef peakLeft As TBranchPoint, ByRef peakRight As TBranchPoint, _
        Optional ByRef limitFields As Collection = Nothing, _
        Optional ByRef limitResultants As Variant, Optional ByVal keepRight As Boolean = False, _
        Optional ByRef retainedMaximum As Double = 0#, Optional ByRef designLeftIndex As Long = 0, _
        Optional ByRef retainedPreviousMaximum As Double = 0#, Optional ByVal sourceTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal probeToleranceScale As Double = 1#) As Boolean
    mPeakShouldersUnresolved = False: mPeakEndpointBlocked = False
    mPeakNeedsEarlierAnchor = False
    If mTestCapturePeak Then mTestPeakReplay = mTestPeakReplay + 1
    mPeakVerificationDetails = mPeakVerificationDetails & " | Восстановление левого префикса: " & CStr(left.historyIndex)
    If Not mSolver.ReplayAcceptedFields(history, left.historyIndex) Then Exit Function
    mPeakVerificationDetails = mPeakVerificationDetails & "; исходные плечи: " & CStr(left.coordinate) & ", " & CStr(middle.coordinate) & ", " & CStr(right.coordinate)
    Dim start As Double, finish As Double, previousLambda As Double, point As TBranchPoint
    Dim samples() As TBranchPoint, shoulder As Long, i As Long, index As Long
    Dim saveFields As Boolean, refined As Collection, integrated As Collection
    saveFields = Not IsMissing(limitResultants)
    If saveFields Then
        Set refined = New Collection: Set integrated = New Collection
    End If
    Dim field() As Double, resultants() As Double
    ReDim samples(0 To 2 * divisions)
    samples(0) = left: previousLambda = left.Lambda
    For shoulder = 1 To 2
        If shoulder = 1 Then
            start = left.coordinate: finish = middle.coordinate
        Else
            start = middle.coordinate: finish = right.coordinate
        End If
        For i = 1 To divisions
            point.coordinate = start + (finish - start) * i / divisions
            If point.coordinate <= samples(index).coordinate Then
                mProbeDetails = "Уточнённая цель плеча лежит на уже пройденной части деформационной ветви."
                Exit Function
            End If
            mPeakVerificationDetails = mPeakVerificationDetails & " | Проба цели " & CStr(point.coordinate)
            If mProbeCount < mProbeBudget Then mShoulderProbes = mShoulderProbes + 1
            If keepRight And saveFields And shoulder = 2 And i = divisions And index >= 3 Then
                If TryShortenPeakShoulder(point, samples(index - 2), samples(index - 1), samples(index), _
                        refined, probeToleranceScale, right.historyIndex, history) Then GoTo ShoulderSampleSolved
            End If
            If Not ProbeShoulderWithPrediction(history, left, middle, right, point, previousLambda, keepRight, probeToleranceScale) Then Exit Function
ShoulderSampleSolved:
            If Not UpdateTrialCoordinate(point, samples(index).coordinate) Then Exit Function
            If BeyondMaterialLimit() Or point.Lambda > mMaximumLambda Then
                mSolver.DiscardStep
                Exit Function
            End If
            If Not mSolver.TrialLambdaUncertainty(mAbsTol * probeToleranceScale, mRelTol * probeToleranceScale, point.uncertainty) Then
                mSolver.DiscardStep
                mProbeDetails = "Не удалось оценить чувствительность множителя к невязке."
                Exit Function
            End If
            If mTestCapturePeak Then TestRecordPeakProbe left.historyIndex, shoulder, i, point, probeToleranceScale
            If keepRight And point.lambda <= 0# Then
                mSolver.DiscardStep
                Exit Function
            End If
            If saveFields Then
                mSolver.copyTrial field, resultants
                refined.Add field: integrated.Add resultants
            End If
            mSolver.AcceptStep
            index = index + 1
            point.historyIndex = left.historyIndex + index
            samples(index) = point
            mPeakVerificationDetails = mPeakVerificationDetails & ": принято lambda=" & CStr(point.Lambda) & "; неопределённость=" & CStr(point.uncertainty)
            If mRefinesTransversePeak And keepRight And divisions = 2 And Not mSearchAccuracy.StopAfterFirstPeak Then
                If index = 1 And probeToleranceScale >= 1# Then
                    If point.uncertainty > 0.5 * mSearchAccuracy.PeakTolerance(point.Lambda) Then
                        mPeakShouldersUnresolved = True
                        Exit Function
                    End If
                End If
                If index = 2 And probeToleranceScale >= 0.1 Then
                    If samples(2).Lambda < samples(1).Lambda And samples(1).Lambda < samples(0).Lambda Then
                        If samples(2).Lambda + samples(2).uncertainty < samples(0).Lambda - samples(0).uncertainty Then
                            mPeakEndpointBlocked = True: mPeakNeedsEarlierAnchor = True
                            Exit Function
                        End If
                    End If
                End If
            End If
            previousLambda = point.Lambda
        Next i
    Next shoulder
    Dim peakIndex As Long, lower As Double
    For i = 1 To index - 1
        point = samples(i): lower = point.Lambda - point.uncertainty
        If lower > samples(i - 1).Lambda + samples(i - 1).uncertainty And _
                lower > samples(i + 1).Lambda + samples(i + 1).uncertainty Then
            If Not PeakAboveEndpoints(left, point, samples(index)) Then
                mPeakEndpointBlocked = True ' Внутренние соседние интервалы разделены; препятствием является выбранный внешний конец.
                If Not keepRight Then Exit Function
            ElseIf peakIndex = 0 Then
                peakIndex = i
                If Not keepRight Then Exit For
            ElseIf lower > samples(peakIndex).Lambda + samples(peakIndex).uncertainty Then
                peakIndex = i ' Больший максимум должен различаться с учётом невязки.
            End If
        End If
    Next i
    mPeakVerificationDetails = mPeakVerificationDetails & " | Выбранный внутренний индекс максимума: " & CStr(peakIndex)
    If peakIndex = 0 And keepRight And index >= 2 And Not mUsesEnvelopeControl Then
        If UsesRefinedTransverseShoulders() Then
            If samples(0).Lambda - samples(0).uncertainty > samples(1).Lambda + samples(1).uncertainty And _
                    samples(1).Lambda - samples(1).uncertainty > samples(2).Lambda + samples(2).uncertainty Then
                ' Два различимых нисходящих шага показывают, что вершина осталась снаружи.
                mPeakEndpointBlocked = True
                mPeakVerificationDetails = mPeakVerificationDetails & " | Два нисходящих шага от левой границы."
                Exit Function
            End If
        End If
    End If
    If peakIndex = 0 Then
        mPeakShouldersUnresolved = True ' Все четыре пробы сошлись, но интервалы нагрузки не разделяют внутренний максимум.
        Exit Function
    End If

    peak = samples(peakIndex): peakLeft = samples(peakIndex - 1): peakRight = samples(peakIndex + 1)
    Dim dropLeft As Double, dropRight As Double
    dropLeft = peak.Lambda - samples(peakIndex - 1).Lambda + samples(peakIndex - 1).uncertainty
    dropRight = peak.Lambda - samples(peakIndex + 1).Lambda + samples(peakIndex + 1).uncertainty
    sampling = GeomMax(dropLeft, dropRight)
    If saveFields Then
        Set limitFields = New Collection
        Dim j As Long, fieldCount As Long
        fieldCount = peakIndex
        If keepRight Then fieldCount = index
        For j = 1 To left.historyIndex: limitFields.Add history.item(j): Next j
        Dim trace As CCoupledLoadTrace: Set trace = sourceTrace
        If trace Is Nothing Then Set trace = mTrace
        retainedMaximum = PrefixMaximumLambda(left.historyIndex, trace): designLeftIndex = 0 ' Удалённые промежуточные поля не остаются подтверждённой границей нагрузки.
        For j = 1 To fieldCount
            limitFields.Add refined.item(j)
            retainedPreviousMaximum = retainedMaximum
            retainedMaximum = GeomMax(retainedMaximum, samples(j).Lambda)
            If designLeftIndex = 0 And samples(j - 1).Lambda < 1# And samples(j).Lambda >= 1# Then _
                designLeftIndex = left.historyIndex + j - 1
        Next j
        If Not trace Is Nothing Then
            Set mLimitTrace = trace.CopyPrefix(left.historyIndex)
            For j = 1 To fieldCount: mLimitTrace.Add 1#, samples(j).Lambda: Next j
        End If
        limitResultants = integrated.item(fieldCount)
        If keepRight Then
            left = samples(index - 1) ' Пара сохранённых полей нужна для выбора меры после максимума.
            right = samples(index)
        End If
    End If
    ReplayShoulders = True

End Function

' Находит восходящий интервал lambda = 1 во всём сохраняемом следе после нескольких локальных уточнений плеч.
Private Function RefinedDesignLeftIndex(ByVal trace As CCoupledLoadTrace) As Long
    Dim i As Long, fraction As Double, factor As Double, previousFraction As Double, previous As Double
    For i = 1 To trace.count
        trace.ReadPoint i, fraction, factor
        If i > 1 And previousFraction = 1# And fraction = 1# And previous < 1# And factor >= 1# Then
            RefinedDesignLeftIndex = i - 1
            Exit Function
        End If
        previousFraction = fraction: previous = factor
    Next i
End Function

' Сохраняет точный префикс наибольшего уточнённого максимума; последующие поля не входят в его материальную историю.
' Погрешность включает верхние оценки остальных проверенных максимумов той же сохраняемой ветви.
Private Sub RetainVerifiedPeak(ByVal sharedPrefix As Long, ByRef point As TBranchPoint, ByVal accuracy As Double, _
        ByVal fields As Collection, ByVal designIndex As Long)
    If mTrace Is Nothing Or mLimitTrace Is Nothing Then Exit Sub
    If Not mVerifiedPeakFields Is Nothing Then
        If mVerifiedPeak.historyIndex > sharedPrefix Then Set mVerifiedPeakFields = Nothing ' Замена уточняемого хвоста отменяет его прежний кандидат.
    End If
    If Not mVerifiedPeakFields Is Nothing Then
        If mVerifiedPeak.Lambda >= point.Lambda Then
            mVerifiedPeakAccuracy = GeomMax(mVerifiedPeakAccuracy, point.Lambda + accuracy - mVerifiedPeak.Lambda)
            Exit Sub
        End If
        accuracy = GeomMax(accuracy, mVerifiedPeak.Lambda + mVerifiedPeakAccuracy - point.Lambda)
    End If
    mVerifiedPeak = point: mVerifiedPeakAccuracy = accuracy
    mVerifiedPeakDesignIndex = 0
    If designIndex > 0 And designIndex <= point.historyIndex Then mVerifiedPeakDesignIndex = designIndex
    Set mVerifiedPeakFields = New Collection
    Dim i As Long
    For i = 1 To point.historyIndex: mVerifiedPeakFields.Add fields.item(i): Next i
    Set mVerifiedPeakTrace = mLimitTrace.CopyPrefix(point.historyIndex)
End Sub

' Сравнивает верхнюю оценку отложенного пика с допустимой точностью выдачи текущей нагрузки.
Private Function PriorPeakCanGovern(ByVal factor As Double) As Boolean
    If Not mDeferPeakPrecision Or mVerifiedPeakFields Is Nothing Or factor <= 0# Then Exit Function
    Dim tolerance As Double
    tolerance = mSearchAccuracy.MaterialTolerance(factor, factor, verifiedDesignLoad:=(mDesignHistoryIndex > 0))
    PriorPeakCanGovern = (mVerifiedPeak.Lambda + mVerifiedPeakAccuracy > factor + tolerance)
End Function

' Возвращает максимум после локализованного первого материального предела на продолженной допустимой ветви.
' Непроверенный спад, больший поздний узел, недостаточная точность или невоспроизводимое поле сохраняют NumFail.
Private Function CompleteVerifiedPeak(ByVal history As Collection, ByVal lastBeforeEvent As Long, ByVal eventUpper As Double) As Boolean
    If mVerifiedPeakFields Is Nothing Or mVerifiedPeakTrace Is Nothing Then Exit Function
    NotifyProgress
    If mUnverifiedDecline Or mVerifiedPeak.historyIndex > lastBeforeEvent Then Exit Function
    Dim tolerance As Double: tolerance = mLambdaTolerance
    If mSearchAccuracy.IsRelative Then tolerance = mSearchAccuracy.PeakTolerance(mVerifiedPeak.Lambda)
    If mVerifiedPeakAccuracy > tolerance Then
        mGoverningPeakUnresolved = mDeferPeakPrecision
        Exit Function
    End If
    If mBestLambda > mVerifiedPeak.Lambda + mVerifiedPeakAccuracy Then Exit Function
    Dim boundedPeakUpper As Double: boundedPeakUpper = mVerifiedPeak.Lambda + mVerifiedPeakAccuracy
    mPeakVerificationDetails = mPeakVerificationDetails & " | Завершение подтверждённого пика: lambda=" & CStr(mVerifiedPeak.Lambda) & _
        "; погрешность=" & CStr(mVerifiedPeakAccuracy) & "; верх конечного участка=" & CStr(eventUpper) & "; верх пика=" & CStr(boundedPeakUpper)
    If eventUpper > boundedPeakUpper Then Exit Function ' Конечное состояние укладывается в уже подтверждённую верхнюю оценку максимума.
    If mProbeCount >= mProbeBudget Then Exit Function
    If Not mSolver.ReplayAcceptedFields(mVerifiedPeakFields, mVerifiedPeakFields.count - 1) Then GoTo RestoreTail
    Dim point As TBranchPoint, field() As Double, checked() As Double, actual() As Double, i As Long
    Dim load(1 To COMPONENT_COUNT) As Double, seed As Variant
    field = mVerifiedPeakFields.item(mVerifiedPeakFields.count)
    For i = 1 To COMPONENT_COUNT: load(i) = mOffset(i) + mVerifiedPeak.Lambda * mDirection(i): Next i
    seed = field: mProbeCount = mProbeCount + 1: point.Lambda = mVerifiedPeak.Lambda
    If Not mSolver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), _
            mAbsTol, mRelTol, 1, initialField:=seed) Then GoTo RestoreTail ' Проверяется исходный пробный шаг пика от его предшествующей истории.
    If Abs(point.Lambda - mVerifiedPeak.Lambda) > LoadResolution(mVerifiedPeak.Lambda) Or BeyondMaterialLimit() Then GoTo RestoreTail
    mSolver.copyTrial checked, actual
    For i = 1 To UBound(field)
        If checked(i) <> field(i) Then GoTo RestoreTail ' Равновесие соседнего поля не подтверждает сохранённую точку максимума.
    Next i
    mSolver.DiscardStep ' Принятое поле проверено как тот же пробный шаг; дополнительное обновление ASD от истории самого пика не выполняется.
    If Not mSolver.ReplayAcceptedFields(mVerifiedPeakFields, mVerifiedPeakFields.count) Then GoTo RestoreTail
    mPeak = mVerifiedPeak: mPeakAccuracy = mVerifiedPeakAccuracy: mHasPeak = True
    Set mLimitFields = mVerifiedPeakFields: Set mLimitTrace = mVerifiedPeakTrace
    mLimitResultants = actual: mDesignHistoryIndex = mVerifiedPeakDesignIndex
    mMeta.SetResult rsSuccess, rcCheckPassed, rkCapacity, _
        "Подтверждён максимум нагрузки допустимой ветви, завершённой предельной деформацией материала.", details() & _
        " | Определяющий максимум lambda: " & CStr(mPeak.Lambda) & "; оценка погрешности: " & CStr(mPeakAccuracy)
    CompleteVerifiedPeak = True
    Exit Function
RestoreTail:
    mSolver.DiscardStep
    If Not mSolver.ReplayAcceptedFields(history, history.count) Then mProbeDetails = "Не удалось восстановить допустимый хвост после проверки кандидата максимума."
End Function

' Вычисляет подтверждённую нагрузку только по сохраняемому префиксу, включая максимум до локального спада.
' Без журнала левое поле непосредственно предшествует текущему и используется сохранённая общая граница.
Private Function PrefixMaximumLambda(ByVal lastIndex As Long, Optional ByVal sourceTrace As CCoupledLoadTrace = Nothing) As Double
    Dim trace As CCoupledLoadTrace: Set trace = sourceTrace
    If trace Is Nothing Then Set trace = mTrace
    If trace Is Nothing Then
        PrefixMaximumLambda = mBestBeforeCurrent
        Exit Function
    End If
    Dim i As Long, fraction As Double, factor As Double
    For i = 1 To lastIndex
        trace.ReadPoint i, fraction, factor
        If fraction = 1# And factor > PrefixMaximumLambda Then PrefixMaximumLambda = factor
    Next i
End Function

' Уточняет первое пересечение по возрастающей деформационной координате.
' Позднее событие сохраняет как диагностику, если был достигнут больший
' допустимый множитель или положение относительно единицы не определено.
Private Function ResolveMaterialCrossing(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef right As TBranchPoint) As Boolean
    Dim eventState As TMaterialCrossing, refined As New Collection, multipliers As New Collection
    Dim actual() As Double: actual = mCurrentResultants
    eventState.Admissible = left: eventState.Exceeded = right
    If Not RefineMaterialCrossing(eventState, refined, multipliers, actual) Then
        mSolver.DiscardStep
        If refined.count = 0 Then Exit Function
        If mSolver.ReplayAcceptedFields(history, left.historyIndex) Then Exit Function
        StopSearch "Не удалось восстановить принятую историю после уточнения материального предела."
        ResolveMaterialCrossing = True
        Exit Function
    End If

    Dim factor As Variant
    For Each factor In multipliers
        If factor > mBestLambda Then mBestLambda = factor
    Next factor
    Dim low As Double, high As Double, lowerBound As Double, upperBound As Double
    low = eventState.Admissible.Lambda: high = eventState.Exceeded.Lambda
    mMaterialEventPoint = eventState.criticalPoint: mMaterialEventKind = eventState.criticalKind
    lowerBound = GeomMin(low - eventState.Admissible.uncertainty, high - eventState.Exceeded.uncertainty)
    upperBound = GeomMax(low + eventState.Admissible.uncertainty, high + eventState.Exceeded.uncertainty)
    If eventState.NumericallyLocalized Then
        mMaterialEventDetails = "Материальное ограничение локализовано по допустимой точке: lambda=" & CStr(low) & _
            "; фактическое отношение деформации к пределу=" & CStr(eventState.AdmissibleRatio) & _
            "; оценка нагрузки=[" & CStr(lowerBound) & ", " & CStr(upperBound) & _
            "]; решённая контрольная точка за предельной деформацией не требуется."
    Else
        mMaterialEventDetails = "Арматурное событие: lambda до = " & CStr(low) & ", lambda после = " & CStr(high) & _
            ". Координата деформации: [" & CStr(eventState.Admissible.coordinate) & ", " & CStr(eventState.Exceeded.coordinate) & _
            "]. Точка арматуры: " & CStr(eventState.criticalPoint) & "; отношения деформаций к пределам: " & _
            CStr(eventState.AdmissibleRatio) & " и " & CStr(eventState.ExceededRatio) & _
            "; оценка интервала lambda: [" & CStr(lowerBound) & ", " & CStr(upperBound) & "]"
    End If
    mMaterialEventDetails = CoupledPhysicalLimitText(mMaterialEventDetails, eventState.criticalKind)
    Dim reason As String
    Dim materialAwaitingPeak As Boolean
    materialAwaitingPeak = (Not eventState.NumericallyLocalized And high <= low) Or _
        mFollowingLocalPeak Or low + LoadResolution(low) < mBestLambda Or PriorPeakCanGovern(low)
    If materialAwaitingPeak Then
        reason = "Достигнута предельная деформация арматуры после максимума или снижения нагрузки. Определяющий предел требует проверки."
    ElseIf lowerBound <= 1# And upperBound >= 1# And (mDesignHistoryIndex = 0 Or low <= 1#) Then
        reason = "Достигнута предельная деформация арматуры. Интервал её достижения охватывает расчётную нагрузку (lambda = 1)."
    End If
    mMaterialEventDetails = mMaterialEventDetails & " | Решение материального интервала: допустимая lambda=" & CStr(low) & _
        "; после локального пика=" & CStr(mFollowingLocalPeak) & "; наибольшая допустимая lambda=" & CStr(mBestLambda) & _
        "; исходная нагрузка проверена=" & CStr(mDesignHistoryIndex > 0) & "; причина дополнительной проверки=" & reason
    reason = CoupledPhysicalLimitText(reason, eventState.criticalKind)
    If eventState.NumericallyLocalized And materialAwaitingPeak Then _
        reason = "Материальное ограничение локализовано по допустимой точке с заданной точностью деформации. Определяющий максимум нагрузки требует проверки."
    Dim i As Long
    If Len(reason) > 0 Then
        For i = 1 To refined.count: history.Add refined.item(i): Next i ' Эти допустимые подшаги уже приняты материалом при уточнении интервала.
        If Not mTrace Is Nothing Then
            For Each factor In multipliers: mTrace.Add 1#, factor: Next factor
        End If
        Set mCurrentFields = history: mCurrentResultants = actual
        If Not CompleteVerifiedPeak(history, left.historyIndex, upperBound) Then _
            StopSearch reason, materialAwaitingPeak:=materialAwaitingPeak
    Else
        Set mLimitFields = New Collection
        For i = 1 To left.historyIndex: mLimitFields.Add history.item(i): Next i
        For i = 1 To refined.count: mLimitFields.Add refined.item(i): Next i
        If Not mTrace Is Nothing Then
            Set mLimitTrace = mTrace.CopyPrefix(left.historyIndex)
            For Each factor In multipliers: mLimitTrace.Add 1#, factor: Next factor
        End If
        If mDesignHistoryIndex = 0 And low > 1# And Not mLimitTrace Is Nothing Then
            Dim designLeft As Long: designLeft = RefinedDesignLeftIndex(mLimitTrace)
            If designLeft > 0 And mProbeCount < mProbeBudget Then
                If Not VerifyRefinedDesign(mLimitFields, designLeft, mDesignHistoryIndex) Then
                    Set mLimitFields = Nothing: Set mLimitTrace = Nothing
                    StopSearch "Не удалось восстановить допустимую историю после проверки расчётного сочетания у материального предела."
                    ResolveMaterialCrossing = True
                    Exit Function
                End If
            End If
        End If
        mMaterialLow = low: mMaterialHigh = high: mMaterialPoint = eventState.criticalPoint
        mMaterialKind = eventState.criticalKind
        mLimitResultants = actual
        mMeta.SetResult rsCheckFailed, rcPhysicalLimitExceeded, rkCapacity, _
            CoupledPhysicalLimitText("Достигнута предельная деформация арматуры на возрастающем участке.", eventState.criticalKind), details()
    End If
    If eventState.NumericallyLocalized Then
        If mHasPeak Then
            mMeta.resultComment = "Подтверждён максимум допустимой ветви; конечное материальное ограничение локализовано с заданной точностью деформации."
        ElseIf mMaterialPoint > 0 Then
            mMeta.resultComment = "Материальное ограничение локализовано по допустимой точке с заданной точностью деформации."
        End If
    End If
    ResolveMaterialCrossing = True
End Function

' Сохраняет только допустимые подшаги. После их принятия правое плечо
' рассчитывается повторно, поскольку изменилось состояние материалов.
Private Function RefineMaterialCrossing(ByRef eventState As TMaterialCrossing, ByVal refined As Collection, _
        ByVal multipliers As Collection, ByRef actual() As Double) As Boolean
    Dim low As TBranchPoint, high As TBranchPoint, point As TBranchPoint
    Dim lowField() As Double, highField() As Double, guess() As Double, probeResultants() As Double
    Dim useFieldPrediction As Boolean: useFieldPrediction = mSolver.HasPrincipalBoundaries
    Dim seed As Variant, seedLambda As Double, degree As Long
    ' Два решённых поля задают только прогноз; равновесие и материал проверяются от текущей принятой истории.
    low = eventState.Admissible: high = eventState.Exceeded
    If low.Lambda <= 0# Or high.coordinate <= low.coordinate Then Exit Function
    eventState.AdmissibleRatio = mSolver.GoverningMaterialUse(True)
    If eventState.AdmissibleRatio > 1# Or Not ReadMaterialTrialBound(high) Then Exit Function
    eventState.ExceededRatio = mSolver.GoverningMaterialUse(False, eventState.criticalPoint, eventState.criticalKind)
    If eventState.ExceededRatio <= 1# Or eventState.criticalPoint = 0 Then Exit Function
    If useFieldPrediction Then
        mSolver.CopyAccepted lowField: mSolver.copyTrial highField, probeResultants
    End If
    mSolver.DiscardStep
    low.uncertainty = GeomMax(low.uncertainty, LoadResolution(low.Lambda))
    Dim tolerance As Double, coordinateTolerance As Double
    tolerance = mSearchAccuracy.MaterialTolerance(low.Lambda, high.Lambda)
    coordinateTolerance = (high.coordinate - low.coordinate) * MIN_STEP_RATIO ' Плато lambda тоже требует локализации деформации.
    Dim attempt As Long, field() As Double, ratio As Double
    Dim previousLow As TBranchPoint, previousRatio As Double, nearUncertainty As Double
    For attempt = 1 To STEP_LIMIT
        If mSearchAccuracy.IsRelative Then tolerance = mSearchAccuracy.MaterialTolerance(low.Lambda, high.Lambda)
        If high.coordinate - low.coordinate <= coordinateTolerance And Abs(high.Lambda - low.Lambda) <= tolerance Then
            eventState.Admissible = low: eventState.Exceeded = high
            RefineMaterialCrossing = True
            Exit Function
        End If
        point.coordinate = low.coordinate + 0.5 * (high.coordinate - low.coordinate)
        If point.coordinate <= low.coordinate Or point.coordinate >= high.coordinate Then Exit Function
        If useFieldPrediction Then
            ReDim guess(1 To UBound(lowField))
            For degree = 1 To UBound(lowField): guess(degree) = lowField(degree) + 0.5 * (highField(degree) - lowField(degree)): Next degree
            seed = guess: seedLambda = low.Lambda + 0.5 * (high.Lambda - low.Lambda)
            If Not probe(point, seedLambda, keepYieldControl:=True, initialField:=seed, allowHybridRecovery:=mSolver.SupportsHybridRecovery, _
                    acceptedLambda:=low.Lambda) Then Exit Function
        Else
            If Not probe(point, low.Lambda, keepYieldControl:=True, acceptedLambda:=low.Lambda) Then Exit Function
        End If
        If Not UpdateTrialCoordinate(point, low.coordinate) Then Exit Function
        If point.coordinate >= high.coordinate Then
            mSolver.DiscardStep
            mProbeDetails = "Фактическая мера промежуточной пробы вышла за правое плечо материального предела."
            Exit Function
        End If
        If Not ReadMaterialTrialBound(point) Then Exit Function
        Dim candidatePoint As Long, candidateKind As ECoupledPhysicalLimitKind
        ratio = mSolver.GoverningMaterialUse(False, candidatePoint, candidateKind)
        If ratio > 1# Then
            high = point: eventState.ExceededRatio = ratio
            If useFieldPrediction Then mSolver.copyTrial highField, probeResultants
            eventState.criticalPoint = candidatePoint: eventState.criticalKind = candidateKind
        Else
            previousLow = low: previousRatio = eventState.AdmissibleRatio
            low = point: eventState.AdmissibleRatio = ratio
            mSolver.copyTrial field, actual
            If useFieldPrediction Then lowField = field
            mSolver.AcceptStep
            refined.Add field: multipliers.Add low.Lambda
            If TryEstimateMaterialProximity(previousLow, low, previousRatio, ratio, nearUncertainty) Then
                low.uncertainty = nearUncertainty
                eventState.Admissible = low: eventState.Exceeded = low
                eventState.AdmissibleRatio = ratio: eventState.ExceededRatio = 0#
                eventState.NumericallyLocalized = True
                eventState.criticalPoint = candidatePoint: eventState.criticalKind = candidateKind
                mMaterialProximityReached = True
                RefineMaterialCrossing = True
                Exit Function ' Допустимый подшаг завершён; повторно решать запредельное плечо не требуется.
            End If
            If useFieldPrediction Then
                seed = highField: seedLambda = high.Lambda
                If Not probe(high, seedLambda, keepYieldControl:=True, initialField:=seed, allowHybridRecovery:=mSolver.SupportsHybridRecovery, _
                        acceptedLambda:=low.Lambda) Then Exit Function
            Else
                If Not probe(high, low.Lambda, keepYieldControl:=True, acceptedLambda:=low.Lambda) Then Exit Function
            End If
            If Not UpdateTrialCoordinate(high, low.coordinate) Then Exit Function
            If Not ReadMaterialTrialBound(high) Then Exit Function
            eventState.ExceededRatio = mSolver.GoverningMaterialUse(False, eventState.criticalPoint, eventState.criticalKind)
            If eventState.ExceededRatio <= 1# Then Exit Function
            If useFieldPrediction Then mSolver.copyTrial highField, probeResultants
        End If
        mSolver.DiscardStep
    Next attempt
End Function

' Проверяет область поиска и оценивает влияние невязки около единицы.
Private Function ReadMaterialTrialBound(ByRef point As TBranchPoint) As Boolean
    If point.Lambda <= 0# Or point.Lambda > mMaximumLambda Then Exit Function
    point.uncertainty = LoadResolution(point.Lambda)
    If Abs(point.Lambda - 1#) <= 0.05 Then
        Dim uncertainty As Double
        If Not mSolver.TrialLambdaUncertainty(mAbsTol, mRelTol, uncertainty) Then Exit Function
        point.uncertainty = uncertainty ' Сопряжённая оценка учитывает заданный силовой допуск и фактическую систему; общий порог различения шагов не является её нижней границей.
    End If
    ReadMaterialTrialBound = True
End Function

' Определяет превышение по пробной точке до фиксации истории.
Private Function BeyondMaterialLimit() As Boolean
    If Not mReinforcement Is Nothing Then BeyondMaterialLimit = (mSolver.GoverningMaterialUse(False) > 1#)
End Function

' Считывает выбранную физическую меру из поля.
Private Function CoordinateOf(ByRef field() As Double) As Double
    Dim i As Long
    For i = 1 To mSolver.PhysicalDegreeCount: CoordinateOf = CoordinateOf + mProjection(i) * field(i): Next i
End Function

' Выделяет изменение множителя для выбора пробного интервала. В итоговой
' проверке дополнительно используется чувствительность к невязке.
Private Function LoadResolution(ByVal Lambda As Double) As Double
    LoadResolution = 8# * mRelTol * (1# + Abs(Lambda))
End Function

' Восстанавливает точное равновесие при полностью приложенной постоянной части пути.
' Интерполяция с неположительной пробой задаёт только прогноз. Принятая история до проверки не изменяется.
Private Function TryZeroLoadPoint(ByVal history As Collection, ByRef current As TBranchPoint, ByRef trial As TBranchPoint) As Boolean
    Dim crossed() As Double, actual() As Double
    mSolver.copyTrial crossed, actual
    mSolver.DiscardStep
    TryZeroLoadPoint = TryProjectedZeroLoad(history, current, trial, crossed, current.Lambda / (current.Lambda - trial.Lambda))
End Function

' При последовательном спаде решает граничное равновесие, если секущая до нуля укладывается в обычный пространственный шаг.
Private Function TryApproachZeroLoad(ByVal history As Collection, ByRef current As TBranchPoint, ByRef trial As TBranchPoint, _
        ByVal increment As Double, ByRef attemptedIndex As Long) As Boolean
    If mTrace Is Nothing Or current.historyIndex < 3 Or current.Lambda <= 0# Then Exit Function
    Dim fraction As Double, prior As Double, older As Double, gap As Double, previous() As Double
    mTrace.ReadPoint current.historyIndex - 1, fraction, prior
    If fraction <> 1# Then Exit Function
    gap = prior - current.Lambda
    If gap < current.Lambda Then Exit Function
    mTrace.ReadPoint current.historyIndex - 2, fraction, older
    If fraction <> 1# Or older <= prior Then Exit Function
    previous = history(current.historyIndex - 1)
    If Not TryProjectedZeroLoad(history, current, trial, previous, -current.Lambda / gap, increment, attemptedIndex) Then Exit Function
    If BeyondMaterialLimit() Then
        mSolver.DiscardStep
    Else
        TryApproachZeroLoad = True
    End If
End Function

' Прогноз задаёт начальное поле. Проверяются точные шесть целевых усилий, пространственная близость и направление.
Private Function TryProjectedZeroLoad(ByVal history As Collection, ByRef current As TBranchPoint, ByRef trial As TBranchPoint, _
        ByRef reference() As Double, ByVal portion As Double, Optional ByVal maximumDistance As Double = 0#, _
        Optional ByRef attemptedIndex As Long = 0) As Boolean
    If mProbeCount >= mProbeBudget Or mSolver.WallTimeExpired Then Exit Function
    Dim anchor() As Double, attempted As Boolean, solved As Boolean
    anchor = history(current.historyIndex)
    solved = mSolver.TryFixedOffsetBoundary(mOffset, anchor, reference, portion, maximumDistance, mAbsTol, mRelTol, mMaxIterations, attempted)
    If attempted Then attemptedIndex = current.historyIndex: mProbeCount = mProbeCount + 1
    If Not solved Then Exit Function
    If Not UpdateTrialCoordinate(trial, current.coordinate) Then mSolver.DiscardStep: Exit Function
    trial.Lambda = 0#: trial.uncertainty = LoadResolution(0#)
    TryProjectedZeroLoad = True
End Function

' Принимает решённую границу ветви и проверяет штатные критерии материала и спада на этом шаге.
Private Sub FinishZeroLoadPoint(ByVal history As Collection, ByRef previous As TBranchPoint, ByRef point As TBranchPoint)
    Dim previousUse As Double
    If Not mReinforcement Is Nothing Then previousUse = mSolver.GoverningMaterialUse(True)
    AcceptPoint history, point
    If TryCompleteNearMaterial(history, previous, point, previousUse) Then Exit Sub
    If TryCompleteFirstPeak(history, point) Then Exit Sub
    If TryStoredDrop(history, mTrace, point, history, False) Then Exit Sub
    NotifyProgress history, mTrace
    StopSearch "Решено равновесие при нулевой переменной нагрузке и полной постоянной части.", _
        "Достигнуто " & ChrW$(&H3BB) & " = 0", unfinishedCode:=rcLoadPathReturnedToZero
End Sub

' Отклоняет пробу за установленной пользователем границей множителя
' и сохраняет достигнутую допустимую нагрузку в диагностике.
Private Sub StopAtSearchBound()
    mSolver.DiscardStep
    mMeta.SetResult rsNumericalFailure, rcSearchBoundReached, rkCapacity, _
        "Достигнута граница Capacity.MaxLambda до подтверждения предельного состояния.", details()
End Sub

' Сохраняет численную неопределённость и достигнутую допустимую нагрузку.
Private Sub StopSearch(ByVal reason As String, Optional ByVal stopCause As String = "NumFail", _
        Optional ByVal materialAwaitingPeak As Boolean = False, Optional ByVal unfinishedCode As EResultCode = rcNumericalFailure)
    If stopCause = "NumFail" And mProbeCount >= mProbeBudget Then stopCause = "Лимит проб"
    Dim timedOut As Boolean: timedOut = mSolver.WallTimeExpired
    If timedOut Then stopCause = mSolver.WallTimeLimitComment
    Dim passedPeak As Boolean, verifiedPeak As Boolean, nearMaterial As Boolean
    passedPeak = (mLocalPeak > 0#)
    If Not mVerifiedPeakFields Is Nothing Then
        passedPeak = True
        verifiedPeak = (mVerifiedPeakAccuracy <= mSearchAccuracy.PeakTolerance(mVerifiedPeak.Lambda))
    End If
    If Not mReinforcement Is Nothing Then nearMaterial = mSearchAccuracy.IsMaterialStrainLocalized(mSolver.GoverningMaterialUse(True))
    If mRefinesGoverningPeak Then materialAwaitingPeak = True
    Dim descending As Boolean, rawDecline As Boolean
    descending = CurrentBranchDescending(): rawDecline = (mUnverifiedDips > 0)
    SelectReachedHistory
    ReadSelectedStopStage passedPeak, rawDecline, descending, verifiedPeak, nearMaterial, materialAwaitingPeak
    Dim comment As String
    comment = mSearchAccuracy.UnfinishedComment(stopCause, passedPeak, descending, verifiedPeak, _
        nearMaterial, rawDecline, materialAwaitingPeak)
    Dim diagnostic As String: diagnostic = details() & " | Причина остановки: " & reason
    If Not mReachedTrace Is Nothing Then diagnostic = diagnostic & " | Сохранена равновесная ветвь уточнения ASD, состояний: " & CStr(mReachedTrace.Count)
    If Len(mTurnMaterialAdvance) > 0 Then diagnostic = diagnostic & " | " & mTurnMaterialAdvance
    If timedOut Then
        mMeta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, comment, diagnostic
    Else
        mMeta.SetResult rsNumericalFailure, unfinishedCode, rkCapacity, comment, diagnostic
    End If
End Sub

' Записывает выбранную управляемую величину и область проверенной ветви.
Private Function details() As String
    details = "Мера деформации: " & mControlName & "; наибольший допустимый lambda: " & CStr(BestAdmissibleLambda) & _
        "; равновесие при lambda = 1 подтверждено: " & CStr(mDesignHistoryIndex > 0) & "; проб: " & CStr(mProbeCount)
    If mRecoveryEntryIndex > 0 Then details = details & "; ранняя передача по полю " & CStr(mRecoveryEntryIndex) & "; этапов раннего продолжения " & CStr(mRecoveryStages)
    If mUnverifiedDips > 0 Then details = details & "; неподтверждённых спадов: " & CStr(mUnverifiedDips) & _
        "; восстановлений после них: " & CStr(mRecoveredDips)
    If mUnverifiedDecline Then details = details & "; текущий спад не является подтверждённым физическим пределом"
    If mFieldControlChanges > 0 Then details = details & "; смен пространственной меры после отказа: " & CStr(mFieldControlChanges)
    If mHybridRecoveryProbes > 0 Then details = details & "; проб полного разностного резерва после деления шага: " & _
        CStr(mHybridRecoveryProbes) & "; принято после него: " & CStr(mHybridRecoveredPoints) & _
        "; последняя цель резерва: " & CStr(mLastHybridTarget)
    If mUnresolvedLoadRetries > 0 Then details = details & "; повторов после неразличимого изменения lambda: " & CStr(mUnresolvedLoadRetries)
    If mYieldRecoveryProbes > 0 Then details = details & "; проб смены меры: " & CStr(mYieldRecoveryProbes) & _
        "; принято после смены меры: " & CStr(mYieldRecoveredPoints)
    If mSpatialReversalsRejected > 0 Then details = details & "; обратных пространственных приращений отклонено: " & CStr(mSpatialReversalsRejected)
    If mPrincipalCornerProbes > 0 Then details = details & "; проб материального перехода: " & CStr(mPrincipalCornerProbes) & _
        "; подтверждённых переходов: " & CStr(mPrincipalCorners) & "; прогнозов из проверочного равновесия: " & CStr(mCornerProbeSeeds)
    If mMaterialGrowthActive Then details = details & "; расширений шага CDP: " & CStr(mMaterialStepExpansions) & _
        "; наибольший принятый шаг после CDP: " & CStr(mMaterialMaximumStep)
    If mEnvelopeProbes > 0 Then details = details & "; проб материальной координаты: " & CStr(mEnvelopeProbes) & _
        "; восстановлений по ней: " & CStr(mEnvelopeRecoveries)
    If mUsesEnvelopeControl Then details = details & "; последующие шаги и плечи проверяются по H"
    If mEnvelopeDepartures > 0 Then details = details & "; возвратов к пространственной мере после остановки H: " & CStr(mEnvelopeDepartures)
    If mDepartureRecoveryProbes > 0 Then details = details & "; материальных резервов после остановки H: " & _
        CStr(mDepartureRecoveryProbes) & "; принято после них: " & CStr(mDepartureRecoveredPoints)
    If mGuideRecoveryProbes > 0 Then details = details & "; направляющих проб и возвратов: " & CStr(mGuideRecoveryProbes) & _
        "; подтверждённых возвратов к исходной цели: " & CStr(mGuideRecoverySolutions)
    If Len(mPostPeakControlName) > 0 Then details = details & "; пробная мера после максимума: " & mPostPeakControlName & _
        "; принято полей после максимума в новой мере: " & CStr(mPostPeakControlPoints)
    If mFixedYieldRecoveryProbes > 0 Then details = details & _
        "; проверок перехода в исходной мере: " & CStr(mFixedYieldRecoveryProbes)
    If mPostPeakWidePoints > 0 Then details = details & "; принято увеличенных шагов: " & CStr(mPostPeakWidePoints)
    If mCompressionProjectionIndex > 0 Then details = details & _
        "; попытка сокращённой коррекции сжатия от поля " & CStr(mCompressionProjectionIndex)
    If mLocalPeak > 0# Then
        details = details & "; локальный максимум lambda: " & CStr(mLocalPeak) & _
            "; погрешность локального максимума: " & CStr(mLocalPeakAccuracy) & _
            "; максимумов превзойдено после спада: " & CStr(mRecoveredPeaks)
        details = details & "; повторно использовано точек правого плеча: " & CStr(mReusedRightPoints)
        details = details & "; проб при проверке плеч: " & CStr(mShoulderProbes)
    End If
    If mShoulderFieldPredictions > 0 Then details = details & "; прогнозов полей плеч: " & CStr(mShoulderFieldPredictions) & _
        "; возвратов к исходному приближению: " & CStr(mShoulderPredictionFallbacks)
    If mArcRecoveryTried Then details = details & "; вспомогательных проб псевдодуги и повтора: " & CStr(mArcRecoveryProbes)
    If mArcLocalityRecoveryRequests > 0 Then details = details & "; запросов большей пространственной пробы: " & CStr(mArcLocalityRecoveryRequests)
    If mNearArcProbes > 0 Then details = details & "; численно восстановлено близких пространственных проб: " & CStr(mNearArcProbes)
    If mPostPeakArcProjections > 0 Then details = details & "; проекций пространственной постпиковой дуги: " & CStr(mPostPeakArcProjections) & _
        "; принято дуговых полей: " & CStr(mPostPeakArcPoints) & "; масштаб силового допуска дуги: " & CStr(POST_PEAK_ARC_EQUILIBRIUM_SCALE)
    If mSpatialRadiusProbes > 0 Then details = details & "; проб с заданной длиной дуги: " & CStr(mSpatialRadiusProbes) & _
        "; принято: " & CStr(mSpatialRadiusPoints)
    If mTransverseArcSeconds > 0# Then details = details & "; необязательные сдвиговые пробы: " & _
        CStr(mTransverseArcIterations) & " итераций за " & CStr(mTransverseArcSeconds) & " с"
    If mForceGuideProbes > 0 Then details = details & "; конечных силовых и деформационных проб: " & CStr(mForceGuideProbes) & _
        "; возвращено деформационных кандидатов: " & CStr(mForceGuideReturns)
    If mCompressionControlProbes > 0 Then details = details & "; проб текущей меры сжатия ASD: " & CStr(mCompressionControlProbes) & _
        "; принято по ней: " & CStr(mCompressionControlPoints) & "; поворотов проверено уточнением: " & CStr(mCompressionCorners) & _
        "; из них четырьмя ступенями: " & CStr(mCompressionQuarterCorners) & "; " & mCompressionControlDetails
    If mCompressionFiniteProbes > 0 Then details = details & "; конечных материальных резервов: " & CStr(mCompressionFiniteProbes) & _
        "; принято после них: " & CStr(mCompressionFinitePoints)
    If mCompressionLargeSteps > 0 Then details = details & "; укрупнённых материальных ступеней с полушагами: " & CStr(mCompressionLargeSteps) & _
        "; наибольшая полная ступень: " & CStr(mCompressionMaximumStep)
    If mPostPeakArcTried Then details = details & "; пространственный резерв запрошен: " & CStr(mPostPeakArcTried) & _
        "; индекс начала резерва: " & CStr(mPostPeakArcStartIndex) & "; причина включения: " & mPostPeakArcReason
    If Len(mPeakVerificationDetails) > 0 Then details = details & " | Проверка максимума: " & mPeakVerificationDetails & "; последняя проба плеча: " & mProbeDetails
    If Len(mMaterialEventDetails) > 0 Then details = details & " | " & mMaterialEventDetails
    If Len(mProbeDetails) > 0 Then details = details & " | Последняя неудачная проба: " & mProbeDetails
    If Len(mMaterialProximityDetails) > 0 Then details = details & " | " & mMaterialProximityDetails
End Function

' Восстанавливает конечный деформационный шаг после исчерпания малых пространственных проб.
' Силовое поле задаёт прогноз конечной деформационной цели на последней принятой секущей.
' Проба заново проверяется деформационным решателем от той же истории; направление,
' локальность, материал, принятие и пик проверяет общий цикл.
Private Function TryForceGuidedSpatialStep(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint, _
        ByRef trial As TBranchPoint, ByRef nominal As Double, ByRef increment As Double, ByRef minimum As Double) As Boolean
    If Not mPostPeakArcTried Or Not mSolver.HasPrincipalBoundaries Or mUsesEnvelopeControl Or mUsesYieldControl Then Exit Function
    If mSearchAccuracy.StopAfterFirstPeak Or mSolver.WallTimeExpired Then Exit Function
    If mForceGuideRevision = mSolver.acceptedRevision Or mProbeCount + 2 > mProbeBudget Then Exit Function
    If mTrace Is Nothing Or history.count < 2 Or current.historyIndex <> history.count Then Exit Function
    Dim fraction As Double, previousLambda As Double, currentLambda As Double
    mTrace.ReadPoint history.count - 1, fraction, previousLambda
    If fraction <> 1# Then Exit Function
    mTrace.ReadPoint history.count, fraction, currentLambda
    If fraction <> 1# Or currentLambda <> current.Lambda Or currentLambda <= previousLambda Then Exit Function
    mForceGuideRevision = mSolver.acceptedRevision
    Dim targetLambda As Double, loadStep As Double
    loadStep = GeomMax(LoadResolution(currentLambda), currentLambda - previousLambda) ' Секущая использует последнее принятое приращение и разрешение силовых уравнений.
    targetLambda = GeomMin(mMaximumLambda, currentLambda + loadStep)
    If targetLambda <= currentLambda Then Exit Function
    Dim previous() As Double, anchor() As Double, prediction() As Double, guide() As Double, actual() As Double
    Dim movement() As Double, projection() As Double, coordinate As Double, spacing As Double
    Dim load(1 To COMPONENT_COUNT) As Double, ratio As Double, degree As Long, seed As Variant, fallback As Variant
    previous = history(history.count - 1): anchor = history(history.count): prediction = anchor
    movement = anchor
    For degree = 1 To UBound(anchor): movement(degree) = anchor(degree) - previous(degree): Next degree
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, movement, projection, coordinate, spacing) Then Exit Function
    ratio = (targetLambda - currentLambda) / (currentLambda - previousLambda)
    For degree = 1 To UBound(anchor): prediction(degree) = anchor(degree) + ratio * (anchor(degree) - previous(degree)): Next degree
    For degree = 1 To COMPONENT_COUNT: load(degree) = mOffset(degree) + targetLambda * mDirection(degree): Next degree
    seed = prediction: fallback = anchor
    mProbeCount = mProbeCount + 1: mForceGuideProbes = mForceGuideProbes + 1: NotifyProgress
    If Not mSolver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), mAbsTol, mRelTol, mMaxIterations, _
            initialField:=seed, fallbackField:=fallback) Then GoTo Failed
    If BeyondMaterialLimit() Then GoTo Failed ' Не обходить уже наблюдавшееся материальное ограничение силовым прогнозом.
    mSolver.copyTrial guide, actual
    Dim advance As Double
    For degree = 1 To UBound(anchor): advance = advance + projection(degree) * (guide(degree) - anchor(degree)): Next degree
    If advance <= 0# Then GoTo Failed
    If mSolver.SpatialFieldDistance(anchor, guide) > 3# * advance Then GoTo Failed
    trial.coordinate = coordinate + advance: trial.uncertainty = 0#
    seed = guide
    mSolver.DiscardStep ' Направляющая проба не меняет принятую историю; деформационная цель считается от той же исходной точки.
    If mSolver.WallTimeExpired Then Exit Function
    mProbeCount = mProbeCount + 1: mForceGuideProbes = mForceGuideProbes + 1: NotifyProgress
    If Not mSolver.TryDeformationStep(mOffset, mDirection, projection, trial.coordinate, _
            targetLambda, trial.Lambda, mAbsTol, mRelTol, mMaxIterations, _
            initialField:=seed, allowHybridRecovery:=True) Then GoTo Failed
    mProjection = projection: current.coordinate = coordinate
    left.coordinate = coordinate - spacing: left.historyIndex = history.count - 1: left.Lambda = previousLambda
    left.uncertainty = LoadResolution(previousLambda)
    If Not mUsesPostPeakSpatialArc Then mFieldControlChanges = mFieldControlChanges + 1
    mUsesPostPeakSpatialArc = True: mUsesFieldControl = True: mUsesTransverseControl = False: mBranchTangentControl = False
    mControlName = "пространственная мера после конечного силового прогноза"
    mPostPeakArcRevision = mSolver.acceptedRevision
    increment = trial.coordinate - current.coordinate
    nominal = increment: minimum = nominal * MIN_STEP_RATIO * MIN_STEP_RATIO
    mForceGuideReturns = mForceGuideReturns + 1
    TryForceGuidedSpatialStep = True
    Exit Function
Failed:
    mProbeDetails = "Конечный силовой прогноз не вернул допустимую деформационную пробу. " & mSolver.ResultMeta.diagnosticDetails
    mSolver.DiscardStep
End Function

' Запоминает рост эквивалентного сжатия одной точки на последовательных принятых полях.
Private Sub ObserveCompressionGrowth(ByRef current As TBranchPoint)
    If mSearchAccuracy.StopAfterFirstPeak Or Not UsesPlasticSteelControl() Then Exit Sub
    If mRecoveredPeaks = 0 And mRecoveredDips = 0 Then Exit Sub
    If Not mSolver.SupportsReducedCompressionCorrection() Then Exit Sub
    Dim point As Long, side As Long, measure As Double, limit As Double
    If Not mSolver.TrySelectASDCompressionControl(point, side, measure, limit) Then Exit Sub
    mCompressionGrowth = measure - mCompressionGrowthMeasure
    If point <> mCompressionGrowthPoint Or side <> mCompressionGrowthSide Or current.historyIndex <> mCompressionGrowthIndex + 1 Then
        mCompressionGrowthCount = 0
    ElseIf mCompressionGrowth >= mSearchAccuracy.MaterialStrainRelativeTolerance * limit Then
        mCompressionGrowthCount = mCompressionGrowthCount + 1
    Else
        mCompressionGrowthCount = 0
    End If
    mCompressionGrowthIndex = current.historyIndex: mCompressionGrowthPoint = point: mCompressionGrowthSide = side
    mCompressionGrowthMeasure = measure
End Sub

' Пробует короткое продолжение по растущему сжатию перед уточнением малого спада.
' Полушаги, точность предельной нагрузки и проверка предшествующего максимума остаются в общем контроллере.
Private Function TryReducedCompressionAfterDecline(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint) As Boolean
    If mCompressionGrowthCount < 2 Or mSolver.WallTimeExpired Then Exit Function
    If mCompressionGrowthIndex <> current.historyIndex Or mCompressionProjectionIndex = current.historyIndex Then Exit Function
    If left.historyIndex + 1 <> current.historyIndex Or Not UsesPlasticSteelControl() Then Exit Function
    Dim point As Long, side As Long, measure As Double, limit As Double, step As Double
    If Not mSolver.TrySelectASDCompressionControl(point, side, measure, limit) Then Exit Function
    If point <> mCompressionGrowthPoint Or side <> mCompressionGrowthSide Or measure <> mCompressionGrowthMeasure Then Exit Function
    If limit - measure > (STEP_LIMIT \ 2) * mCompressionGrowth Then Exit Function ' Проба рассчитана на короткий остаток при наблюдавшемся росте сжатия.
    step = 2# * mSearchAccuracy.MaterialStrainRelativeTolerance * limit
    mCompressionProjectionIndex = current.historyIndex
    Dim originalControlName As String: originalControlName = mControlName
    mCompressionControlDetails = "исключение служебных связей перед уточнением малого спада, индекс истории " & CStr(current.historyIndex)
    On Error GoTo Failed
    mSolver.UseReducedCompressionCorrector True
    TryReducedCompressionAfterDecline = FollowASDCompression(history, left, current, point, side, measure, step, step, _
        mayDefer:=True, previousCompressionGain:=mCompressionGrowth)
    mSolver.UseReducedCompressionCorrector False
    If Not TryReducedCompressionAfterDecline Then mControlName = originalControlName
    Exit Function
Failed:
    Dim number As Long, source As String, description As String
    number = Err.Number: source = Err.source: description = Err.Description
    mSolver.UseReducedCompressionCorrector False
    Err.Raise number, source, description
End Function

' При исчерпании пластической меры пробует сжатие от той же принятой истории.
Private Function TryCompressionAfterSteelFailure(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint) As Boolean
    If mSearchAccuracy.StopAfterFirstPeak Or mTurnSource Is Nothing Then Exit Function
    If mRecoveredPeaks = 0 Or Not UsesPlasticSteelControl() Then Exit Function
    If Not mSolver.UsesMixedASDRecovery(mOffset, mDirection) Then Exit Function
    If mSteelCompressionRevision = mSolver.acceptedRevision Or mSolver.WallTimeExpired Then Exit Function
    mSteelCompressionRevision = mSolver.acceptedRevision
    TryCompressionAfterSteelFailure = TryContinueASDCompression(history, left, current, _
        boundedRecovery:=True, afterSteelExhaustion:=True)
End Function

' Переходит от остановившейся пространственной меры к фактически определяющему сжатию ASD.
' Материальный застой выявляется относительно совместных точностей деформации и равновесия; новую параметризацию сначала проверяет пара полушагов.
Private Function TryContinueASDCompression(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint, _
        Optional ByVal afterGeometricExhaustion As Boolean = False, Optional ByVal boundedRecovery As Boolean = False, _
        Optional ByVal afterSteelExhaustion As Boolean = False) As Boolean
    If mSearchAccuracy.StopAfterFirstPeak Then Exit Function
    If Not afterSteelExhaustion Then
        If Not mPostPeakArcTried Then Exit Function
        If Not afterGeometricExhaustion And mForceGuideReturns = 0 Then Exit Function
    End If
    If mSolver.WallTimeExpired Or mReinforcement Is Nothing Then Exit Function
    Dim point As Long, side As Long, measure As Double, limit As Double, usage As Double, resolution As Double
    If Not mSolver.TrySelectASDCompressionControl(point, side, measure, limit) Then Exit Function
    resolution = mSearchAccuracy.MaterialStrainRelativeTolerance
    If resolution <= 0# Or measure <= 0# Then Exit Function
    usage = measure / limit
    If mCompressionLastPoint <> point Or mCompressionLastSide <> side Or usage < mCompressionLastUse Then
        mCompressionSmallAdvances = 0
    ElseIf usage - mCompressionLastUse <= resolution * mRelTol Then
        mCompressionSmallAdvances = 1
    Else
        mCompressionSmallAdvances = 0
    End If
    mCompressionLastUse = usage: mCompressionLastPoint = point: mCompressionLastSide = side
    If mCompressionSmallAdvances = 0 And Not afterGeometricExhaustion And Not afterSteelExhaustion Then Exit Function
    mCompressionControlDetails = "автоматически выбраны точка " & CStr(point) & ", станция " & CStr(side) & _
        "; начало при использовании " & CStr(usage) & "; индекс принятой истории " & CStr(current.historyIndex)
    Dim initialStep As Double
    initialStep = resolution * limit ' Начальная проверка использует конечный численный масштаб, различимый на фоне силовой невязки.
    If boundedRecovery Then initialStep = 0.5 * initialStep
    Dim originalControlName As String: originalControlName = mControlName
    Dim deferred As Boolean, mayDefer As Boolean
    mayDefer = afterGeometricExhaustion And Not boundedRecovery And Not mTurnSource Is Nothing
    TryContinueASDCompression = FollowASDCompression(history, left, current, point, side, measure, resolution * limit, _
        initialStep, afterGeometricExhaustion, boundedRecovery, mayDefer, deferred, afterSteelExhaustion)
    If afterGeometricExhaustion And Not boundedRecovery And Not TryContinueASDCompression And Not mSolver.WallTimeExpired Then
        TryContinueASDCompression = FollowASDCompression(history, left, current, point, side, measure, resolution * limit, 0.5 * initialStep, True, True)
        If deferred And Not TryContinueASDCompression And Not mSolver.WallTimeExpired Then
            TryContinueASDCompression = FollowASDCompression(history, left, current, point, side, measure, resolution * limit, 0.5 * initialStep, True)
        End If
    End If
    If Not TryContinueASDCompression Then mControlName = originalControlName ' Непринятая смена координаты не завершает пригодное геометрическое продолжение.
End Function

' Продолжает ту же историю положительными материальными шагами; общие пределы и точность нагрузки сохраняются.
' Первая ступень проверяется полушагами. Далее поправка к собственному прогнозу не должна превышать его длину; иначе снова требуется уточнение пары.
' Неудачная проба не принимается. Исчерпание конечного шага или времени оставляет предел неподтверждённым.
Private Function FollowASDCompression(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint, _
        ByVal point As Long, ByVal side As Long, ByVal measure As Double, ByVal nominal As Double, ByVal initialStep As Double, _
        Optional ByVal allowInitialReduction As Boolean = False, Optional ByVal boundedRecovery As Boolean = False, _
        Optional ByVal mayDefer As Boolean = False, Optional ByRef deferred As Boolean = False, _
        Optional ByVal afterSteelExhaustion As Boolean = False, Optional ByVal previousCompressionGain As Double = 0#) As Boolean
    Dim anchor() As Double, previous() As Double, prediction() As Double, candidate() As Double, actual() As Double
    Dim seed As Variant, previousMeasure As Double, previousFactor As Double, step As Double
    Dim target As Double, factor As Double, ratio As Double, degree As Long, solved As Boolean
    Dim material As Double, steel As Double, critical As Long, kind As Long, previousUse As Double
    Dim predictedDistance As Double, trial As TBranchPoint, completed As Boolean, firstHistoryCount As Long, iterations As Long
    Dim finiteProbe As Boolean, crossedMaterial As Boolean
    Dim smoothAccepted As Long, canResumeSpatial As Boolean, resumedSpatial As Boolean, turnDeferred As Boolean
    Dim limit As Double, lookupPoint As Long, lookupSide As Long, correctionRadius As Double
    firstHistoryCount = history.count
    anchor = history(current.historyIndex): previous = anchor
    previousMeasure = measure: previousFactor = current.Lambda: step = initialStep
    If previousCompressionGain > 0# And left.historyIndex > 0 Then
        previous = history(left.historyIndex): previousFactor = left.Lambda
        previousMeasure = measure - previousCompressionGain
    End If
    mCompressionControlDetails = mCompressionControlDetails & "; начальный шаг " & CStr(initialStep) & "; верхний шаг " & CStr(COMPRESSION_STEP_LIMIT_FACTOR * nominal)
    previousUse = mSolver.GoverningMaterialUse(True)
    mControlName = "текущая эквивалентная деформация сжатия ASD"
    Do While mProbeCount < mProbeBudget
        If mSolver.WallTimeExpired Then
            StopSearch "Время материального продолжения ASD истекло до подтверждения предела.", "Время"
            FollowASDCompression = True: Exit Function
        End If
        If step < nominal / 16# Then
            If history.count = firstHistoryCount Then
                mSolver.DiscardStep: mProbeDetails = "Материальная координата не приняла нового состояния; сохранено геометрическое продолжение. " & mProbeDetails
                Exit Function
            End If
            StopSearch "Материальное продолжение ASD исчерпало конечный шаг до подтверждения предела."
            FollowASDCompression = True: Exit Function
        End If
        If boundedRecovery Then
            If Not mSolver.TrySelectASDCompressionControl(lookupPoint, lookupSide, measure, limit) Then
                StopSearch "Не определена активная мера сжатия после принятого пространственного шага."
                FollowASDCompression = True: Exit Function
            End If
            point = lookupPoint: side = lookupSide
            ' Подходим с допустимой стороны, оставляя одну тысячную полосы локализации на округление управляющей строки.
            target = GeomMin(measure + step, limit * (1# - 0.001 * mSearchAccuracy.MaterialStrainRelativeTolerance))
            If target <= measure Then
                StopSearch "Достигнута цель сжатия ASD без подтверждённой точности предельной нагрузки."
                FollowASDCompression = True: Exit Function
            End If
        Else
            target = measure + step
        End If
        factor = current.Lambda: prediction = anchor
        crossedMaterial = False
        If Not boundedRecovery And measure > previousMeasure Then
            ratio = step / (measure - previousMeasure)
            For degree = 1 To UBound(anchor): prediction(degree) = anchor(degree) + ratio * (anchor(degree) - previous(degree)): Next degree
            factor = current.Lambda + ratio * (current.Lambda - previousFactor)
        End If
        seed = prediction: mProbeCount = mProbeCount + 1: mCompressionControlProbes = mCompressionControlProbes + 1
        If step >= nominal Then mCompressionFiniteRevision = mSolver.acceptedRevision ' Не повторять тот же полный шаг после его отказа и последующего дробления от неизменной истории.
        NotifyProgress
        iterations = mMaxIterations
        If history.count = firstHistoryCount And Not allowInitialReduction Then iterations = GeomMin(10, mMaxIterations) ' До исчерпания геометрического резерва сохраняется короткая проба альтернативной координаты.
        If boundedRecovery Then correctionRadius = 8# * Sqr(mSolver.PhysicalDegreeCount) * (target - measure)
        solved = mSolver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, factor, trial.Lambda, _
            mAbsTol, mRelTol, iterations, initialField:=seed, minimizeMaximum:=boundedRecovery, correctionRadius:=correctionRadius)
        If Not solved And boundedRecovery And mSolver.MinimaxAtYieldCorner And mProbeCount < mProbeBudget And Not mSolver.WallTimeExpired Then
            mSolver.DiscardStep
            mProbeCount = mProbeCount + 1: mCompressionControlProbes = mCompressionControlProbes + 1
            solved = mSolver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, factor, trial.Lambda, _
                mAbsTol, mRelTol, iterations, initialField:=seed, minimizeMaximum:=True, steelOrientation:=-1, correctionRadius:=correctionRadius)
        End If
        If solved Then
            mSolver.ReadSpatialMaterialUtilization material, steel, critical, kind
            mSolver.copyTrial candidate, actual
            predictedDistance = mSolver.SpatialFieldDistance(anchor, prediction)
            solved = (history.count > firstHistoryCount And predictedDistance > 0# And step <= nominal)
            If solved Then solved = (mSolver.SpatialFieldDistance(prediction, candidate) <= predictedDistance)
            If boundedRecovery Then
                ' Общее перемещение также должно укладываться в наибольшую допустимую линейную область по тензорной норме.
                solved = (mSolver.SpatialFieldDistance(anchor, candidate) <= correctionRadius)
            End If
            If Not solved Then mProbeDetails = "Материальный шаг ASD требует уточнения по двум полушагам: велика поправка к прогнозу либо не проверена смена координаты."
            If Not solved And material <= 1# And trial.Lambda <= mMaximumLambda Then
                solved = TryCompressionCorner(history, current, anchor, measure, previousUse, point, side, target, _
                    candidate, trial.Lambda, material, steel, critical, kind, completed, crossedMaterial, iterations)
                If completed Then
                    If finiteProbe Then mCompressionFinitePoints = mCompressionFinitePoints + 1
                    FollowASDCompression = True: Exit Function
                End If
            End If
            If material > 1# Then solved = False: crossedMaterial = True
        Else
            mProbeDetails = mSolver.ResultMeta.diagnosticDetails
        End If
        If Not solved Then
            mSolver.DiscardStep
            smoothAccepted = 0
            If Not crossedMaterial Then
                If TryCompressionDeparture(current.Lambda) Then
                    FollowASDCompression = True: Exit Function
                End If
            End If
            If mayDefer And history.count = firstHistoryCount And Not crossedMaterial Then
                deferred = True: Exit Function
            End If
            If history.count = firstHistoryCount And Not allowInitialReduction Then
                mProbeDetails = "Начальная полная материальная ступень не принята; сохранено геометрическое продолжение. " & mProbeDetails
                Exit Function
            End If
            If Not boundedRecovery And history.count > firstHistoryCount And Not crossedMaterial And step < nominal And _
                    mCompressionFiniteRevision <> mSolver.acceptedRevision And Not mSolver.WallTimeExpired Then
                mCompressionFiniteRevision = mSolver.acceptedRevision: mCompressionFiniteProbes = mCompressionFiniteProbes + 1
                step = nominal: finiteProbe = True ' Один конечный шаг от неизменной истории предшествует дальнейшему дроблению малого шага.
            Else
                step = step * 0.5: finiteProbe = False
            End If
        ElseIf trial.Lambda > mMaximumLambda Then
            mSolver.DiscardStep: StopAtSearchBound: FollowASDCompression = True: Exit Function
        Else
            If Not mTurnSource Is Nothing Then
                If Not CheckMaterialTurnBeforeAcceptance(anchor, previous, current.Lambda, previousFactor, _
                        measure, nominal, point, side, trial, candidate, actual, material, steel, critical, kind, iterations) Then
                    StopSearch "Не восстановлена исходная проба после проверки пространственного поворота."
                    FollowASDCompression = True: Exit Function
                End If
            End If
            trial.uncertainty = LoadResolution(trial.Lambda)
            If mSearchAccuracy.IsMaterialStrainLocalized(material) Then
                If Not TryCompressionPointUncertainty(point, side, trial.uncertainty) Then
                    mSolver.DiscardStep: StopSearch "Не подтверждена точность нагрузки у материального ограничения ASD."
                    FollowASDCompression = True: Exit Function
                End If ' Фактический остаток не уменьшается; нижняя граница оценки равна исходному абсолютному допуску.
            End If
            If boundedRecovery And kind = cplConcreteCompression And material > previousUse And _
                    mSearchAccuracy.IsMaterialStrainLocalized(previousUse) And mSearchAccuracy.IsMaterialStrainLocalized(material) Then
                Dim estimate As Double
                If Not TryEstimateMaterialProximity(current, trial, previousUse, material, estimate) Then
                    If Not CheckCompressionInterior(current, anchor, previousUse, point, side, target, trial, candidate, actual, material, steel, critical, kind) Then
                        mSolver.DiscardStep
                        StopSearch "Не восстановлена исходная равновесная точка после проверки материального шага."
                        FollowASDCompression = True: Exit Function
                    End If
                End If
            End If
            trial.coordinate = CoordinateOf(candidate) ' Общие проверки прежнего максимума сохраняют геометрическую координату; материальная цель хранится отдельно.
            previous = anchor: previousMeasure = measure: previousFactor = current.Lambda
            AcceptPoint history, trial
            mCompressionControlPoints = mCompressionControlPoints + 1
            mCompressionMaximumStep = GeomMax(mCompressionMaximumStep, step)
            If step > nominal Then mCompressionLargeSteps = mCompressionLargeSteps + 1
            If finiteProbe Then mCompressionFinitePoints = mCompressionFinitePoints + 1
            finiteProbe = False
            anchor = candidate
            canResumeSpatial = (afterSteelExhaustion And Not resumedSpatial And material > previousUse And _
                trial.Lambda < current.Lambda)
            left = current: current = trial
            If Not mSolver.TryReadAcceptedASDCompression(point, side, measure) Then
                StopSearch "Не прочитана принятая мера сжатия после материального шага ASD."
                FollowASDCompression = True: Exit Function
            End If
            If TryCompleteNearMaterial(history, left, current, previousUse, material, critical, kind) Then FollowASDCompression = True: Exit Function
            ' После малого спада на растущем сжатии проверяем пространственное направление от новой истории.
            If canResumeSpatial And mLocalPeak > 0# Then
                If current.Lambda > mLocalPeak + mLocalPeakAccuracy And _
                        left.Lambda - current.Lambda <= mSearchAccuracy.PeakTolerance(left.Lambda) Then
                    resumedSpatial = True
                    mCompressionControlDetails = mCompressionControlDetails & "; пространственное продолжение от поля " & CStr(current.historyIndex)
                    If FollowRecoveredTurn(mTurnSource, mTurnSpec, AcceptedFields, SavedTrace, False, turnDeferred) Then
                        FollowASDCompression = True: Exit Function
                    End If
                End If
            End If
            previousUse = material
            If mSolver.IterationCount <= GeomMax(1, mMaxIterations \ 2) Then smoothAccepted = smoothAccepted + 1 Else smoothAccepted = 0
            If boundedRecovery Then
                step = GeomMin(2# * nominal, 1.6 * step)
            ElseIf smoothAccepted >= 2 Then
                step = GeomMin(COMPRESSION_STEP_LIMIT_FACTOR * nominal, step * 1.5)
            Else
                step = GeomMin(nominal, step * 1.25)
            End If
        End If
    Loop
    StopSearch "Исчерпан общий бюджет проб до подтверждения материального предела ASD."
    FollowASDCompression = True
End Function

' Применяет покомпонентную оценку, когда управляющая строка относится к действующему пределу.
Private Function TryCompressionPointUncertainty(ByVal point As Long, ByVal side As Long, ByRef uncertainty As Double) As Boolean
    Dim criticalPoint As Long, criticalSide As Long, kind As ECoupledPhysicalLimitKind
    Call mSolver.GoverningMaterialUse(False, criticalPoint, kind, criticalStation:=criticalSide)
    Dim sameCompression As Boolean
    sameCompression = (kind = cplConcreteCompression And criticalPoint = point And criticalSide = side)
    TryCompressionPointUncertainty = mSolver.TrialLambdaUncertainty(mAbsTol, 0#, uncertainty, componentwise:=sameCompression)
End Function

' Проверяет поворот двумя равновесными полушагами от той же истории, не ослабляя уравнения или пределы.
' Проверяет середины отрезка от принятого поля к пробному от того же состояния материалов.
' В историю попадёт только допустимое равновесие, проходящее штатную оценку точности нагрузки.
Private Function CheckCompressionInterior(ByRef previous As TBranchPoint, ByRef anchor() As Double, ByVal previousUse As Double, _
        ByVal point As Long, ByVal side As Long, ByVal target As Double, ByRef endpoint As TBranchPoint, ByRef field() As Double, _
        ByRef actual() As Double, ByRef material As Double, ByRef steel As Double, ByRef critical As Long, ByRef kind As Long) As Boolean
    Dim i As Long, level As Long, fraction As Double, seed As Variant, sample() As Double, load As Double
    Dim probe As TBranchPoint, estimate As Double, use As Double, bar As Double, index As Long, mechanism As Long
    Dim restored As Double, sampled As Boolean
    For level = 1 To 4
        If mProbeCount >= mProbeBudget Or mSolver.WallTimeExpired Then Exit For
        fraction = 1# - 0.5 ^ level: sample = anchor
        For i = 1 To UBound(field): sample(i) = anchor(i) + fraction * (field(i) - anchor(i)): Next i
        load = previous.Lambda + fraction * (endpoint.Lambda - previous.Lambda)
        seed = sample: mSolver.DiscardStep: sampled = True
        mProbeCount = mProbeCount + 1: mCompressionControlProbes = mCompressionControlProbes + 1
        If mSolver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, load, probe.Lambda, _
                mAbsTol, mRelTol, 1, initialField:=seed, checkSeed:=True) Then
            mSolver.ReadSpatialMaterialUtilization use, bar, index, mechanism
            If mechanism = cplConcreteCompression And index = critical And use > previousUse And _
                    mSearchAccuracy.IsMaterialStrainLocalized(use) Then
                If TryCompressionPointUncertainty(point, side, probe.uncertainty) Then
                    If TryEstimateMaterialProximity(previous, probe, previousUse, use, estimate) And _
                            estimate + Abs(endpoint.Lambda - probe.Lambda) <= mSearchAccuracy.MaterialTolerance( _
                            endpoint.Lambda, probe.Lambda, verifiedDesignLoad:=(mDesignHistoryIndex > 0)) Then
                        endpoint = probe: material = use: steel = bar: critical = index: kind = mechanism
                        mSolver.copyTrial field, actual
                        mCompressionControlDetails = mCompressionControlDetails & "; равновесие внутри материального шага, доля " & CStr(fraction)
                        CheckCompressionInterior = True: Exit Function
                    End If
                End If
            End If
        End If
    Next level
    If Not sampled Then CheckCompressionInterior = True: Exit Function
    seed = field: mSolver.DiscardStep
    CheckCompressionInterior = mSolver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, endpoint.Lambda, _
            restored, mAbsTol, mRelTol, 1, initialField:=seed, checkSeed:=True)
End Function

' Требуется сокращение первого перемещения до 75 % и согласование конечного поля до 25 % исходного шага; нагрузка проверяется исходной политикой точности.
Private Function TryCompressionCorner(ByVal history As Collection, ByRef current As TBranchPoint, ByRef anchor() As Double, _
        ByRef measure As Double, ByRef previousUse As Double, ByVal point As Long, ByVal side As Long, ByVal target As Double, _
        ByRef candidate() As Double, ByRef factor As Double, ByRef material As Double, ByRef steel As Double, _
        ByRef critical As Long, ByRef kind As Long, ByRef completed As Boolean, ByRef crossedMaterial As Boolean, _
        Optional ByVal iterationBudget As Long = 0) As Boolean
    If mProbeCount + 2 > mProbeBudget Or mSolver.WallTimeExpired Then Exit Function
    If iterationBudget <= 0 Then iterationBudget = mMaxIterations
    Dim coarse() As Double, coarseFactor As Double, distance As Double, halfTarget As Double, seed As Variant, prediction() As Double
    Dim middle() As Double, middleActual() As Double, endpoint() As Double, endpointActual() As Double
    Dim midMaterial As Double, midSteel As Double, midCritical As Long, midKind As Long, midMeasure As Double
    Dim midpoint As TBranchPoint, oldPoint As TBranchPoint, degree As Long, restored As Boolean
    coarse = candidate: coarseFactor = factor: distance = mSolver.SpatialFieldDistance(anchor, coarse)
    If distance <= 0# Or target <= measure Then Exit Function
    halfTarget = measure + 0.5 * (target - measure): prediction = anchor
    For degree = 1 To UBound(anchor): prediction(degree) = 0.5 * (anchor(degree) + coarse(degree)): Next degree
    seed = prediction: mSolver.DiscardStep
    mProbeCount = mProbeCount + 1: mCompressionControlProbes = mCompressionControlProbes + 1
    If Not mSolver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, halfTarget, 0.5 * (current.Lambda + factor), _
            midpoint.Lambda, mAbsTol, mRelTol, iterationBudget, initialField:=seed) Then GoTo Rejected
    mSolver.ReadSpatialMaterialUtilization midMaterial, midSteel, midCritical, midKind
    If midMaterial > 1# Then crossedMaterial = True: GoTo Rejected
    mSolver.copyTrial middle, middleActual
    If mSolver.SpatialFieldDistance(anchor, middle) > 0.75 * distance Then
        mSolver.DiscardStep
        TryCompressionCorner = TryCompressionQuarter(history, current, anchor, measure, previousUse, point, side, target, _
            coarse, coarseFactor, candidate, factor, material, steel, critical, kind, crossedMaterial, iterationBudget)
        Exit Function
    End If
    midpoint.coordinate = CoordinateOf(middle): midpoint.uncertainty = LoadResolution(midpoint.Lambda)
    If mSearchAccuracy.IsMaterialStrainLocalized(midMaterial) Then
        If Not TryCompressionPointUncertainty(point, side, midpoint.uncertainty) Then GoTo Rejected
    End If
    mSolver.AcceptStep
    If Not mSolver.TryReadAcceptedASDCompression(point, side, midMeasure) Then GoTo Rejected
    If midMeasure <= measure Then GoTo Rejected
    seed = coarse: mProbeCount = mProbeCount + 1: mCompressionControlProbes = mCompressionControlProbes + 1
    If Not mSolver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, target, coarseFactor, factor, _
            mAbsTol, mRelTol, iterationBudget, initialField:=seed) Then GoTo Rejected
    mSolver.ReadSpatialMaterialUtilization material, steel, critical, kind
    If material > 1# Then crossedMaterial = True: GoTo Rejected
    If factor > mMaximumLambda Then GoTo Rejected
    mSolver.copyTrial endpoint, endpointActual
    If mSolver.SpatialFieldDistance(coarse, endpoint) > 0.25 * distance Then GoTo Rejected
    If Abs(factor - coarseFactor) > mSearchAccuracy.MaterialTolerance(factor, coarseFactor, verifiedDesignLoad:=(mDesignHistoryIndex > 0)) Then GoTo Rejected
    oldPoint = current: mCurrentResultants = middleActual
    AppendAcceptedPoint history, midpoint, middle
    mCompressionControlPoints = mCompressionControlPoints + 1: mCompressionCorners = mCompressionCorners + 1
    current = midpoint: anchor = middle: measure = midMeasure: candidate = endpoint
    If TryCompleteNearMaterial(history, oldPoint, current, previousUse, midMaterial, midCritical, midKind) Then
        mSolver.DiscardStep: completed = True
    End If
    previousUse = midMaterial: TryCompressionCorner = True
    Exit Function
Rejected:
    mProbeDetails = "Поворот материальной ветви ASD не подтверждён двумя равновесными полушагами. " & mSolver.ResultMeta.diagnosticDetails
    mSolver.DiscardStep
    restored = mSolver.ReplayAcceptedFields(history, history.count)
    If Not restored Then Err.Raise 5, "CCoupledDeformationContinuation", "Не восстановлена принятая история после проверки поворота ASD."
End Function

' Проверяет спорный полушаг четырьмя равновесными ступенями от той же истории.
' Порог локальности 75 % сохраняется для каждой пары и общего среднего состояния;
' конечное поле и нагрузка согласуются с полной пробой. До проверки всех ступеней журнал не меняется.
Private Function TryCompressionQuarter(ByVal history As Collection, ByRef current As TBranchPoint, ByRef anchor() As Double, _
        ByRef measure As Double, ByRef previousUse As Double, ByVal point As Long, ByVal side As Long, ByVal target As Double, _
        ByRef coarse() As Double, ByVal coarseFactor As Double, ByRef candidate() As Double, ByRef factor As Double, _
        ByRef material As Double, ByRef steel As Double, ByRef critical As Long, ByRef kind As Long, _
        ByRef crossedMaterial As Boolean, ByVal iterationBudget As Long) As Boolean
    If mProbeCount + 4 > mProbeBudget Or mSolver.WallTimeExpired Then Exit Function
    Dim fields As New Collection, resultants As New Collection, points(1 To 4) As TBranchPoint
    Dim acceptedMeasure(1 To 3) As Double, usage(1 To 4) As Double
    Dim field() As Double, actual() As Double, prediction() As Double, seed As Variant
    Dim first() As Double, middle() As Double, third() As Double, endpoint() As Double
    Dim degree As Long, stage As Long, ratio As Double, level As Double, distance As Double, restored As Boolean
    Dim stageSteel As Double, stageCritical As Long, stageKind As Long
    distance = mSolver.SpatialFieldDistance(anchor, coarse)
    If distance <= 0# Or target <= measure Then Exit Function
    mSolver.DiscardStep
    For stage = 1 To 4
        If mSolver.WallTimeExpired Then GoTo Rejected
        ratio = stage / 4#: level = measure + ratio * (target - measure): prediction = anchor
        For degree = 1 To UBound(anchor)
            prediction(degree) = anchor(degree) + ratio * (coarse(degree) - anchor(degree))
        Next degree
        seed = prediction: mProbeCount = mProbeCount + 1: mCompressionControlProbes = mCompressionControlProbes + 1
        NotifyProgress
        If Not mSolver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, level, _
                current.Lambda + ratio * (coarseFactor - current.Lambda), points(stage).Lambda, _
                mAbsTol, mRelTol, iterationBudget, initialField:=seed) Then GoTo Rejected
        mSolver.ReadSpatialMaterialUtilization usage(stage), stageSteel, stageCritical, stageKind
        If usage(stage) > 1# Then crossedMaterial = True: GoTo Rejected
        If points(stage).Lambda > mMaximumLambda Then GoTo Rejected
        ' Внутреннюю близкую материальную границу обрабатывает обычная локализация меньшего полного шага.
        If stage < 4 And mSearchAccuracy.IsMaterialStrainLocalized(usage(stage)) Then crossedMaterial = True: GoTo Rejected
        mSolver.copyTrial field, actual
        fields.Add field: resultants.Add actual
        points(stage).coordinate = CoordinateOf(field): points(stage).uncertainty = LoadResolution(points(stage).Lambda)
        If stage < 4 Then
            mSolver.AcceptStep
            If Not mSolver.TryReadAcceptedASDCompression(point, side, acceptedMeasure(stage)) Then GoTo Rejected
            If stage = 1 Then
                If acceptedMeasure(stage) <= measure Then GoTo Rejected
            ElseIf acceptedMeasure(stage) <= acceptedMeasure(stage - 1) Then
                GoTo Rejected
            End If
        End If
    Next stage
    first = fields(1): middle = fields(2): third = fields(3): endpoint = fields(4)
    If mSolver.SpatialFieldDistance(anchor, first) > 0.75 * mSolver.SpatialFieldDistance(anchor, middle) Then GoTo Rejected
    If mSolver.SpatialFieldDistance(middle, third) > 0.75 * mSolver.SpatialFieldDistance(middle, endpoint) Then GoTo Rejected
    If mSolver.SpatialFieldDistance(anchor, middle) > 0.75 * mSolver.SpatialFieldDistance(anchor, endpoint) Then GoTo Rejected
    If mSolver.SpatialFieldDistance(coarse, endpoint) > 0.25 * distance Then GoTo Rejected
    If Abs(points(4).Lambda - coarseFactor) > mSearchAccuracy.MaterialTolerance(points(4).Lambda, coarseFactor, _
            verifiedDesignLoad:=(mDesignHistoryIndex > 0)) Then GoTo Rejected
    For stage = 1 To 3
        field = fields(stage): mCurrentResultants = resultants(stage)
        AppendAcceptedPoint history, points(stage), field
    Next stage
    mCompressionControlPoints = mCompressionControlPoints + 3
    mCompressionCorners = mCompressionCorners + 1: mCompressionQuarterCorners = mCompressionQuarterCorners + 1
    current = points(3): anchor = third: measure = acceptedMeasure(3): previousUse = usage(3)
    candidate = endpoint: factor = points(4).Lambda: material = usage(4)
    steel = stageSteel: critical = stageCritical: kind = stageKind
    TryCompressionQuarter = True
    Exit Function
Rejected:
    mProbeDetails = "Поворот материальной ветви ASD не подтверждён четырьмя равновесными ступенями. " & mSolver.ResultMeta.diagnosticDetails
    mSolver.DiscardStep
    restored = mSolver.ReplayAcceptedFields(history, history.count)
    If Not restored Then Err.Raise 5, "CCoupledDeformationContinuation", "Не восстановлена принятая история после четырёх ступеней ASD."
End Function

' Проходит локальную материальную границу двумя отдельными принятыми состояниями.
' Разворот допускается только внутри решённого события; следующие обычные шаги снова проверяют пространственную ориентацию.
Private Function TryCrossPrincipalCorner(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint, ByRef nominal As Double, ByRef increment As Double, _
        ByRef minimum As Double, ByRef entered As Boolean, Optional ByVal afterStepExhaustion As Boolean = False) As Boolean
    entered = False
    If mUsesEnvelopeControl Then Exit Function
    If Not mSolver.HasPrincipalTransitionSegment Or mProbeCount + 2 > mProbeBudget Then Exit Function
    If Not mSolver.HasPrincipalBoundaries And Not afterStepExhaustion Then Exit Function ' CDP-событие не заменяет доступные деление шага и смену пространственной меры.
    Dim previous() As Double, accepted() As Double, incomingField() As Double, field() As Double, actual() As Double
    ReadSpatialReference history, current.historyIndex, previous
    accepted = history(current.historyIndex)
    If Not mSolver.CanPreparePrincipalTransition(previous, current.Lambda, mAbsTol, mRelTol) Then Exit Function
    If mCornerAttemptRevision <> mSolver.acceptedRevision Then
        mCornerAttemptRevision = mSolver.acceptedRevision: mCornerAttemptsAtRevision = 0
    End If
    If mCornerAttemptsAtRevision >= YIELD_RECOVERY_LIMIT Then Exit Function
    mCornerAttemptsAtRevision = mCornerAttemptsAtRevision + 1
    Dim transition As CCoupledPrincipalTransition, projection() As Double, point As TBranchPoint
    Dim eventMaxIterations As Long: eventMaxIterations = mMaxIterations
    If mSolver.HasPrincipalBoundaries Then eventMaxIterations = 2 * mMaxIterations ' ASD решает поверхность и сторону; обычная проба и CDP сохраняют свой бюджет.
    mProbeCount = mProbeCount + 1: mPrincipalCornerProbes = mPrincipalCornerProbes + 1: NotifyProgress
    If Not mSolver.TryPreparePrincipalTransition(mOffset, mDirection, previous, current.Lambda, mAbsTol, mRelTol, _
            eventMaxIterations, transition, point.Lambda, projection) Then
        mProbeDetails = mSolver.ResultMeta.diagnosticDetails
        Exit Function
    End If
    If point.Lambda > mMaximumLambda Or point.Lambda <= 0# Or BeyondMaterialLimit() Then
        mProbeDetails = "Входящая сторона материального перехода вышла за допустимую нагрузку или материальный предел."
        mSolver.DiscardStep
        Exit Function
    End If
    If mDesignHistoryIndex = 0 And (current.Lambda - 1#) * (point.Lambda - 1#) <= 0# And Not mSolver.PrincipalDesignLoadVerified Then
        mProbeDetails = "Переход через заданное сочетание требует отдельного подтверждения точного lambda=1."
        mSolver.DiscardStep
        Exit Function
    End If
    mSolver.copyTrial incomingField, actual
    Dim oldCoordinate As Double, newCoordinate As Double, i As Long, difference As Double
    For i = 1 To mSolver.PhysicalDegreeCount
        oldCoordinate = oldCoordinate + projection(i) * accepted(i)
        newCoordinate = newCoordinate + projection(i) * incomingField(i)
    Next i
    difference = newCoordinate - oldCoordinate
    If difference = 0# Then mSolver.DiscardStep: Exit Function
    If difference < 0# Then
        For i = 1 To UBound(projection): projection(i) = -projection(i): Next i
        oldCoordinate = -oldCoordinate: newCoordinate = -newCoordinate
    End If
    mProjection = projection: current.coordinate = oldCoordinate: point.coordinate = newCoordinate
    mUsesPostPeakSpatialArc = False ' Подтверждённая входящая сторона начинает отдельный материальный переход.
    mUsesYieldControl = True: mBranchTangentControl = False
    mUsesTransverseControl = False: mUsesFieldControl = False
    mControlName = "входящая мера материального перехода"
    nominal = Abs(difference): increment = 0.5 * nominal: minimum = increment * MIN_STEP_RATIO
    Dim designAtPoint As Boolean: designAtPoint = mSolver.PrincipalDesignLoadVerified
    AcceptPoint history, point
    If designAtPoint Then mDesignHistoryIndex = point.historyIndex
    left = current: current = point: entered = True

    mProbeCount = mProbeCount + 1: mPrincipalCornerProbes = mPrincipalCornerProbes + 1: NotifyProgress
    If Not mSolver.TryCompletePrincipalTransition(transition, mOffset, mDirection, current.Lambda, _
            eventMaxIterations, point.Lambda, projection, mAbsTol, mRelTol) Then
        mProbeDetails = mSolver.ResultMeta.diagnosticDetails
        Exit Function
    End If
    If point.Lambda > mMaximumLambda Or point.Lambda <= 0# Or BeyondMaterialLimit() Then
        mProbeDetails = "Исходящая сторона материального перехода вышла за допустимую нагрузку или материальный предел."
        mSolver.DiscardStep
        Exit Function
    End If
    If mDesignHistoryIndex = 0 And (current.Lambda - 1#) * (point.Lambda - 1#) <= 0# And Not mSolver.PrincipalDesignLoadVerified Then
        mProbeDetails = "Исходящая сторона требует отдельного подтверждения точного lambda=1."
        mSolver.DiscardStep
        Exit Function
    End If
    mSolver.copyTrial field, actual
    point.coordinate = CoordinateOf(field)
    designAtPoint = mSolver.PrincipalDesignLoadVerified
    AcceptPoint history, point
    If designAtPoint Then mDesignHistoryIndex = point.historyIndex
    left = current: current = point
    Dim coordinate As Double, probe As Variant, probeLambda As Double
    If Not mSolver.TryPrincipalDepartureControl(transition, current.Lambda, mCornerDirection, mCornerLambdaDirection, projection, coordinate, _
            linearizationField:=probe, linearizationLambda:=probeLambda, maxIterations:=mMaxIterations, _
            forceAbsoluteTolerance:=mAbsTol, forceRelativeTolerance:=mRelTol) Then
        mPrincipalDepartureFailed = True
        mProbeDetails = "Не подтверждена касательная исходящей ветви после принятия материального перехода."
        Exit Function
    End If
    mProjection = projection: current.coordinate = coordinate
    left.coordinate = CoordinateOf(incomingField)
    mUsesYieldControl = False: mUsesFieldControl = True: mBranchTangentControl = False
    mPostPeakControlName = vbNullString
    mControlName = "пространственная мера после материального перехода"
    mPrincipalCorners = mPrincipalCorners + 1: mFieldControlChanges = mFieldControlChanges + 1
    mLastFieldControlRevision = mSolver.acceptedRevision
    nominal = transition.referenceIncrement
    increment = nominal * MIN_STEP_RATIO: minimum = increment * MIN_STEP_RATIO
    mHasCornerReference = True: mCornerReferenceRevision = mSolver.acceptedRevision
    mCornerReferenceIncrement = nominal
    If transition.principalIndex = 0 And current.Lambda < left.Lambda And Not mFollowingLocalPeak Then
        mUnverifiedDecline = True: mUnverifiedReference = mBestLambda
        mUnverifiedDips = mUnverifiedDips + 1 ' Спад после решённого события требует продолжения ветви и не подтверждает предельную нагрузку.
    End If
    Dim probeRadius As Double: probeRadius = 0.25 * nominal
    If transition.principalIndex = 0 Then
        mMaterialGrowthActive = True: mMaterialGrowthProjection = mProjection
        probeRadius = nominal ' Радиус проверочной CDP-пробы совпадает с радиусом её нативного решения.
    End If
    PreparePrincipalProbeSeed history, current, probe, probeLambda, increment, probeRadius
    TryCrossPrincipalCorner = True
End Function

' Использует уже найденное непринятое равновесие как прогноз обычной пробы, если оно продвигает исходящее направление.
' Точный ключ связан с принятой ревизией через mHasCornerReference; материал, направление и пределы проверяются обычным Probe заново.
Private Sub PreparePrincipalProbeSeed(ByVal history As Collection, ByRef current As TBranchPoint, _
        ByRef probe As Variant, ByVal Lambda As Double, ByRef increment As Double, ByVal maximumSpacing As Double)
    mHasCornerProbe = False
    If IsEmpty(probe) Or Lambda <= 0# Then Exit Sub
    Dim field() As Double, accepted() As Double, previous() As Double
    field = probe: accepted = history(current.historyIndex)
    Dim coordinate As Double, spacing As Double, advance As Double, reference As Double
    coordinate = CoordinateOf(field): spacing = coordinate - current.coordinate
    If spacing <= increment Or spacing > maximumSpacing Then Exit Sub
    ReadSpatialReference history, current.historyIndex, previous
    If Not mSolver.SpatialIncrementAdvances(previous, accepted, field, advance, reference) Then Exit Sub
    mCornerProbe = field: mCornerProbeLambda = Lambda: mCornerProbeCoordinate = coordinate
    mHasCornerProbe = True: increment = spacing
End Sub

' После материального угла использует касательную именно принятой исходящей истории до первого обычного принятого шага.
' Это ориентир для проверки и прогноза, а не дополнительное принятое состояние материала.
Private Sub ReadSpatialReference(ByVal history As Collection, ByVal index As Long, ByRef previous() As Double)
    previous = history(index - 1)
    If Not mHasCornerReference Or mCornerReferenceRevision <> mSolver.acceptedRevision Then Exit Sub
    previous = history(index)
    Dim i As Long
    For i = 1 To mSolver.PhysicalDegreeCount: previous(i) = previous(i) - mCornerReferenceIncrement * mCornerDirection(i): Next i
End Sub

' После подтверждённого перехода ASD даёт полный резерв той же явной линейной мере до направляющих проб.
' Начальная мера кривизны или закручивания использует этот резерв; средняя осевая деформация оставляет стратегию плато.
' Первые четыре координаты общего поля — средняя продольная деформация, две приведённые кривизны и приведённое закручивание.
Private Function KeepsASDGradientControl() As Boolean
    Dim component As Long
    If mUsesPostPeakSpatialArc Then KeepsASDGradientControl = True: Exit Function
    If mPrincipalCorners > 0 And mUsesFieldControl And mSolver.HasPrincipalBoundaries And mSolver.SupportsHybridRecovery Then
        If Not mUsesEnvelopeControl And Not mUsesYieldControl Then
            For component = 1 To mSolver.PhysicalDegreeCount
                If mProjection(component) <> 0# Then KeepsASDGradientControl = True: Exit Function
            Next component
        End If
    End If
    If Not UsesASDGeometricControl() Then Exit Function
    For component = 2 To 4
        If mProjection(component) <> 0# Then KeepsASDGradientControl = True: Exit Function
    Next component
End Function


' Возвращает только арматурный предел; бетонный доступен через общий CopyMaterialLimit.
Friend Function CopySteelLimit(ByRef low As Double, ByRef high As Double, ByRef criticalPoint As Long) As Boolean
    If mMaterialKind <> cplSteel Then Exit Function
    CopySteelLimit = CopyMaterialLimit(low, high, criticalPoint)
End Function

' Возвращает арматурную точку только при событии стали.
Friend Property Get SteelEventPoint() As Long
    If mMaterialEventKind = cplSteel Then SteelEventPoint = mMaterialEventPoint
End Property

' Отказ выхода из принятого знакового перехода задаёт выбор независимого повтора ASD.
Friend Property Get PrincipalDepartureFailed() As Boolean
    PrincipalDepartureFailed = mPrincipalDepartureFailed
End Property

' Указывает вид наблюдавшегося физического события, включая ещё не завершённую локализацию.
Friend Property Get MaterialEventKind() As ECoupledPhysicalLimitKind
    MaterialEventKind = mMaterialEventKind
End Property

' Подтверждает точное расчётное сочетание на допустимом участке этой же истории.
Friend Property Get DesignLoadVerified() As Boolean
    DesignLoadVerified = (mDesignHistoryIndex > 0)
End Property





' Наблюдает только принятое исследование ветви; процедуры уточнения пика и материальной границы этот метод не вызывают.
Private Function ExplorationStagnates(ByRef current As TBranchPoint) As Boolean
    Dim field() As Double, materialUse As Double
    mSolver.CopyAccepted field
    If Not mReinforcement Is Nothing Then materialUse = mSolver.GoverningMaterialUse(True)
    ExplorationStagnates = mProgressGuard.Observe(current.Lambda, materialUse, field, current.historyIndex, mFieldControlChanges)
    If ExplorationStagnates Then mProbeDetails = mProgressGuard.details
End Function
















' Откладывает численное уточнение только после фактического восстановления нагрузки за предыдущим спадом.
' Первый максимум сохраняет полный контроль; неподтверждённый текущий спад не становится физическим пределом.
Private Function MayDeferLocalPeakPrecision(ByVal keepRight As Boolean) As Boolean
    If Not keepRight Then Exit Function
    If Not mSearchAccuracy.IsRelative Then Exit Function
    If mVerifiedPeakFields Is Nothing Then Exit Function ' Восстановление нагрузки само по себе не подтверждает определяющий максимум.
    If mVerifiedPeakAccuracy > mSearchAccuracy.PeakTolerance(mVerifiedPeak.Lambda) Then Exit Function
    ' Восстановившись выше подтверждённого максимума, ветвь требует новой проверки плеч.
    If mBestLambda > mVerifiedPeak.Lambda + mVerifiedPeakAccuracy Then Exit Function
    MayDeferLocalPeakPrecision = (mRecoveredPeaks > 0 Or mRecoveredDips > 0)
End Function









' Завершает допустимую ветвь при локализации активного ограничения с заданной точностью деформации.
' Недопустимая точка не требуется; фактическое отношение и секущая оценка оставшегося приращения нагрузки сохраняются.
' Предшествующий максимум проходит общую проверку; близость материала не подтверждает непроверенный пик.
Private Function TryCompleteNearMaterial(ByVal history As Collection, ByRef previous As TBranchPoint, _
        ByRef current As TBranchPoint, ByVal previousUtilization As Double, Optional ByVal spatialUtilization As Double = -1#, _
        Optional ByVal spatialPoint As Long = 0, Optional ByVal spatialKind As Long = 0) As Boolean
    If mReinforcement Is Nothing Or mSearchAccuracy Is Nothing Then Exit Function
    Dim utilization As Double, criticalPoint As Long, criticalKind As ECoupledPhysicalLimitKind
    If spatialUtilization >= 0# Then
        utilization = spatialUtilization: criticalPoint = spatialPoint: criticalKind = spatialKind
    Else
        utilization = mSolver.GoverningMaterialUse(True, criticalPoint, criticalKind)
    End If
    If Not mSearchAccuracy.IsMaterialStrainLocalized(utilization) Then Exit Function
    If criticalPoint = 0 Then Exit Function
    Dim estimate As Double, tolerance As Double
    If Not TryEstimateMaterialProximity(previous, current, previousUtilization, utilization, estimate) Then Exit Function
    If mDesignHistoryIndex = 0 And Abs(current.Lambda - 1#) <= estimate Then Exit Function
    If current.Lambda + estimate < mBestLambda Or PriorPeakCanGovern(current.Lambda) Then
        If Not CompleteVerifiedPeak(history, current.historyIndex, current.Lambda + estimate) Then
            If mGoverningPeakUnresolved Then
                mMaterialEventPoint = criticalPoint: mMaterialEventKind = criticalKind
                StopSearch "Достигнута допустимая окрестность материального предела. Требуется уточнить ранний максимум.", materialAwaitingPeak:=True
                TryCompleteNearMaterial = True
            End If
            Exit Function
        End If
        mMeta.resultComment = "Подтверждён максимум допустимой ветви; конечное материальное ограничение локализовано с заданной точностью деформации."
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | " & mMaterialProximityDetails
    Else
        mMaterialPoint = criticalPoint: mMaterialKind = criticalKind
        mMaterialLow = current.Lambda: mMaterialHigh = current.Lambda ' Сохраняется фактическая допустимая нагрузка, без вымышленного правого равновесия.
        Set mLimitFields = New Collection
        Dim field As Variant
        For Each field In history: mLimitFields.Add field: Next field
        If Not mTrace Is Nothing Then Set mLimitTrace = mTrace.CopyPrefix(history.count)
        mLimitResultants = mCurrentResultants
        mMeta.SetResult rsSuccess, rcCheckPassed, rkCapacity, _
            "Материальное ограничение локализовано по допустимой точке с заданной точностью деформации.", details()
    End If
    mMaterialProximityReached = True
    mMaterialEventPoint = criticalPoint: mMaterialEventKind = criticalKind
    NotifyProgress
    TryCompleteNearMaterial = True
End Function

' Оценивает точность конечной допустимой нагрузки по последней принятой секущей и исходной численной неопределённости.
' Уменьшение отношения при разгрузке не завершает поиск нового материального ограничения.
Private Function TryEstimateMaterialProximity(ByRef previous As TBranchPoint, ByRef current As TBranchPoint, _
        ByVal previousUtilization As Double, ByVal utilization As Double, ByRef estimate As Double) As Boolean
    If Not mSearchAccuracy.IsMaterialStrainLocalized(utilization) Then Exit Function
    Dim increment As Double: increment = utilization - previousUtilization
    If increment <= 0# Then Exit Function
    estimate = Abs(current.Lambda - previous.Lambda) * (1# - utilization) / increment
    Dim pointUncertainty As Double: pointUncertainty = current.uncertainty
    If pointUncertainty <= 0# Then pointUncertainty = LoadResolution(current.Lambda)
    estimate = estimate + pointUncertainty
    Dim tolerance As Double: tolerance = mSearchAccuracy.MaterialTolerance(current.Lambda, current.Lambda, verifiedDesignLoad:=(mDesignHistoryIndex > 0))
    mMaterialProximityDetails = "Численная локализация материала: фактическое отношение деформации к пределу=" & CStr(utilization) & _
        "; относительный допуск деформации=" & CStr(mSearchAccuracy.MaterialStrainRelativeTolerance) & _
        "; секущая оценка неопределённости lambda=" & CStr(estimate) & "; допуск lambda=" & CStr(tolerance) & _
        "; проверяемый максимум=" & CStr(mVerifiedPeak.Lambda) & "; наибольшая принятая нагрузка=" & CStr(mBestLambda) & _
        "; оценка текущей точки=" & CStr(pointUncertainty) & "; общий порог различения шагов=" & CStr(LoadResolution(current.Lambda)) & _
        "; расчётная нагрузка проверена=" & CStr(mDesignHistoryIndex > 0) & "; контрольная точка за пределом не требуется."
    TryEstimateMaterialProximity = (estimate <= tolerance)
End Function

' Сообщает, что ветвь завершена по численной близости допустимой деформации, без обязательной недопустимой точки.
Friend Property Get MaterialProximityReached() As Boolean
    MaterialProximityReached = mMaterialProximityReached
End Property

' Сравнивает внутреннюю точку с концами проверенного интервала по неопределённостям их фактических силовых решений.
' Для исходного левого поля без собственной оценки сохраняет общий численный порог; уточнённая оценка не заменяется грубой.
Private Function PeakAboveEndpoints(ByRef left As TBranchPoint, ByRef point As TBranchPoint, ByRef right As TBranchPoint) As Boolean
    Dim leftResolution As Double: leftResolution = left.uncertainty
    If leftResolution <= 0# Then leftResolution = LoadResolution(point.Lambda)
    Dim lower As Double: lower = point.Lambda - point.uncertainty
    PeakAboveEndpoints = (lower > left.Lambda + leftResolution And lower > right.Lambda + right.uncertainty)
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет реальное разделение пика и концов интервала без материальных проб или изменения истории сечения.
Friend Function TestPeakAboveEndpoints(ByVal testLeftFactor As Double, ByVal testLeftUncertainty As Double, _
        ByVal testPeakFactor As Double, ByVal testPeakUncertainty As Double, ByVal testRightFactor As Double, _
        ByVal testRightUncertainty As Double, ByVal testForceTolerance As Double) As Boolean
    Dim left As TBranchPoint, point As TBranchPoint, right As TBranchPoint
    left.Lambda = testLeftFactor: left.uncertainty = testLeftUncertainty
    point.Lambda = testPeakFactor: point.uncertainty = testPeakUncertainty
    right.Lambda = testRightFactor: right.uncertainty = testRightUncertainty
    mRelTol = testForceTolerance
    TestPeakAboveEndpoints = PeakAboveEndpoints(left, point, right)
End Function

Private Function TryTensionAfterRecoveredPeak(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint) As Boolean
    ' После повторного роста новый различимый спад допускает переход к растягивающей координате.
    If mTensionContinuationTried Or mSearchAccuracy.StopAfterFirstPeak Or Not mUsesPostPeakSpatialArc Then Exit Function
    If mVerifiedPeakFields Is Nothing Or mSolver.WallTimeExpired Then Exit Function
    If mRecoveryMinimumLambda = 0# Then mRecoveryMinimumLambda = left.Lambda
    If current.Lambda > left.Lambda Then
        mRecoveryDeclineSteps = 0
        mRecoveryMaximumLambda = GeomMax(mRecoveryMaximumLambda, current.Lambda)
        If current.Lambda > mRecoveryMinimumLambda + LoadResolution(current.Lambda) Then mLoadRecoveredAfterPeak = True
        Exit Function
    End If
    If Not mLoadRecoveredAfterPeak Then
        mRecoveryMinimumLambda = GeomMin(mRecoveryMinimumLambda, current.Lambda)
        Exit Function
    End If
    If current.Lambda < left.Lambda Then mRecoveryDeclineSteps = mRecoveryDeclineSteps + 1 Else mRecoveryDeclineSteps = 0
    If mRecoveryDeclineSteps < 2 Or mRecoveryMaximumLambda - current.Lambda <= LoadResolution(current.Lambda) Then Exit Function
    Dim material As CCoupledASDMeanTension: Set material = mSolver.MeanTensionEquation
    If material Is Nothing Then Exit Function
    mTensionContinuationTried = True
    TryTensionAfterRecoveredPeak = ContinueOnMeanTension(history, left, current, material)
End Function

' Использует нелинейный корректор существующей растягивающей координаты при общей приёмке равновесия.
Private Function ContinueOnMeanTension(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint, _
        ByVal material As CCoupledASDMeanTension) As Boolean
    Dim active As ICoupledFieldConstraint: Set active = material
    Dim corrector As New CCoupledASDPeakPass
    Dim anchor() As Double, previous() As Double, motion() As Double, gradient() As Double, field() As Double, seed() As Double
    Dim repeated As Double, value As Double, guess As Double, share As Double, target As Double, increment As Double
    Dim span As Double, advance As Double, distance As Double, previousUse As Double
    Dim index As Long, attempt As Long, degree As Long, accepted As Boolean, stepLimit As Long, point As TBranchPoint
    Dim forceAbsolute As Double, forceRelative As Double, usePowellCorrection As Boolean
    forceAbsolute = mAbsTol * 0.000500000000: forceRelative = mRelTol * 0.000500000000
    stepLimit = CLng(GeomMin(24, mMaxIterations))
    mPeakVerificationDetails = mPeakVerificationDetails & " | Полный поиск по растяжению после поля " & CStr(history.Count) & "."
    previous = history(history.Count - 1): anchor = history(history.Count): share = 0.5
    For index = 1 To 160
        If mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit Function
        motion = anchor
        For degree = 1 To UBound(anchor): motion(degree) = anchor(degree) - previous(degree): Next degree
        repeated = material.Measure(anchor, False, gradient): accepted = False
        For attempt = 1 To 4
            If mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit Function
            seed = anchor
            For degree = 1 To UBound(anchor): seed(degree) = anchor(degree) + share * motion(degree): Next degree
            target = material.Measure(seed, False, gradient): increment = target - repeated
            If increment <= 0# Then Exit Function
            guess = current.Lambda + share * (current.Lambda - left.Lambda)
            accepted = corrector.CorrectTarget(mSolver, material, active, mOffset, mDirection, seed, guess, target, increment, _
                mMaximumLambda, forceAbsolute, forceRelative, stepLimit, mProbeCount, mProbeBudget, True, mSearchAccuracy, _
                field, point.Lambda, value, True, usePowellCorrection)
            If accepted Then
                accepted = mSolver.SpatialIncrementAdvances(previous, anchor, field, advance, span)
                distance = mSolver.SpatialFieldDistance(anchor, field)
                accepted = (accepted And advance >= 0.25 * distance And distance >= 0.2 * share * span And distance <= 2.5 * share * span)
            End If
            If accepted Then Exit For
            mSolver.DiscardStep: share = 0.5 * share
        Next attempt
        If Not accepted Then Exit Function
        point.coordinate = value: point.uncertainty = LoadResolution(point.Lambda)
        Dim use As Double, steelUse As Double, critical As Long, kind As Long
        mSolver.ReadSpatialMaterialUtilization use, steelUse, critical, kind
        If GeomMax(use, steelUse) >= 0.99 Then
            Dim estimate As Double
            If mSolver.TrialLambdaUncertainty(forceAbsolute, forceRelative, estimate) Then point.uncertainty = estimate
        End If
        previousUse = mSolver.GoverningMaterialUse(True)
        AcceptPoint history, point
        left = current: current = point
        Dim beforeMetric As Long: beforeMetric = history.Count
        If TryStartStrainMetricContinuation(history, left, current) Then ContinueOnMeanTension = True: Exit Function
        If history.Count > beforeMetric Then
            previous = history(history.Count - 1): anchor = history(history.Count): share = 0.5
            GoTo NextTensionAnchor
        End If
        mPeakVerificationDetails = mPeakVerificationDetails & " | Растягивающее равновесие lambda=" & CStr(point.Lambda) & ",use=" & CStr(use)
        If steelUse > use Then
            If TryCompleteNearMaterial(history, left, current, previousUse) Then ContinueOnMeanTension = True: Exit Function
        Else
            If TryCompleteNearMaterial(history, left, current, previousUse, use, critical, kind) Then _
                ContinueOnMeanTension = True: Exit Function
        End If
        previous = anchor: anchor = field
        share = GeomMin(2#, 1.35 * share)
NextTensionAnchor:
    Next index
End Function

' Подключает пространственное продолжение после подтверждённого максимума либо при отказе штатной постпиковой меры.
' Общий бюджет проб сохраняется; контроль материала и подтверждение максимума не заменяются.
Private Function TryStartPostPeakSpatialArc(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint, _
        ByRef nominal As Double, ByRef increment As Double, ByRef minimum As Double, ByVal reason As String) As Boolean
    If mPostPeakArcTried Or Not mSolver.HasPrincipalBoundaries Then Exit Function
    If mUsesEnvelopeControl Or mUsesYieldControl Or mSteelControlSelected Then Exit Function
    If Not mFollowingLocalPeak Or mLocalPeak <= 0# Then Exit Function
    If Not mDeferPeakPrecision And mLocalPeakAccuracy > mSearchAccuracy.PeakTolerance(mLocalPeak) Then Exit Function
    If mProbeCount >= mProbeBudget Then Exit Function
    mPostPeakArcTried = True
    If Not RefreshPostPeakSpatialArc(history, left, current, nominal, increment, minimum) Then Exit Function
    mPostPeakArcStartIndex = current.historyIndex: mPostPeakArcReason = reason
    TryStartPostPeakSpatialArc = True
End Function

' Строит локальную псевдодугу по двум последним принятым пространственным полям после проверенного ASD-максимума.
' Проекция обновляется только с принятой ревизией; пластическая или материальная мера имеет приоритет.
Private Function RefreshPostPeakSpatialArc(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint, _
        ByRef nominal As Double, ByRef increment As Double, ByRef minimum As Double) As Boolean
    If Not mSolver.HasPrincipalBoundaries Or mUsesEnvelopeControl Or mUsesYieldControl Or _
            (mSteelControlSelected And Not mUsesPostPeakSpatialArc) Then
        mUsesPostPeakSpatialArc = False
        Exit Function
    End If
    If Not mUsesPostPeakSpatialArc Then
        If Not mPostPeakArcTried Then Exit Function
        If Not mFollowingLocalPeak Or mLocalPeak <= 0# Then Exit Function
        If Not mDeferPeakPrecision And mLocalPeakAccuracy > mSearchAccuracy.PeakTolerance(mLocalPeak) Then Exit Function
    ElseIf mPostPeakArcRevision = mSolver.acceptedRevision Then
        RefreshPostPeakSpatialArc = True
        Exit Function
    End If
    If history Is Nothing Or mTrace Is Nothing Then Exit Function
    If history.count < 2 Or current.historyIndex <> history.count Or mTrace.count <> history.count Then Exit Function
    Dim before() As Double, after() As Double, accepted() As Double, movement() As Double, projection() As Double
    Dim coordinate As Double, spacing As Double, degree As Long, fraction As Double, previousFactor As Double, currentFactor As Double
    before = history(history.count - 1): after = history(history.count): mSolver.CopyAccepted accepted
    If UBound(after) <> UBound(accepted) Then Exit Function
    ReDim movement(1 To UBound(after))
    For degree = 1 To UBound(after)
        If after(degree) <> accepted(degree) Then Exit Function
        movement(degree) = after(degree) - before(degree)
    Next degree
    mTrace.ReadPoint history.count - 1, fraction, previousFactor
    If fraction <> 1# Then Exit Function
    mTrace.ReadPoint history.count, fraction, currentFactor
    If fraction <> 1# Or currentFactor <> current.Lambda Then Exit Function
    If Not mSolver.SelectSpatialDirectionControl(before, after, movement, projection, coordinate, spacing) Then Exit Function
    If Not mUsesPostPeakSpatialArc Then
        nominal = 2# * spacing: increment = nominal: minimum = increment * MIN_STEP_RATIO ' Масштаб задаётся двумя принятыми полями; равновесие и допустимость следующего поля проверяются полностью.
        mFieldControlChanges = mFieldControlChanges + 1
    End If
    mProjection = projection
    mUsesPostPeakSpatialArc = True: mUsesFieldControl = True: mUsesTransverseControl = False: mBranchTangentControl = False
    mControlName = "пространственная псевдодуга ASD"
    left.historyIndex = history.count - 1: left.Lambda = previousFactor
    left.uncertainty = LoadResolution(previousFactor) ' История хранит точные поля и нагрузки; отсутствующая оценка прошлого решения заменяется консервативным разрешением.
    left.coordinate = coordinate - spacing: current.coordinate = coordinate
    mPostPeakArcRevision = mSolver.acceptedRevision: mPostPeakArcProjections = mPostPeakArcProjections + 1
    RefreshPostPeakSpatialArc = True
End Function




' Завершает быстрый режим после заданного спада от проверенного максимума, сохраняя в результате сам пик.
' Допустимая нисходящая точка подтверждает спад; ограничения материалов проверяет общий механизм.
Private Function TryCompleteFirstPeak(ByVal history As Collection, ByRef current As TBranchPoint, _
        Optional ByVal verifiedTailTrace As CCoupledLoadTrace = Nothing, Optional ByVal useStrictFollowing As Boolean = False) As Boolean
    If Not mSearchAccuracy.StopAfterFirstPeak Then Exit Function
    If mVerifiedPeakFields Is Nothing Then Exit Function
    Dim followingUncertainty As Double
    followingUncertainty = GeomMax(current.uncertainty, LoadResolution(current.Lambda))
    If (mSpatialPeakAttempted Or useStrictFollowing) And current.uncertainty > 0# Then followingUncertainty = current.uncertainty
    Dim peakPointUncertainty As Double: peakPointUncertainty = mVerifiedPeak.uncertainty
    If peakPointUncertainty <= 0# Then peakPointUncertainty = LoadResolution(mVerifiedPeak.Lambda)
    If Not mSearchAccuracy.HasVerifiedPeakDrop(mVerifiedPeak.Lambda, mVerifiedPeakAccuracy, peakPointUncertainty, current.Lambda, followingUncertainty) Then Exit Function
    Dim followingFactor As Double: followingFactor = current.Lambda
    If Not CompleteVerifiedPeak(history, current.historyIndex, followingFactor + followingUncertainty) Then Exit Function
    mFirstPeakDropReached = True: mFirstPeakActualDrop = 100# * (1# - followingFactor / mPeak.Lambda)
    mMeta.resultComment = "Подтверждён первый максимум и заданный спад нагрузки после него."
    mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; требуемый спад lambda, %: " & CStr(mSearchAccuracy.PeakDropPercent) & _
        "; фактический спад lambda, %: " & CStr(100# * (1# - followingFactor / mPeak.Lambda)) & _
        "; погрешность равновесия пика: " & CStr(peakPointUncertainty) & _
        "; погрешность следующего равновесия: " & CStr(followingUncertainty) & _
        "; конечный допустимый lambda: " & CStr(followingFactor) & "; предельная деформация материала для этого критерия не обязательна."
    ' Передаёт фактическое поле, подтвердившее спад. При пространственном
    ' уточнении хвост отличается от исходной истории до проверки плеч.
    If verifiedTailTrace Is Nothing Then Set verifiedTailTrace = mTrace
    Set mFirstPeakShoulderFields = history
    Set mFirstPeakShoulderTrace = verifiedTailTrace
    NotifyProgress history, verifiedTailTrace
    TryCompleteFirstPeak = True
End Function

' Отдаёт копию проверенной ветви до точки спада. Поле максимума хранится отдельно для Results.
Friend Function CopyFirstPeakShoulder(ByRef fields As Collection, ByRef trace As CCoupledLoadTrace) As Boolean
    If mFirstPeakShoulderFields Is Nothing Or mFirstPeakShoulderTrace Is Nothing Then Exit Function
    If mFirstPeakShoulderFields.Count > mFirstPeakShoulderTrace.Count Then Exit Function
    Set fields = New Collection
    Dim field As Variant
    For Each field In mFirstPeakShoulderFields: fields.Add field: Next field
    Set trace = mFirstPeakShoulderTrace.CopyPrefix(fields.Count)
    CopyFirstPeakShoulder = True
End Function

' Сохраняет линейную меру на коротком различимом спаде уточнённого пика.
Private Function TryContinueRefinedShear(ByVal history As Collection, ByRef left As TBranchPoint, ByRef current As TBranchPoint) As Boolean
    If Not UsesRefinedTransverseShoulders() Then Exit Function
    If mVerifiedPeakFields Is Nothing Or mTrace Is Nothing Then Exit Function
    If current.historyIndex - mVerifiedPeak.historyIndex < 3 Or current.historyIndex <> history.Count Then Exit Function
    Dim old() As Double, anchor() As Double, older() As Double, solved() As Double, actual() As Double
    Dim fraction As Double, priorLoad As Double, olderLoad As Double, spacing As Double, stepSize As Double
    anchor = history(history.Count): old = history(history.Count - 1): older = history(history.Count - 2)
    spacing = CoordinateOf(anchor) - CoordinateOf(old)
    If spacing <= 0# Or CoordinateOf(old) <= CoordinateOf(older) Then Exit Function
    mTrace.ReadPoint history.Count - 1, fraction, priorLoad
    If fraction <> 1# Then Exit Function
    mTrace.ReadPoint history.Count - 2, fraction, olderLoad
    If fraction <> 1# Or olderLoad <= priorLoad Or priorLoad <= current.Lambda Then Exit Function
    Dim point As TBranchPoint, previous As TBranchPoint, toleranceScale As Double
    Dim accepted As Boolean, i As Long, trial As Long, prediction As Variant, guess As Double
    Dim fieldDistance As Double, projection As Double, reference As Double, previousUse As Double
    previous.historyIndex = history.Count - 1: previous.Lambda = priorLoad: previous.coordinate = CoordinateOf(old)
    stepSize = 0.5 * spacing: toleranceScale = 0.0002
    mPeakVerificationDetails = mPeakVerificationDetails & " | Строгий короткий поиск по среднему сдвигу."
    For i = 1 To 6
        accepted = False
        For trial = 1 To 3
            If mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit Function
            point.coordinate = current.coordinate + stepSize
            If Not PrepareSecantSeed(history, previous, current, point.coordinate, prediction, guess) Then Exit Function
            If probe(point, guess, initialField:=prediction, equilibriumScale:=toleranceScale, acceptedLambda:=current.Lambda) Then
                If point.Lambda > 0# And point.Lambda <= mLocalPeak And Not BeyondMaterialLimit() Then
                    If mSolver.SpatialPeakStrictState(mOffset, mDirection, point.Lambda, mProjection, point.coordinate) Then
                        mSolver.copyTrial solved, actual
                        old = history(history.Count - 1): anchor = history(history.Count)
                        If mSolver.SpatialIncrementAdvances(old, anchor, solved, projection, reference) Then
                            fieldDistance = mSolver.SpatialFieldDistance(anchor, solved)
                            If fieldDistance <= 2# * stepSize * mSolver.SpatialFieldDistance(old, anchor) / spacing Then
                                accepted = mSolver.TrialLambdaUncertainty(0.000001, 0#, point.uncertainty)
                            End If
                        End If
                    End If
                End If
            End If
            If accepted Then Exit For
            mSolver.DiscardStep: stepSize = 0.5 * stepSize
        Next trial
        If Not accepted Then Exit Function
        previousUse = mSolver.GoverningMaterialUse(True)
        AcceptPoint history, point
        left = current: previous = current: current = point
        spacing = current.coordinate - previous.coordinate
        mPeakVerificationDetails = mPeakVerificationDetails & " | Строгий сдвиг lambda=" & CStr(point.Lambda) & ",sigma=" & CStr(point.uncertainty)
        If TryCompleteNearMaterial(history, left, current, previousUse) Then
            TryContinueRefinedShear = True: Exit Function
        End If
        If TryCompleteFirstPeak(history, current, useStrictFollowing:=True) Then

            TryContinueRefinedShear = True: Exit Function
        End If
        stepSize = 1.35 * stepSize
    Next i
End Function

' Отличает инженерное завершение по первому пику от завершения ветви материальным ограничением.
Friend Property Get FirstPeakDropReached() As Boolean
    FirstPeakDropReached = mFirstPeakDropReached
End Property

' Показывает, применялась ли у контроллера локальная остановка по первому пику.
Friend Property Get UsesFirstPeakStop() As Boolean
    If Not mSearchAccuracy Is Nothing Then UsesFirstPeakStop = mSearchAccuracy.StopAfterFirstPeak
End Property




' Восстанавливает короткую причину после прерывания внешним общим бюджетом; принятая история не изменяется.
Friend Sub RecordInterruptedSearch(ByVal interruptionDetails As String)
    StopSearch interruptionDetails, materialAwaitingPeak:=mGoverningPeakUnresolved
    ' Истёкший бюджет не позволяет повторно вызывать наблюдатель; внешний слой сохраняет уже принятые поля.
End Sub

' Определяет стадию по последним принятым нагрузкам, не подменяя фактическое направление самим наличием пика.
Private Function CurrentBranchDescending() As Boolean
    If mTrace Is Nothing Then Exit Function
    If mTrace.count < 2 Then Exit Function
    Dim beforeFraction As Double, afterFraction As Double, beforeFactor As Double, afterFactor As Double
    mTrace.ReadPoint mTrace.count - 1, beforeFraction, beforeFactor
    mTrace.ReadPoint mTrace.count, afterFraction, afterFactor
    If beforeFraction <> 1# Or afterFraction <> 1# Then Exit Function
    CurrentBranchDescending = (afterFactor < beforeFactor - LoadResolution(beforeFactor))
End Function

' Возвращает фактический спад для успешного инженерного завершения; это не деформация разрушения.
Friend Property Get FirstPeakActualDropPercent() As Double
    FirstPeakActualDropPercent = mFirstPeakActualDrop
End Property










' Переносит левую опору на более раннее равновесие с меньшей нагрузкой и той же линейной мерой деформации.
' Нелинейная координата H исключена: её прежнее значение нельзя получать из текущей материальной истории.
Private Function TryMovePeakAnchorLeft(ByVal history As Collection, ByVal trace As CCoupledLoadTrace, _
        ByRef left As TBranchPoint) As Boolean
    If history Is Nothing Or trace Is Nothing Or mUsesEnvelopeControl Then Exit Function
    If Not mSolver.HasPrincipalBoundaries Or history.count <> trace.count Then Exit Function
    Dim index As Long, fraction As Double, factor As Double, field() As Double, coordinate As Double
    For index = left.historyIndex - 1 To 1 Step -1
        trace.ReadPoint index, fraction, factor
        If fraction <> 1# Then Exit Function
        field = history(index): coordinate = CoordinateOf(field)
        If coordinate < left.coordinate And factor < left.Lambda Then
            left.historyIndex = index: left.coordinate = coordinate: left.Lambda = factor: left.uncertainty = 0#
            TryMovePeakAnchorLeft = True
            Exit Function
        End If
    Next index
End Function









' -------------------- ДЛЯ ТЕСТОВ --------------------
' Подключает общий приёмник численных проб; по умолчанию диагностическая запись отключена.
Friend Sub TestSetArcProbeCapture(ByVal records As Collection, Optional ByVal capturePeak As Boolean = False)
    Set mTestArcProbeRecords = records
    mTestCapturePeak = capturePeak: mTestPeakReplay = 0
    If Not records Is Nothing Then mTestArcProbeGroup = records.count + 1
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет значения реального контроллера без новых материальных проб, коммитов, файловых операций или изменения шагов.
Private Sub TestRecordArcProbe(ByVal phase As Long, ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint, ByRef trial As TBranchPoint, ByVal nominal As Double, ByVal increment As Double, _
        ByVal minimum As Double, ByVal target As Double, ByVal initialLambda As Double, ByRef initialField As Variant, _
        Optional ByVal rawSolved As Long = -1, Optional ByVal retained As Long = -1, Optional ByVal smooth As Long = -1, _
        Optional ByVal rejection As Long = 0, Optional ByVal copyTrial As Boolean = False)
    If mTestArcProbeRecords Is Nothing Then Exit Sub
    If Not mUsesPostPeakSpatialArc Then Exit Sub
    Dim accepted() As Double, previous() As Double, seed() As Double, field() As Double, actual() As Double
    accepted = history(current.historyIndex): previous = history(current.historyIndex - 1)
    ReDim seed(1 To UBound(accepted)): ReDim field(1 To UBound(accepted)): ReDim actual(1 To 6)
    Dim hasSeed As Boolean: hasSeed = IsArray(initialField)
    If hasSeed Then seed = initialField
    Dim iterations As Long, ResultCode As Long, trialLambda As Double, trialCoordinate As Double, materialUse As Double
    iterations = -1: ResultCode = -1: trialLambda = -1#: trialCoordinate = -1#: materialUse = -1#
    If rawSolved >= 0 Then
        iterations = mSolver.IterationCount: ResultCode = CLng(mSolver.ResultMeta.ResultCode)
    End If
    If rawSolved = 1 Then trialLambda = trial.Lambda: trialCoordinate = trial.coordinate
    If copyTrial Then
        mSolver.copyTrial field, actual
        If Not mReinforcement Is Nothing Then materialUse = mSolver.GoverningMaterialUse(False)
    End If
    Dim packet As Variant
    packet = Array(mTestArcProbeGroup, phase, mProbeCount, mSolver.acceptedRevision, history.count, _
        current.historyIndex, left.historyIndex, current.Lambda, left.Lambda, current.coordinate, left.coordinate, _
        nominal, increment, minimum, target, initialLambda, Abs(CLng(hasSeed)), rawSolved, retained, smooth, rejection, _
        Abs(CLng(copyTrial)), iterations, ResultCode, trialLambda, trialCoordinate, materialUse, _
        mAbsTol, mRelTol, POST_PEAK_ARC_EQUILIBRIUM_SCALE, mMaxIterations, mFieldControlChanges)
    mTestArcProbeRecords.Add Array(packet, mProjection, seed, accepted, previous, field, actual)
End Sub



' Назначает одну более крупную пробу на принятой ревизии после отклонения сошедшегося поля по радиусу дуги.
' Вызывающая проверка уже подтвердила положительное пространственное продвижение; новое поле решается и проверяется заново.
Private Function TryExpandArcLocalityStep(ByVal history As Collection, ByRef current As TBranchPoint, _
        ByVal currentStep As Double, ByVal minimum As Double, ByRef proposed As Double) As Boolean
    proposed = 0#
    If Not mUsesPostPeakSpatialArc Or Not mFollowingLocalPeak Then Exit Function
    If Not mSolver.HasPrincipalBoundaries Then Exit Function
    If mArcLocalityRecoveryRevision = mSolver.acceptedRevision Then Exit Function
    If mProbeCount >= mProbeBudget Or mSolver.WallTimeExpired Then Exit Function
    If history Is Nothing Then Exit Function
    If history.count < 2 Or current.historyIndex <> history.count Or currentStep <= 0# Then Exit Function
    If BeyondMaterialLimit() Then Exit Function
    Dim previous() As Double, accepted() As Double, spacing As Double, ceiling As Double
    previous = history(current.historyIndex - 1): accepted = history(current.historyIndex)
    spacing = mSolver.SpatialFieldDistance(previous, accepted)
    If spacing <= 0# Then Exit Function
    ceiling = ARC_LOCALITY_RECOVERY_CEILING * spacing
    proposed = ARC_LOCALITY_RECOVERY_RATIO * spacing
    If currentStep >= proposed Then proposed = GeomMin(ceiling, ARC_LOCALITY_RECOVERY_RATIO * currentStep)
    If proposed <= currentStep Or proposed < minimum Or current.coordinate + proposed <= current.coordinate Then Exit Function
    mArcLocalityRecoveryRevision = mSolver.acceptedRevision
    mArcLocalityRecoveryRequests = mArcLocalityRecoveryRequests + 1
    TryExpandArcLocalityStep = True
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет решённое плечо максимума и уже готовую матрицу; точная история копируется из решателя без повторного обновления материала.
Private Sub TestRecordPeakProbe(ByVal leftIndex As Long, ByVal shoulder As Long, ByVal position As Long, _
        ByRef point As TBranchPoint, ByVal toleranceScale As Double)
    If Not mTestCapturePeak Or mTestArcProbeRecords Is Nothing Then Exit Sub
    Dim info As Variant, projection() As Double, field() As Double, matrix() As Double, residual() As Double, prefix() As Double
    mSolver.TestCopyControlledLinearization mAbsTol * toleranceScale, mRelTol * toleranceScale, info, projection, field, matrix, residual, prefix
    Dim packet As Variant
    packet = Array(mTestArcProbeGroup, 50, mTestPeakReplay, leftIndex, shoulder, position, point.coordinate, _
        point.lambda, point.uncertainty, toleranceScale, mSolver.AcceptedRevision)
    mTestArcProbeRecords.Add Array(packet, projection, field, matrix, residual, info, prefix)
End Sub

' Выбирает пространственную секущую для совместного действия продольных усилий и кручения или поперечного сдвига.
' Учитывает как постоянную, так и масштабируемую часть выбранного пути нагрузки.
Private Function UsesCombinedSpatialLoads() As Boolean
    Dim normalAction As Boolean, transverseAction As Boolean, i As Long
    For i = 1 To 3
        If mOffset(i) <> 0# Or mDirection(i) <> 0# Then normalAction = True
        If mOffset(i + 3) <> 0# Or mDirection(i + 3) <> 0# Then transverseAction = True
    Next i
    UsesCombinedSpatialLoads = normalAction And transverseAction
End Function

' Повторяет ветвь от общей принятой истории с двумя размерами шага.
' Сопоставляет окрестности вершин и проверяет спад с учётом погрешности множителя нагрузки.
Private Function VerifySpatialFirstPeak(ByVal history As Collection, ByRef anchor As TBranchPoint, ByRef installed As Boolean) As Boolean
    If anchor.historyIndex < 2 Or mTrace Is Nothing Or mSolver.WallTimeExpired Then Exit Function
    Dim a() As Double, b() As Double, lambdaA As Double, fraction As Double
    a = history(anchor.historyIndex - 1): b = history(anchor.historyIndex)
    mTrace.ReadPoint anchor.historyIndex - 1, fraction, lambdaA
    If fraction <> 1# Then Exit Function
    Dim incoming As Double: incoming = mSolver.SpatialFieldDistance(a, b)
    If incoming <= 0# Then Exit Function
    Dim common As New Collection, commonTrace As CCoupledLoadTrace, i As Long
    For i = 1 To anchor.historyIndex: common.Add history(i): Next i
    Set commonTrace = mTrace.CopyPrefix(anchor.historyIndex)
    If Not mSolver.ReplayAcceptedFields(common, common.count) Then Exit Function
    Dim witness As TBranchPoint, commonField() As Double, stepSize As Double
    stepSize = 0.25 * incoming
    Do
        If SpatialPeakTrial(a, b, lambdaA, anchor.Lambda, stepSize, witness, commonField) Then Exit Do
        stepSize = stepSize * 0.5
        If stepSize < incoming / 128# Or mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit Function
    Loop
    mSolver.AcceptStep: common.Add commonField: commonTrace.Add 1#, witness.Lambda
    witness.historyIndex = common.count
    Dim amplitude As Double, fineAmplitude As Double, rough As TBranchPoint, peak As TBranchPoint, tail As TBranchPoint
    Dim fields As Collection, trace As CCoupledLoadTrace, coarseFields As Collection, coarseTrace As CCoupledLoadTrace
    Dim oldBest As Double: oldBest = mBestLambda
    If Not SpatialPeakPass(common, commonTrace, witness, incoming, False, rough, tail, amplitude, fields, trace) Then Exit Function
    Set coarseFields = fields: Set coarseTrace = trace
    mPeakVerificationDetails = mPeakVerificationDetails & " | coarse peak=" & CStr(rough.Lambda)
    If Not mSolver.ReplayAcceptedFields(common, common.count) Then Exit Function
    If Not SpatialPeakPass(common, commonTrace, witness, incoming * 0.5, True, peak, tail, fineAmplitude, fields, trace) Then Exit Function
    Dim neighborhoodReason As String
    If Not SameSpatialPeakNeighborhood(common, commonTrace, coarseFields, coarseTrace, rough.historyIndex, _
            fields, trace, peak.historyIndex, neighborhoodReason) Then
        mPeakVerificationDetails = mPeakVerificationDetails & " | spatial neighborhood rejected: " & neighborhoodReason
        Exit Function
    End If
    mPeakVerificationDetails = mPeakVerificationDetails & " | spatial neighborhood confirmed"
    Dim uncertainty As Double, accuracy As Double
    uncertainty = rough.uncertainty + peak.uncertainty
    accuracy = GeomMax(fineAmplitude + peak.uncertainty, Abs(peak.Lambda - rough.Lambda) + uncertainty)
    accuracy = GeomMax(accuracy, oldBest - peak.Lambda)
    accuracy = GeomMax(accuracy, PrefixMaximumLambda(anchor.historyIndex) - peak.Lambda)
    If Not mSearchAccuracy.HasVerifiedPeakDrop(peak.Lambda, accuracy, peak.uncertainty, tail.Lambda, tail.uncertainty) Then Exit Function
    Dim design As Long: design = mDesignHistoryIndex
    If design > anchor.historyIndex Then design = 0
    If design = 0 And peak.Lambda >= 1# Then
        Dim designLeft As Long: designLeft = RefinedDesignLeftIndex(trace)
        If designLeft = 0 Then Exit Function
        If Not VerifyRefinedDesign(fields, designLeft, design) Then Exit Function
        If design = 0 Then Exit Function
    End If
    If mUnverifiedDecline Then Exit Function
    installed = True
    Set mLimitTrace = trace
    RetainVerifiedPeak anchor.historyIndex, peak, accuracy, fields, design
    mBestLambda = GeomMax(PrefixMaximumLambda(anchor.historyIndex), peak.Lambda)
    mPeakVerificationDetails = mPeakVerificationDetails & " | spatial resolutions peak=" & CStr(rough.Lambda) & "," & CStr(peak.Lambda) & _
        "; accuracy=" & CStr(accuracy) & "; fall end=" & CStr(tail.Lambda)
    VerifySpatialFirstPeak = TryCompleteFirstPeak(fields, tail, trace)
End Function

' Каждая принимаемая точка имеет ограниченную длину и положительное продвижение вдоль предыдущей секущей.
Private Function SpatialPeakTrial(ByRef older() As Double, ByRef current() As Double, ByVal olderLambda As Double, _
        ByVal currentLambda As Double, ByVal requested As Double, ByRef point As TBranchPoint, ByRef field() As Double, _
        Optional ByVal resolution As Long = 0) As Boolean
    If mProbeCount >= mProbeBudget Or mSolver.WallTimeExpired Then Exit Function
    Dim move() As Double, row() As Double, coordinate As Double, spacing As Double, i As Long
    move = current
    For i = 1 To UBound(move): move(i) = current(i) - older(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(older, current, move, row, coordinate, spacing) Then Exit Function
    Dim ratio As Double: ratio = requested / spacing
    Dim prediction() As Double, startingLambda As Double, seed As Variant
    prediction = current
    For i = 1 To UBound(move): prediction(i) = current(i) + ratio * move(i): Next i
    seed = prediction: startingLambda = currentLambda + ratio * (currentLambda - olderLambda)
    mProbeCount = mProbeCount + 1: mShoulderProbes = mShoulderProbes + 1
    Dim solved As Boolean
    solved = mSolver.TryDeformationStep(mOffset, mDirection, row, coordinate + requested, startingLambda, point.Lambda, _
        GeomMin(mAbsTol, 0.0000000001), GeomMin(mRelTol, 0.0000000001), CLng(GeomMin(mMaxIterations, 12)), initialField:=seed)
    If solved Then
        Dim actual() As Double, distance As Double, advance As Double, reference As Double
        If point.Lambda <= 0# Or point.Lambda > mMaximumLambda Then GoTo Failed
        If Not mSolver.SpatialPeakStrictState(mOffset, mDirection, point.Lambda, row, coordinate + requested) Then GoTo Failed
        mSolver.copyTrial field, actual
        If Not mSolver.SpatialIncrementAdvances(older, current, field, advance, reference) Then GoTo Failed
        distance = mSolver.SpatialFieldDistance(current, field)
        If distance > 3# * requested Then GoTo Failed
        If Not mSolver.TrialLambdaUncertainty(0.000001, 0#, point.uncertainty) Then GoTo Failed
        point.coordinate = CoordinateOf(field)
        If mTestCapturePeak And Not mTestArcProbeRecords Is Nothing Then
            Dim info As Variant, projection() As Double, saved() As Double, matrix() As Double, residual() As Double, prefix() As Double
            mSolver.TestCopyControlledLinearization 0.000001, 0#, info, projection, saved, matrix, residual, prefix
            Dim packet As Variant
            packet = Array(mTestArcProbeGroup, 51, resolution, mProbeCount, point.Lambda, point.uncertainty, _
                distance, advance, requested, actual(1), actual(2), actual(3), actual(4), actual(5), actual(6))
            mTestArcProbeRecords.Add Array(packet, projection, saved, matrix, residual, info, prefix)
        End If
        mPeakVerificationDetails = mPeakVerificationDetails & " | spatial=" & CStr(point.Lambda) & ",sigma=" & CStr(point.uncertainty) & _
            ",ds=" & CStr(distance) & ",cos=" & CStr(advance / distance)
        SpatialPeakTrial = True: Exit Function
    End If
Failed:
    mSolver.DiscardStep
End Function

' Прослеживает отдельную историю материала с заданным шагом до различимого первого пика и подтверждённого спада.
' Для оценки высоты пика сохраняет поля и множители двух соседних равновесий.
Private Function SpatialPeakPass(ByVal common As Collection, ByVal commonTrace As CCoupledLoadTrace, ByRef witness As TBranchPoint, _
        ByVal nominal As Double, ByVal fine As Boolean, ByRef peak As TBranchPoint, ByRef tail As TBranchPoint, ByRef sampling As Double, _
        ByRef fields As Collection, ByRef trace As CCoupledLoadTrace) As Boolean
    Set fields = New Collection
    Dim item As Variant
    For Each item In common: fields.Add item: Next item
    Set trace = commonTrace.CopyPrefix(commonTrace.count)
    Dim older() As Double, current() As Double, field() As Double, previous As TBranchPoint, present As TBranchPoint, following As TBranchPoint
    older = fields(fields.count - 1): current = fields(fields.count): present = witness
    Dim fraction As Double: trace.ReadPoint fields.count - 1, fraction, previous.Lambda
    Dim attempts As Long, stepSize As Double, retry As Double: retry = 1#
    Dim travelled As Double, distanceToPeak As Double, acceptedStep As Double
    Dim found As Boolean, haveTwo As Boolean, extensionUsed As Boolean
    Dim guaranteedDrop As Double, predictedLoad As Double
    If fine Then mPeakVerificationDetails = mPeakVerificationDetails & " | fine resolution" Else mPeakVerificationDetails = mPeakVerificationDetails & " | coarse resolution"
    Do While Not mSolver.WallTimeExpired And mProbeCount + 1 < mProbeBudget
        stepSize = retry * GeomMin(nominal, 1.5 * mSolver.SpatialFieldDistance(older, current))
        If SpatialPeakTrial(older, current, previous.Lambda, present.Lambda, stepSize, following, field, 1 + Abs(CLng(fine))) Then
            mSolver.AcceptStep: fields.Add field: trace.Add 1#, following.Lambda
            acceptedStep = mSolver.SpatialFieldDistance(current, field)
            following.historyIndex = fields.count
            If haveTwo And Not found Then
                If present.Lambda - present.uncertainty > previous.Lambda + previous.uncertainty And _
                        present.Lambda - present.uncertainty > following.Lambda + following.uncertainty Then
                    found = True: peak = present: distanceToPeak = travelled
                    sampling = GeomMax(present.Lambda - previous.Lambda + previous.uncertainty, present.Lambda - following.Lambda + following.uncertainty)
                ElseIf present.Lambda >= previous.Lambda And present.Lambda > following.Lambda Then
                    Exit Function
                End If
            End If
            If found Then
                If following.Lambda - following.uncertainty > peak.Lambda + peak.uncertainty Then Exit Function
                If mSearchAccuracy.HasRequiredPeakDrop(peak.Lambda, peak.uncertainty, following.Lambda, following.uncertainty) Then
                    tail = following: SpatialPeakPass = True: Exit Function
                End If
                ' Две сетки шагов проверяют окрестность вершины. Для более далёкого спада продолжается обычная ветвь после проверки плеч.
                If travelled + acceptedStep - distanceToPeak > 2# * GeomMax(nominal, distanceToPeak) Then
                    guaranteedDrop = present.Lambda - present.uncertainty - following.Lambda - following.uncertainty
                    predictedLoad = GeomMax(0#, following.Lambda - guaranteedDrop)
                    If extensionUsed Or guaranteedDrop <= 0# Or _
                            Not mSearchAccuracy.HasRequiredPeakDrop(peak.Lambda, peak.uncertainty, predictedLoad, following.uncertainty) Then
                        mPeakVerificationDetails = mPeakVerificationDetails & " | Заданный спад лежит вне проверенного правого плеча."
                        Exit Function
                    End If
                    extensionUsed = True
                    mPeakVerificationDetails = mPeakVerificationDetails & " | Следующий шаг может подтвердить заданный спад."
                End If
            End If
            If Not haveTwo And following.Lambda + following.uncertainty < present.Lambda - present.uncertainty Then Exit Function
            travelled = travelled + acceptedStep
            haveTwo = True: older = current: current = field: previous = present: present = following: retry = 1#
        Else
            retry = 0.5 * retry
            If retry < 0.015625 Then Exit Function
        End If
    Loop
End Function

' Суммирует среднеквадратичные расстояния между принятыми полями от общего исходного состояния до правого соседа вершины.
Private Function PeakArcLengths(ByVal fields As Collection, ByVal anchor As Long, ByVal peak As Long, _
        ByRef arc() As Double) As Boolean
    If anchor < 1 Or peak <= anchor + 1 Or peak >= fields.count Then Exit Function
    ReDim arc(anchor To peak + 1)
    Dim a() As Double, b() As Double, i As Long, ds As Double
    a = fields(anchor)
    For i = anchor + 1 To peak + 1
        b = fields(i): ds = mSolver.SpatialFieldDistance(a, b)
        arc(i) = arc(i - 1) + ds
        If arc(i) <= arc(i - 1) Then Exit Function
        a = b
    Next i
    PeakArcLengths = True
End Function

' Сверяет все предшествующие поля, доли постоянной нагрузки и множители обоих проходов до их разделения.
Private Function SamePeakPrefix(ByVal common As Collection, ByVal baseTrace As CCoupledLoadTrace, _
        ByVal path As Collection, ByVal loads As CCoupledLoadTrace) As Boolean
    If common.count < 2 Or common.count > path.count Or path.count <> loads.count Or common.count <> baseTrace.count Then Exit Function
    Dim i As Long, j As Long, a() As Double, b() As Double, fa As Double, fb As Double, la As Double, lb As Double
    For i = 1 To common.count
        baseTrace.ReadPoint i, fa, la: loads.ReadPoint i, fb, lb
        If fa <> fb Or la <> lb Then Exit Function
        a = common(i): b = path(i)
        If LBound(a) <> LBound(b) Or UBound(a) <> UBound(b) Then Exit Function
        For j = LBound(a) To UBound(a)
            If a(j) <> b(j) Then Exit Function
        Next j
    Next i
    SamePeakPrefix = True
End Function

' Линейно интерполирует поле между соседними узлами для геометрического сопоставления двух проходов.
Private Sub PeakSegmentField(ByRef a() As Double, ByRef b() As Double, ByVal fraction As Double, ByRef field() As Double)
    Dim j As Long: field = a
    For j = 1 To mSolver.PhysicalDegreeCount
        field(j) = a(j) + fraction * (b(j) - a(j))
    Next j
End Sub

' Положительная проекция между касательными требуется на каждой общей части двух реальных сегментов.
' Рассогласование линейно интерполированных полей проверяется на концах этой части:
' норма разности аффинных функций внутри не превосходит большего из граничных значений.
Private Function ComparePeakSegments(ByVal coarse As Collection, ByVal fine As Collection, _
        ByRef s() As Double, ByRef t() As Double, ByVal i As Long, ByVal j As Long, ByVal lo As Double, ByVal hi As Double, _
        ByVal eps As Double, ByRef maxRatio As Double, ByRef minCos As Double, ByRef reason As String, Optional ByVal commonPhase As Boolean = False) As Boolean
    Dim a() As Double, b() As Double, c() As Double, d() As Double, u() As Double, v() As Double
    a = coarse(i): b = coarse(i + 1): c = fine(j): d = fine(j + 1)
    Dim ds As Double, dt As Double, limit As Double, k As Long
    ds = s(i + 1) - s(i): dt = t(j + 1) - t(j)
    Dim metricDS As Double, metricDT As Double
    metricDS = ds: metricDT = dt
    If commonPhase Then
        metricDS = mSolver.SpatialFieldDistance(a, b): metricDT = mSolver.SpatialFieldDistance(c, d)
    End If
    limit = 0.5 * GeomMin(metricDS, metricDT)
    If limit <= eps Then reason = "unresolved spacing": Exit Function
    u = a: v = c
    For k = 1 To mSolver.PhysicalDegreeCount
        u(k) = (b(k) - a(k)) / metricDS: v(k) = (d(k) - c(k)) / metricDT
    Next k
    Dim gap As Double, cosine As Double, coord As Variant
    gap = mSolver.SpatialFieldDistance(u, v)
    cosine = 1# - 0.5 * gap * gap
    minCos = GeomMin(minCos, cosine)
    If cosine <= eps / limit Then reason = "orientation": Exit Function
    For Each coord In Array(lo, hi)
        PeakSegmentField a, b, (CDbl(coord) - s(i)) / ds, u
        PeakSegmentField c, d, (CDbl(coord) - t(j)) / dt, v
        gap = mSolver.SpatialFieldDistance(u, v): maxRatio = GeomMax(maxRatio, gap / limit)
        If gap + eps >= limit Then reason = "field corridor": Exit Function
    Next coord
    ComparePeakSegments = True
End Function

' Проверяет, что соседние равновесия двух проходов ограничивают одну и ту же вершину.
' Сопоставляет длины участков и расхождение интерполированных полей на общей части ветви.
Private Function SameSpatialPeakNeighborhood(ByVal common As Collection, ByVal baseTrace As CCoupledLoadTrace, _
        ByVal coarse As Collection, ByVal ct As CCoupledLoadTrace, ByVal ci As Long, _
        ByVal fine As Collection, ByVal ft As CCoupledLoadTrace, ByVal fi As Long, ByRef reason As String, _
        Optional ByRef peakOutsideBracket As Boolean = False, Optional ByVal leadingCoarse As Boolean = False, _
        Optional ByVal leadingFine As Boolean = False, Optional ByVal pairedActivation As Boolean = False) As Boolean
    peakOutsideBracket = False
    reason = "prefix"
    If Not SamePeakPrefix(common, baseTrace, coarse, ct) Then Exit Function
    If Not SamePeakPrefix(common, baseTrace, fine, ft) Then Exit Function
    Dim s() As Double, t() As Double, anchor As Long: anchor = common.count - 1
    reason = "arc knots"
    Dim c As Long, f As Long, lastC As Long, lastF As Long, compareLeading As Boolean
    c = ci: f = fi: lastC = ci: lastF = fi: compareLeading = leadingCoarse Or leadingFine
    If compareLeading Then
        If leadingCoarse Then c = c - 1
        If leadingFine Then f = f - 1
        If c <= common.Count Or f <= common.Count Then Exit Function
        lastC = coarse.Count - 1: lastF = fine.Count - 1
    End If
    If Not PeakArcLengths(coarse, anchor, lastC, s) Or Not PeakArcLengths(fine, anchor, lastF, t) Then Exit Function
    Dim eps As Double, extent As Double, overlap As Double, spacing As Double
    extent = GeomMax(s(ci + 1), t(fi + 1))
    eps = 32# * 2.22044604925031E-16 * (GeomMax(ci, fi) - anchor + 2#) * extent
    overlap = GeomMin(s(c + 1), t(f + 1)) - GeomMax(s(c - 1), t(f - 1))
    mPeakVerificationDetails = mPeakVerificationDetails & " | RMS brackets=" & CStr(s(c - 1)) & "," & CStr(s(c)) & "," & CStr(s(c + 1)) & _
        " / " & CStr(t(f - 1)) & "," & CStr(t(f)) & "," & CStr(t(f + 1)) & "; overlap=" & CStr(overlap) & "; roundoff=" & CStr(eps)
    reason = "separate brackets"
    If overlap <= eps Then peakOutsideBracket = True: Exit Function
    reason = "peak outside other bracket"
    If t(f) <= s(c - 1) + eps Or t(f) >= s(c + 1) - eps Or s(c) <= t(f - 1) + eps Or s(c) >= t(f + 1) - eps Then peakOutsideBracket = True: Exit Function
    Dim i As Long, j As Long, different As Boolean
    For i = -1 To 1
        If Abs(s(c + i) - t(f + i)) > eps Then different = True
    Next i
    reason = "indistinguishable grids"
    If Not different Then Exit Function
    spacing = GeomMin(GeomMin(s(c) - s(c - 1), s(c + 1) - s(c)), GeomMin(t(f) - t(f - 1), t(f + 1) - t(f)))
    Dim a() As Double, b() As Double, peakGap As Double
    a = coarse(c): b = fine(f): peakGap = mSolver.SpatialFieldDistance(a, b)
    mPeakVerificationDetails = mPeakVerificationDetails & "; peak field gap=" & CStr(peakGap) & "; peak resolution=" & CStr(spacing)
    reason = "peak fields"
    If peakGap + eps >= spacing Then Exit Function
    Dim lo As Double, hi As Double, nextS As Double, nextT As Double, maxRatio As Double, minCos As Double
    i = common.count: j = common.count: minCos = 1#
    Dim toArc As Double
    toArc = GeomMin(s(ci + 1), t(fi + 1))
    If compareLeading Then
        toArc = GeomMax(toArc, GeomMax(s(ci), t(fi)))
        If GeomMin(s(lastC + 1), t(lastF + 1)) < toArc Then reason = "incomplete peak corridor": Exit Function
    End If
    Do While i <= lastC And j <= lastF
        lo = GeomMax(s(i), t(j)): nextS = s(i + 1): nextT = t(j + 1): hi = GeomMin(toArc, GeomMin(nextS, nextT))
        If lo >= toArc Then Exit Do
        If hi > lo + eps Then
            If Not ComparePeakSegments(coarse, fine, s, t, i, j, lo, hi, eps, maxRatio, minCos, reason) Then
                If pairedActivation And reason = "orientation" And Not compareLeading Then
                    Dim corridor As New CCoupledASDPeakCorridor
                    If corridor.Matches(mSolver, coarse, fine, common.Count, ci, fi, eps) Then
                        SameSpatialPeakNeighborhood = True: reason = "matched material switch"
                    End If
                End If
                Exit Function
            End If
        End If
        If nextS <= nextT Then i = i + 1
        If nextT <= nextS Then j = j + 1
    Loop
    reason = "confirmed"
    mPeakVerificationDetails = mPeakVerificationDetails & "; max corridor ratio=" & CStr(maxRatio) & "; min cos=" & CStr(minCos)
    SameSpatialPeakNeighborhood = True
End Function

' Использует сошедшееся нисходящее поле как ориентир до принятия шага. При отказе восстанавливается фактически принятая история.
Private Function CanPrepareDropWitness(ByVal history As Collection, ByRef current As TBranchPoint, ByRef trial As TBranchPoint) As Boolean
    If mUnverifiedDecline Or mStoredDropAttempted Or mRisingDropAttempted Or mSpatialPeakAttempted Then Exit Function
    If mTrace Is Nothing Or history.Count < 3 Or current.historyIndex <> history.Count Or trial.Lambda <= 0# Then Exit Function
    CanPrepareDropWitness = mSearchAccuracy.HasRequiredPeakDrop(mBestLambda, 0#, trial.Lambda, 0#)
End Function

' Добавляет сошедшуюся пробу только в историю-ориентир для независимой проверки спада.
Private Function TryPreparedDropWitness(ByVal history As Collection, ByRef current As TBranchPoint, ByRef trial As TBranchPoint, ByRef declined() As Double) As Boolean
    Dim probeTrace As CCoupledLoadTrace, prepared As New Collection, item As Variant, tail As TBranchPoint
    Set probeTrace = mTrace.CopyPrefix(history.Count)
    For Each item In history: prepared.Add item: Next item
    tail = trial: prepared.Add declined: tail.historyIndex = prepared.Count: probeTrace.Add 1#, trial.Lambda
    TryPreparedDropWitness = TryStoredDrop(prepared, probeTrace, tail, history, True)
End Function

' Уточняет один пик на вложенных разбиениях с общим материальным префиксом. Допустимость и спад проверяются на решённых полях.
Private Function TryStoredDrop(ByVal history As Collection, ByVal sourceTrace As CCoupledLoadTrace, ByRef current As TBranchPoint, _
        ByVal acceptedHistory As Collection, ByVal risingShoulder As Boolean) As Boolean
    If Not mSearchAccuracy.StopAfterFirstPeak Or Not mSolver.HasPrincipalBoundaries Then Exit Function
    If mStoredDropAttempted Or (risingShoulder And mRisingDropAttempted) Then Exit Function
    If Not mVerifiedPeakFields Is Nothing Or mTrace Is Nothing Then Exit Function
    If risingShoulder Then
        If mUnverifiedDecline Or mUnverifiedDips <> mRecoveredDips Then Exit Function
    Else
        If Not mUnverifiedDecline Or mUnverifiedDips - mRecoveredDips <> 1 Then Exit Function
    End If
    If history.Count <> sourceTrace.Count Or current.historyIndex <> history.Count Then Exit Function
    If mBestLambda <= 0# Or Not mSearchAccuracy.HasRequiredPeakDrop(mBestLambda, 0#, current.Lambda, 0#) Then Exit Function
    Dim i As Long, fraction As Double, factor As Double, best As Double, index As Long, anchor As Long, dropIndex As Long
    For i = 1 To history.Count
        sourceTrace.ReadPoint i, fraction, factor
        If fraction = 1# Then
            If factor > best Then
                best = factor: index = i
            ElseIf best > 0# Then
                If mSearchAccuracy.HasRequiredPeakDrop(best, 0#, factor, 0#) Then
                    dropIndex = i
                    Exit For
                End If
            End If
        End If
    Next i
    If dropIndex = 0 Or index < 3 Or index >= dropIndex Or mBestLambda > best Then Exit Function
    For i = index - 1 To 2 Step -1
        sourceTrace.ReadPoint i, fraction, factor
        If fraction <> 1# Then Exit Function
        If factor < best * (1# - mSearchAccuracy.PeakDropPercent / 100#) Then anchor = i: Exit For
    Next i
    If anchor = 0 Or (best >= 1# And (mDesignHistoryIndex = 0 Or mDesignHistoryIndex > anchor)) Then Exit Function
    Dim level As Double, following As Double, guideTrace As CCoupledLoadTrace
    level = best * (1# - mSearchAccuracy.PeakDropPercent / 100#)
    If risingShoulder Then
        If dropIndex <> history.Count Then Exit Function
        sourceTrace.ReadPoint anchor, fraction, factor: sourceTrace.ReadPoint anchor + 1, fraction, following
        If following - factor <= best - level Then Exit Function
    End If
    If risingShoulder Then mRisingDropAttempted = True Else mStoredDropAttempted = True
    Dim common As New Collection, commonTrace As CCoupledLoadTrace
    For i = 1 To anchor: common.Add history(i): Next i
    Set commonTrace = sourceTrace.CopyPrefix(anchor)
    Dim guide As New Collection
    For i = 1 To dropIndex: guide.Add history(i): Next i
    Dim parts As Long, coarse As Collection, fine As Collection, coarseTrace As CCoupledLoadTrace, fineTrace As CCoupledLoadTrace
    Dim rough As TBranchPoint, peak As TBranchPoint, tail As TBranchPoint, sample As Double, accuracy As Double, reason As String
    Dim oldLimitTrace As CCoupledLoadTrace, oldSpatial As Boolean
    Set oldLimitTrace = mLimitTrace: oldSpatial = mSpatialPeakAttempted
    Set guideTrace = sourceTrace.CopyPrefix(dropIndex)
    If risingShoulder Then
        If Not mSolver.ReplayAcceptedFields(common, anchor) Then GoTo Restore
        If Not TraceStoredDrop(guide, guideTrace, common, commonTrace, 8, peak, tail, sample, fine, fineTrace, level) Then GoTo Restore
        If fine.Count <= anchor Then GoTo Restore
        Set common = fine: Set commonTrace = fineTrace
        Set guide = New Collection: Set guideTrace = commonTrace.CopyPrefix(common.Count)
        Dim field As Variant
        For Each field In common: guide.Add field: Next field
        For i = anchor + 1 To dropIndex
            sourceTrace.ReadPoint i, fraction, factor: guide.Add history(i): guideTrace.Add fraction, factor
        Next i
        anchor = common.Count
        mPeakVerificationDetails = mPeakVerificationDetails & " | Уточнено восходящее плечо; состояний общего префикса " & CStr(anchor)
    End If
    Dim peakOutsideBracket As Boolean, originalDecline As Boolean: originalDecline = mUnverifiedDecline
    For parts = 1 To 3
        If Not mSolver.ReplayAcceptedFields(common, anchor) Then GoTo Restore
        If Not TraceStoredDrop(guide, guideTrace, common, commonTrace, CLng(2 ^ parts), peak, tail, sample, fine, fineTrace, 0#, coarse, coarseTrace) Then GoTo Restore
        If coarse Is Nothing And Not risingShoulder Then
            ' Исходные поля служат для выбора участка. Предел подтверждают только два независимо решённых разбиения.
            Call SameSpatialPeakNeighborhood(common, commonTrace, guide, guideTrace, index, fine, fineTrace, peak.historyIndex, reason, peakOutsideBracket)
            If peakOutsideBracket Then
                mPeakVerificationDetails = mPeakVerificationDetails & " | Положение исходной вершины изменилось при первом уточнении."
                GoTo Restore
            End If
        End If
        If Not coarse Is Nothing Then
            If SameSpatialPeakNeighborhood(common, commonTrace, coarse, coarseTrace, rough.historyIndex, fine, fineTrace, peak.historyIndex, reason, peakOutsideBracket) Then
                accuracy = GeomMax(sample + peak.uncertainty, Abs(rough.Lambda - peak.Lambda) + rough.uncertainty + peak.uncertainty)
                accuracy = GeomMax(accuracy, mBestLambda - peak.Lambda)
                If mSearchAccuracy.HasVerifiedPeakDrop(peak.Lambda, accuracy, peak.uncertainty, tail.Lambda, tail.uncertainty) Then
                    mUnverifiedDecline = False: mSpatialPeakAttempted = True
                    Set mLimitTrace = fineTrace
                    RetainVerifiedPeak anchor, peak, accuracy, fine, mDesignHistoryIndex
                    If TryCompleteFirstPeak(fine, tail, fineTrace) Then
                        mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; проверен сохранённый спад на двух разбиениях, частей " & CStr(2 ^ parts)
                        TryStoredDrop = True: Exit Function
                    End If
                    Set mVerifiedPeakFields = Nothing: Set mVerifiedPeakTrace = Nothing: mVerifiedPeakAccuracy = 0#
                    mUnverifiedDecline = originalDecline: mSpatialPeakAttempted = oldSpatial: Set mLimitTrace = oldLimitTrace
                    GoTo Restore
                End If
            End If
            mPeakVerificationDetails = mPeakVerificationDetails & " | Сравнение сохранённых плеч: " & reason
            If peakOutsideBracket Then GoTo Restore
        End If
        Set coarse = fine: Set coarseTrace = fineTrace: rough = peak
    Next parts
Restore:
    mSolver.DiscardStep
    If Not mSolver.ReplayAcceptedFields(acceptedHistory, acceptedHistory.Count) Then Err.Raise 5, "TryStoredDrop", "Не восстановлена исходная ветвь после проверки спада."
End Function

' Делит опубликованные решателем приращения в тензорной метрике. Каждый узел вновь решает все уравнения.
Private Function TraceStoredDrop(ByVal guide As Collection, ByVal guideTrace As CCoupledLoadTrace, ByVal common As Collection, ByVal commonTrace As CCoupledLoadTrace, _
        ByVal parts As Long, ByRef peak As TBranchPoint, ByRef tail As TBranchPoint, ByRef sample As Double, _
        ByRef fields As Collection, ByRef trace As CCoupledLoadTrace, Optional ByVal approachLevel As Double = 0#, Optional ByVal previousMesh As Collection, Optional ByVal previousTrace As CCoupledLoadTrace) As Boolean
    Dim item As Variant: Set fields = New Collection
    For Each item In common: fields.Add item: Next item
    Set trace = commonTrace.CopyPrefix(common.Count)
    Dim i As Long, k As Long, degree As Long, width As Long, fraction As Double, factor As Double
    Dim a() As Double, b() As Double, movement() As Double, row() As Double, last() As Double, seed() As Double, warm As Variant
    Dim leftFactor As Double, rightFactor As Double, actual() As Double, field() As Double, lastFactor As Double
    Dim endCoordinate As Double, spacing As Double, target As Double, original As Double, advance As Double, estimate As Double
    Dim usePeak As TBranchPoint, point As TBranchPoint, uncertainties() As Double, adjacentLeft As Double, adjacentRight As Double
    last = common(common.Count): width = UBound(last): ReDim movement(1 To width)
    ReDim uncertainties(1 To common.Count + parts * (guide.Count - common.Count))
    trace.ReadPoint common.Count, fraction, lastFactor
    usePeak.Lambda = lastFactor: usePeak.historyIndex = common.Count
    For i = common.Count + 1 To guide.Count
        If mSolver.WallTimeExpired Then Exit Function
        a = guide(i - 1): b = guide(i)
        For degree = 1 To width: movement(degree) = b(degree) - a(degree): Next degree
        If Not mSolver.SelectSpatialDirectionControl(a, b, movement, row, endCoordinate, spacing) Then Exit Function
        guideTrace.ReadPoint i - 1, fraction, leftFactor: guideTrace.ReadPoint i, fraction, rightFactor
        For k = 1 To parts
            target = endCoordinate - (1# - k / parts) * spacing
            original = 0#
            For degree = 1 To width: original = original + row(degree) * last(degree): Next degree
            advance = target - original
            If advance <= 0# Then Exit Function
            seed = last
            For degree = 1 To width: seed(degree) = last(degree) + movement(degree) * advance / spacing: Next degree
            warm = seed: estimate = leftFactor + (rightFactor - leftFactor) * k / parts
            Dim solved As Boolean
            If mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit Function
            mProbeCount = mProbeCount + 1: mShoulderProbes = mShoulderProbes + 1
            solved = mSolver.TryDeformationStep(mOffset, mDirection, row, target, estimate, factor, _
                GeomMin(mAbsTol, 0.0000000001), GeomMin(mRelTol, 0.0000000001), mMaxIterations, initialField:=warm)
            If Not solved And Not mSolver.WallTimeExpired And mProbeCount < mProbeBudget Then
                mSolver.DiscardStep: warm = last
                mProbeCount = mProbeCount + 1: mShoulderProbes = mShoulderProbes + 1
                solved = mSolver.TryDeformationStep(mOffset, mDirection, row, target, lastFactor, factor, _
                    GeomMin(mAbsTol, 0.0000000001), GeomMin(mRelTol, 0.0000000001), mMaxIterations, initialField:=warm)
            End If
            ' Резервный прогноз с более грубого разбиения проецируется на текущую плоскость управления.
            If Not solved And Not previousMesh Is Nothing Then
                Dim lower As Long, upper As Long, phase As Double
                Dim xLow() As Double, xHigh() As Double, lowLoad As Double, highLoad As Double
                Dim planeError As Double
                phase = (k Mod 2) / 2#
                lower = common.Count + ((i - common.Count - 1) * parts + k) \ 2
                upper = lower: If phase > 0# Then upper = upper + 1
                If lower >= common.Count And upper <= previousMesh.Count And Not mSolver.WallTimeExpired And mProbeCount < mProbeBudget Then
                    mSolver.DiscardStep
                    xLow = previousMesh(lower): xHigh = previousMesh(upper): planeError = target
                    previousTrace.ReadPoint lower, fraction, lowLoad: previousTrace.ReadPoint upper, fraction, highLoad
                    For degree = 1 To width
                        seed(degree) = (1# - phase) * xLow(degree) + phase * xHigh(degree)
                        planeError = planeError - row(degree) * seed(degree)
                    Next degree
                    For degree = 1 To width: seed(degree) = seed(degree) + planeError * movement(degree) / spacing: Next degree
                    warm = seed: estimate = (1# - phase) * lowLoad + phase * highLoad
                    mProbeCount = mProbeCount + 1: mShoulderProbes = mShoulderProbes + 1
                    solved = mSolver.TryDeformationStep(mOffset, mDirection, row, target, estimate, factor, _
                        GeomMin(mAbsTol, 0.0000000001), GeomMin(mRelTol, 0.0000000001), 3 * mMaxIterations, consistentControl:=True, initialField:=warm, allowHybridRecovery:=True, _
                        conditionHybridRecovery:=True, assembledPowell:=True)
                End If
            End If
            If Not solved Or factor <= 0# Or factor > mMaximumLambda Then Exit Function
            If Not mSolver.SpatialPeakStrictState(mOffset, mDirection, factor, row, target) Then Exit Function
            If Not mSolver.TrialLambdaUncertainty(0.000001, 0#, point.uncertainty) Then Exit Function
            mSolver.copyTrial field, actual
            Dim achieved As Double: achieved = 0#
            For degree = 1 To width: achieved = achieved + row(degree) * (field(degree) - last(degree)): Next degree
            If achieved <= 0# Or Abs(achieved - advance) > 0.001 * spacing / parts Then Exit Function
            If approachLevel > 0# Then
                If factor + point.uncertainty < lastFactor Then Exit Function
                If factor >= approachLevel Then mSolver.DiscardStep: TraceStoredDrop = True: Exit Function
            End If
            mSolver.AcceptStep: fields.Add field: trace.Add 1#, factor
            point.Lambda = factor: point.historyIndex = fields.Count: uncertainties(fields.Count) = point.uncertainty
            If factor > usePeak.Lambda Then usePeak = point
            lastFactor = factor: last = field
            If mSearchAccuracy.HasRequiredPeakDrop(usePeak.Lambda, usePeak.uncertainty, factor, point.uncertainty) Then
                If usePeak.historyIndex <= common.Count Or usePeak.historyIndex >= fields.Count Then Exit Function
                trace.ReadPoint usePeak.historyIndex - 1, fraction, adjacentLeft
                trace.ReadPoint usePeak.historyIndex + 1, fraction, adjacentRight
                If usePeak.Lambda - usePeak.uncertainty <= adjacentLeft + uncertainties(usePeak.historyIndex - 1) Or _
                        usePeak.Lambda - usePeak.uncertainty <= adjacentRight + uncertainties(usePeak.historyIndex + 1) Then Exit Function
                sample = GeomMax(usePeak.Lambda - adjacentLeft + uncertainties(usePeak.historyIndex - 1), _
                                 usePeak.Lambda - adjacentRight + uncertainties(usePeak.historyIndex + 1))
                peak = usePeak: tail = point: TraceStoredDrop = True: Exit Function
            End If
        Next k
    Next i
End Function

' Проверяет спад после первого пика по средней деформации растянутого бетона ASD.
Private Function TryMeanTensionPeak(ByVal history As Collection, ByRef current As TBranchPoint) As Boolean
    If Not mSearchAccuracy.StopAfterFirstPeak Or mSolver.WallTimeExpired Then Exit Function
    If UsesPlasticSteelControl() Then Exit Function ' После перехода управление и проверка спадов сохраняются в общей ветви.
    If mTrace Is Nothing Then Exit Function
    If Not mCrackPrefix Is Nothing Then
        If TryDeferredCrackPeak(history, current) Then TryMeanTensionPeak = True: Exit Function
    End If
    If mUnverifiedDecline Then Exit Function
    If Not mVerifiedPeakFields Is Nothing Then
        If current.Lambda <= mVerifiedPeak.Lambda + mVerifiedPeakAccuracy + current.uncertainty Then Exit Function
    End If
    Dim equation As CCoupledASDMeanTension: Set equation = mSolver.MeanTensionEquation
    If equation Is Nothing Or current.historyIndex <> history.Count Then Exit Function
    If history.Count < 4 Or mDesignHistoryIndex = 0 Or mDesignHistoryIndex > history.Count - 2 Then Exit Function
    Dim field() As Double, previous() As Double, fraction As Double, factor As Double, i As Long
    field = history(history.Count)
    If history.Count = mTensionLastIndex Then Exit Function
    If history.Count <> mTensionLastIndex + 1 Then
        mTensionSeen = 0
    ElseIf mTensionSeen > 0 Then
        previous = history(history.Count - 1)
        For i = 1 To UBound(previous)
            If previous(i) <> mTensionLastField(i) Then mTensionSeen = 0: Exit For
        Next i
    End If
    mTensionLastIndex = history.Count: mTensionLastField = field
    mTrace.ReadPoint history.Count, fraction, factor
    If fraction <> 1# Then mTensionSeen = 0: Exit Function
    Dim highest As Double, previousHighest As Double: previousHighest = mTensionHighest(4)
    For i = 1 To 3
        mTensionValues(i) = mTensionValues(i + 1): mTensionLoads(i) = mTensionLoads(i + 1)
        mTensionHighest(i) = mTensionHighest(i + 1): mTensionPoint(i) = mTensionPoint(i + 1)
    Next i
    mTensionValues(4) = equation.AcceptedMean(highest, mTensionPoint(4))
    mTensionLoads(4) = factor: mTensionHighest(4) = highest
    mTensionSeen = mTensionSeen + 1
    If mTensionSeen < 4 Or highest <= equation.CrackingCoordinate Then Exit Function
    Dim previousIncrement As Double: previousIncrement = mTensionValues(3) - mTensionValues(2)
    If previousIncrement <= 0# Or mTensionValues(2) <= mTensionValues(1) Then Exit Function
    Dim currentIncrement As Double: currentIncrement = mTensionValues(4) - mTensionValues(3)
    ' Первый крупный шаг через вершину диаграммы требует уточнения от последнего докритического равновесия.
    Dim crackingStep As Boolean
    If mTensionLoads(2) <= 0# Or mTensionLoads(3) <= mTensionLoads(2) Then Exit Function
    If previousHighest <= equation.CrackingCoordinate And currentIncrement > previousIncrement And _
            mTensionLoads(4) > mTensionLoads(3) Then
        Dim loadRatio As Double
        loadRatio = (mTensionLoads(4) - mTensionLoads(3)) / (mTensionLoads(3) - mTensionLoads(2))
        ' На одной материальной точке выход за вершину может превысить весь предыдущий шаг.
        Dim overrun As Boolean, priorRise As Double
        If mTensionPoint(4) = mTensionPoint(3) And mTensionPoint(3) = mTensionPoint(2) Then
            priorRise = previousHighest - mTensionHighest(2)
            If priorRise > 0# Then overrun = (highest - equation.CrackingCoordinate > _
                    GeomMax(priorRise, equation.CrackingCoordinate - previousHighest))
        End If
        crackingStep = IsCrackTransitionUnderresolved(history, field, loadRatio, overrun)
    End If
    If Not crackingStep And currentIncrement > previousIncrement / 2# Then Exit Function
    If HasEarlierDrop(mTrace, history.Count - 2) Then Exit Function
    If mTensionLoads(4) > mTensionLoads(3) And UsesPlasticSteelControl() And _
            mTensionValues(4) <= equation.CrackingCoordinate Then
        Dim fieldOne() As Double, fieldTwo() As Double, priorSteel As Double, lastSteel As Double
        fieldOne = history(history.Count - 2): fieldTwo = history(history.Count - 1)
        For i = 1 To UBound(field)
            priorSteel = priorSteel + mProjection(i) * (fieldTwo(i) - fieldOne(i))
            lastSteel = lastSteel + mProjection(i) * (field(i) - fieldTwo(i))
        Next i
        If Sgn(priorSteel) * Sgn(lastSteel) > 0 Then Exit Function
    End If
    If crackingStep And overrun Then
        ' Одиночная трещина запоминает свой докритический префикс. Обычная ветвь продолжает нагружение.
        Set mCrackPrefix = New Collection
        For i = 1 To history.Count - 1: mCrackPrefix.Add history.Item(i): Next i
        Set mCrackPrefixTrace = mTrace.CopyPrefix(mCrackPrefix.Count)
        mCrackNominal = GeomMin(previousIncrement / 2#, currentIncrement / 4#)
        Exit Function
    End If
    ' В полном поиске рост принятой нагрузки не требует уточнения ранней вершины по одному признаку трещинообразования.
    ' При наблюдаемом спаде VerifyPeak проверяет пик по фактическим полям. Быстрый режим сохраняет раннюю проверку.
    ' При росте нагрузки сохраняется проверка первого крупного шага через вершину диаграммы.
    If mSearchAccuracy.MaterialDirectedHandoff And mTensionLoads(4) >= mTensionLoads(3) Then Exit Function
    If mTensionTried Then
        If mTensionDistributedTried Or mTensionValues(4) <= equation.CrackingCoordinate Then Exit Function
        mTensionDistributedTried = True
    Else
        mTensionTried = True: mTensionDistributedTried = (mTensionValues(4) > equation.CrackingCoordinate)
    End If
    If crackingStep Then
        mPeakVerificationDetails = mPeakVerificationDetails & " | Уточнение первого шага через вершину растяжения"
        TryMeanTensionPeak = VerifyMeanTensionPeak(equation, history, history.Count - 1, _
            GeomMin(previousIncrement / 2#, currentIncrement / 4#), selectShoulder:=False, localCracking:=overrun)
    Else
        TryMeanTensionPeak = VerifyMeanTensionPeak(equation, history, history.Count - 2, previousIncrement / 4#)
    End If
End Function

' Проверяет ошибку секущего прогноза при первом переходе через вершину диаграммы растяжения.
' Возвращается к известной истории трещинообразования при потере разрешения нагрузки после малого спада.
Private Function TryDeferredCrackPeak(ByVal history As Collection, ByRef current As TBranchPoint, Optional ByVal beforeSpatial As Boolean = False) As Boolean
    Dim last As Long, first As Long, fraction As Double, factor As Double, resolution As Double
    last = history.Count: first = mCrackPrefix.Count
    If last < first + 3 Or current.historyIndex <> last Or Not mVerifiedPeakFields Is Nothing Then Exit Function
    If Not beforeSpatial Then
        resolution = LoadResolution(current.Lambda)
        Dim i As Long, lower As Double, upper As Double
        lower = current.Lambda: upper = current.Lambda
        For i = last - 2 To last - 1
            mTrace.ReadPoint i, fraction, factor
            If fraction <> 1# Then Exit Function
            lower = GeomMin(lower, factor): upper = GeomMax(upper, factor)
        Next i
        If upper - lower > resolution Then Exit Function
        Dim maximum As Double, dipped As Boolean, recovered As Boolean
        For i = first To last
            mTrace.ReadPoint i, fraction, factor
            If fraction <> 1# Then Exit Function
            If maximum > 0# Then
                If mSearchAccuracy.HasRequiredPeakDrop(maximum, 0#, factor, 0#) Then Exit Function
            End If
            If factor < maximum - LoadResolution(maximum) Then
                dipped = True
            ElseIf dipped Then
                recovered = True
            End If
            maximum = GeomMax(factor, maximum)
        Next i
        If Not recovered Or current.Lambda < maximum - resolution Then Exit Function
    End If
    Dim matched As Boolean: matched = SamePeakPrefix(mCrackPrefix, mCrackPrefixTrace, history, mTrace)
    Set mCrackPrefix = Nothing: Set mCrackPrefixTrace = Nothing
    If Not matched Then Exit Function
    Dim equation As CCoupledASDMeanTension: Set equation = mSolver.MeanTensionEquation
    Dim oldDecline As Boolean: oldDecline = mUnverifiedDecline
    ' На двух новых разбиениях собственный спад и равновесие проверяются от общего префикса.
    mUnverifiedDecline = False
    If beforeSpatial Then
        mPeakVerificationDetails = mPeakVerificationDetails & " | Уточнение первого трещинообразования перед пространственной проверкой пика, узел " & CStr(last)
    Else
        mPeakVerificationDetails = mPeakVerificationDetails & " | Возврат к первому трещинообразованию после восстановления нагрузки, узел " & CStr(last)
    End If
    ' Предварительное уточнение двух скалярных разбиений оставляет половину доступных проб для двух пространственных разбиений.
    Dim totalProbes As Long: totalProbes = mProbeBudget
    On Error GoTo RestoreBudget
    If beforeSpatial And mSearchAccuracy.StopAfterFirstPeak And mProbeCount < totalProbes Then
        mProbeBudget = mProbeCount + (totalProbes - mProbeCount) \ 2
        mPeakVerificationDetails = mPeakVerificationDetails & " | Резерв пространственной проверки, проб: " & CStr(totalProbes - mProbeBudget)
    End If
    TryDeferredCrackPeak = VerifyDeferredCrackWithinBudget(equation, history, first, mCrackNominal)
    mProbeBudget = totalProbes
    If Not TryDeferredCrackPeak Then mUnverifiedDecline = oldDecline
    Exit Function
RestoreBudget:
    Dim fault As Long, origin As String, description As String
    fault = Err.Number: origin = Err.Source: description = Err.Description
    mProbeBudget = totalProbes: mUnverifiedDecline = oldDecline
    Err.Raise fault, origin, description
End Function

' Раннее уточнение по скалярной мере допустимо, пока продольная проекция шага не меньше поперечной.
Private Function IsCrackTransitionUnderresolved(ByVal history As Collection, ByRef field() As Double, _
        ByVal loadRatio As Double, ByRef localOverrun As Boolean) As Boolean
    Dim left() As Double, anchor() As Double, prediction() As Double, i As Long
    left = history(history.Count - 2): anchor = history(history.Count - 1): prediction = anchor
    For i = 1 To mSolver.PhysicalDegreeCount
        prediction(i) = anchor(i) + loadRatio * (anchor(i) - left(i))
    Next i
    Dim previousLength As Double: previousLength = mSolver.SpatialFieldDistance(left, anchor)
    If previousLength <= 0# Then Exit Function
    ' Различаем ошибку прогноза всего поля и скачок в отдельной трескающейся точке.
    ' Во втором случае две сетки уточняются от общего восходящего состояния.
    If mSolver.SpatialFieldDistance(field, prediction) > previousLength Then
        localOverrun = False
    ElseIf Not localOverrun Then
        Exit Function
    End If
    Dim currentLength As Double: currentLength = mSolver.SpatialFieldDistance(anchor, field)
    Dim combinedLength As Double: combinedLength = mSolver.SpatialFieldDistance(left, field)
    Dim alignment As Double ' Скалярное произведение двух шагов в тензорной метрике через нормы.
    alignment = 0.5 * (combinedLength ^ 2 - previousLength ^ 2 - currentLength ^ 2)
    IsCrackTransitionUnderresolved = (alignment >= Sqr(0.5) * previousLength * currentLength)
End Function

' Исключает выдачу более позднего пика при уже достигнутом требуемом спаде на принятом префиксе.
Private Function HasEarlierDrop(ByVal trace As CCoupledLoadTrace, ByVal last As Long) As Boolean
    Dim i As Long, fraction As Double, factor As Double, maximum As Double
    For i = 1 To last
        trace.ReadPoint i, fraction, factor
        If fraction = 1# Then
            maximum = GeomMax(maximum, factor)
            If maximum > 0# Then
                If mSearchAccuracy.HasRequiredPeakDrop(maximum, 0#, factor, 0#) Then HasEarlierDrop = True: Exit Function
            End If
        End If
    Next i
End Function

' Проходит спад на двух разбиениях с общим предшествующим участком и сверяет поля в тензорной метрике сечения.
Private Function VerifyMeanTensionPeak(ByVal equation As CCoupledASDMeanTension, ByVal history As Collection, _
        ByVal anchor As Long, ByVal nominal As Double, Optional ByVal selectShoulder As Boolean = True, _
        Optional ByVal localCracking As Boolean = False, _
        Optional ByVal restoreBudget As CCoupledWallBudget = Nothing) As Boolean
    Dim first As CCoupledASDPeakPass, second As CCoupledASDPeakPass, guide As CCoupledASDPeakGuide
    Dim coarse As Collection, common As Collection, fine As Collection
    Dim coarseTrace As CCoupledLoadTrace, commonTrace As CCoupledLoadTrace, fineTrace As CCoupledLoadTrace
    Dim i As Long, oldBest As Double, prefixPeak As Double, initialPrefixPeak As Double, reason As String
    Dim originalTrace As CCoupledLoadTrace, originalSpatial As Boolean
    Set originalTrace = mLimitTrace: originalSpatial = mSpatialPeakAttempted: oldBest = mBestLambda
    Dim absoluteTolerance As Double, relativeTolerance As Double, roughLower As Double
    Dim selecting As Boolean, fineShoulder As Boolean, startProbes As Long
    Dim displacedPeak As Boolean
    Dim anchorFields As Collection, anchorTrace As CCoupledLoadTrace, refinedAnchor As Long
    Dim isEventPair As Boolean
    Dim triedFinePrefix As Boolean, triedRecoveredShoulder As Boolean, triedShiftedPeak As Boolean
    Dim fineGuide As CCoupledASDPeakGuide, inheritedGuide As CCoupledASDPeakGuide
    Dim inputGuide As CCoupledASDPeakGuide, outputGuide As CCoupledASDPeakGuide, earlierGuide As CCoupledASDPeakGuide
    Set anchorFields = history: Set anchorTrace = mTrace
    Dim mainCommon As Collection, mainCommonTrace As CCoupledLoadTrace, mainPrefixPeak As Double, anchorChanged As Boolean
    absoluteTolerance = mAbsTol * 0.1: relativeTolerance = mRelTol * 0.1
    selecting = selectShoulder: startProbes = mProbeCount: initialPrefixPeak = PrefixMaximumLambda(anchor)
    Dim passFollowed As Boolean, shareRisingIncrement As Boolean
StartMeshes:
    Set first = New CCoupledASDPeakPass: Set second = New CCoupledASDPeakPass: Set guide = New CCoupledASDPeakGuide
    Set fineGuide = Nothing: Set inputGuide = guide: Set outputGuide = Nothing
    If Not selectShoulder Then Set fineGuide = New CCoupledASDPeakGuide
    If Not inheritedGuide Is Nothing Then
        Set inputGuide = inheritedGuide: Set outputGuide = guide
    End If
    Set coarse = New Collection: Set common = New Collection: Set fine = New Collection
    Set commonTrace = anchorTrace.CopyPrefix(anchor): Set coarseTrace = commonTrace.CopyPrefix(anchor)
    For i = 1 To anchor: common.Add anchorFields(i): coarse.Add anchorFields(i): Next i
    prefixPeak = initialPrefixPeak
    mPeakVerificationDetails = mPeakVerificationDetails & " | Средняя координата ASD, начало " & CStr(anchor)
    TrackAdmissiblePath coarse, coarseTrace
    Dim timingUpper As Double, recoveredLower As Double
    Dim provisionalUpper As Double
    If mSearchAccuracy.MaterialDirectedHandoff And oldBest > 0# Then _
        provisionalUpper = oldBest + mSearchAccuracy.PeakTolerance(oldBest)
    timingUpper = 0#
    If triedRecoveredShoulder And Not triedShiftedPeak Then timingUpper = oldBest
    Dim resumedScalar As Boolean: resumedScalar = False
ResumeScalar:
    passFollowed = first.Follow(mSolver, equation, mOffset, mDirection, coarse, coarseTrace, nominal, prefixPeak, mMaximumLambda, _
            mSearchAccuracy, absoluteTolerance, relativeTolerance, mMaxIterations, mProbeCount, mProbeBudget, inputGuide, _
            Not (inheritedGuide Is Nothing), recorded:=outputGuide, shoulderOnly:=selecting, higherPeakUpper:=timingUpper, recoveredPeakLower:=recoveredLower, _
            absoluteGuide:=Not (inheritedGuide Is Nothing), growTail:=(triedFinePrefix And Not selectShoulder), checkOvershoot:=Not selectShoulder, _
            pauseAfterRecovery:=Not resumedScalar, provisionalPeakUpper:=provisionalUpper)
    If first.ProvisionalPeakOutgrown Then
        mProvisionalPeakOutgrown = True
        StopSearch "В уточнении приняты два растущих равновесия выше оценки раннего максимума " & CStr(provisionalUpper) & "."
        VerifyMeanTensionPeak = True
        Exit Function
    End If
    If first.PausedForSpatialContinuation Then
        Dim witnessFields As Collection, witnessTrace As CCoupledLoadTrace
        Set witnessFields = New Collection: Set witnessTrace = coarseTrace.CopyPrefix(coarse.Count)
        For i = 1 To coarse.Count: witnessFields.Add coarse(i): Next i
        TrackAdmissiblePath witnessFields, witnessTrace
        mPeakVerificationDetails = mPeakVerificationDetails & " | Пространственная проверка от поля " & CStr(coarse.Count)
        first.FollowSpatialTail mSolver, mOffset, mDirection, witnessFields, witnessTrace, mMaximumLambda, _
            mProbeCount, mProbeBudget, mAbsTol, mRelTol, mMaxIterations, mSearchAccuracy
        mPeakVerificationDetails = mPeakVerificationDetails & "; пробная ветвь " & CStr(witnessFields.Count) & " полей"
        If VerifyPeakFromSpatialTail(witnessFields, witnessTrace) Then VerifyMeanTensionPeak = True: Exit Function
        If first.SpatialWitnessOutgrown Then
            If Not mTurnSource Is Nothing And mRecoveryEntryIndex = 0 Then
                Dim previousRecoveryStage As Long: previousRecoveryStage = mRecoveryStages
                If CanReturnFastMaterialPeak(witnessTrace) Then
                    If FollowRecoveredGrowth(witnessFields, witnessTrace) Then VerifyMeanTensionPeak = True: Exit Function
                    mRecoveryEntryIndex = 0: mRecoveryStages = previousRecoveryStage
                End If
            End If
            reason = "возобновление роста вне области раннего максимума"
            GoTo Restore
        End If
        If mSolver.WallTimeExpired Then reason = "пространственное уточнение": GoTo Restore
        mSolver.DiscardStep
        If passFollowed Then
            If Not mSolver.ReplayAcceptedFields(coarse, coarse.Count) Then reason = "восстановление скалярного плеча": GoTo Restore
        Else
            resumedScalar = True
            GoTo ResumeScalar
        End If
    End If
    If Not passFollowed Then reason = "первое разбиение": GoTo Restore
    If earlierGuide Is Nothing And inheritedGuide Is Nothing Then Set earlierGuide = guide
    ' Повторное локальное уточнение отсчитывается от уже выбранной общей истории.
    If selectShoulder Or Not triedFinePrefix Then Call guide.RefineFromRisingShoulder(nominal, common, commonTrace, prefixPeak)
    If shareRisingIncrement Then
        shareRisingIncrement = False
        Dim sharedIndex As Long, sharedFraction As Double, sharedFactor As Double
        sharedIndex = common.Count + 1
        If first.PeakIndex >= sharedIndex + 2 Then
            coarseTrace.ReadPoint sharedIndex, sharedFraction, sharedFactor
            If sharedFraction = 1# And sharedFactor > prefixPeak And sharedFactor < first.PeakFactor Then
                common.Add coarse(sharedIndex): commonTrace.Add 1#, sharedFactor: prefixPeak = sharedFactor
                mPeakVerificationDetails = mPeakVerificationDetails & "; общий восходящий полушаг " & CStr(sharedIndex)
            End If
        End If
    End If
    Set fineTrace = commonTrace.CopyPrefix(common.Count)
    For i = 1 To common.Count: fine.Add common(i): Next i
    roughLower = first.PeakFactor - first.PeakUncertainty
    TrackAdmissiblePath fine, fineTrace
    If selecting Then
        fineShoulder = second.Follow(mSolver, equation, mOffset, mDirection, fine, fineTrace, nominal / 2#, prefixPeak, mMaximumLambda, _
            mSearchAccuracy, absoluteTolerance, relativeTolerance, mMaxIterations, mProbeCount, mProbeBudget, guide, True, roughLower, _
            recorded:=fineGuide, shoulderOnly:=True)
        If fineShoulder Then
            If Not CompareMeanTensionPeakNeighborhood(common, commonTrace, coarse, coarseTrace, first, fine, fineTrace, second, reason, displacedPeak) Then
                If displacedPeak And (reason = "field corridor" Or reason = "orientation") Then
                    mPeakVerificationDetails = mPeakVerificationDetails & "; смена разбиения после " & CStr(mProbeCount - startProbes) & " проб"
                    selecting = False: nominal = nominal * 0.8
                    mProbeCount = startProbes ' Другое разбиение имеет свой бюджет проб. Общий срок поиска продолжает действовать.
                    GoTo StartMeshes
                End If
            End If
        End If
        If Not first.Follow(mSolver, equation, mOffset, mDirection, coarse, coarseTrace, nominal, initialPrefixPeak, mMaximumLambda, _
                mSearchAccuracy, absoluteTolerance, relativeTolerance, mMaxIterations, mProbeCount, mProbeBudget, guide, False) Then
            reason = "продолжение первого разбиения": GoTo Restore
        End If
        Set mainCommon = New Collection: Set mainCommonTrace = mTrace.CopyPrefix(anchor)
        For i = 1 To anchor: mainCommon.Add history(i): Next i
        mainPrefixPeak = initialPrefixPeak
        Call guide.RefineFromRisingShoulder(nominal, mainCommon, mainCommonTrace, mainPrefixPeak)
        anchorChanged = (mainCommon.Count <> common.Count)
        If anchorChanged Then
            mPeakVerificationDetails = mPeakVerificationDetails & "; общий префикс " & CStr(common.Count) & " и " & CStr(mainCommon.Count)
            Set common = mainCommon: Set commonTrace = mainCommonTrace: prefixPeak = mainPrefixPeak
        End If
        If anchorChanged Or Not second.CanResume Then
            Set second = New CCoupledASDPeakPass: Set fine = New Collection
            If Not selectShoulder Then Set fineGuide = New CCoupledASDPeakGuide
            Set fineTrace = commonTrace.CopyPrefix(common.Count)
            For i = 1 To common.Count: fine.Add common(i): Next i
            TrackAdmissiblePath fine, fineTrace
        End If
        roughLower = first.PeakFactor - first.PeakUncertainty
    End If
FollowFine:
    Dim inputFineGuide As CCoupledASDPeakGuide: Set inputFineGuide = guide
    If Not inheritedGuide Is Nothing Then Set inputFineGuide = inheritedGuide
    Dim earlyUpper As Double
    earlyUpper = 0#
    If Not triedRecoveredShoulder And Not selectShoulder Then earlyUpper = first.PeakFactor + first.PeakUncertainty
    earlyUpper = GeomMax(earlyUpper, timingUpper)
    Dim shoulderLower As Double: shoulderLower = recoveredLower
    If localCracking And Not triedFinePrefix Then shoulderLower = GeomMax(shoulderLower, roughLower)
    passFollowed = second.Follow(mSolver, equation, mOffset, mDirection, fine, fineTrace, nominal / 2#, prefixPeak, mMaximumLambda, _
            mSearchAccuracy, absoluteTolerance, relativeTolerance, mMaxIterations, mProbeCount, mProbeBudget, inputFineGuide, True, roughLower, _
            recorded:=fineGuide, absoluteGuide:=Not (inheritedGuide Is Nothing), growTail:=(triedFinePrefix And Not selectShoulder), higherPeakUpper:=earlyUpper, recoveredPeakLower:=shoulderLower, checkOvershoot:=Not selectShoulder)
    If Not passFollowed Then
        reason = "уточнённое разбиение": GoTo Restore
    End If
    If first.CanResume Or second.CanResume Then
        If CompareMeanTensionPeakNeighborhood(common, commonTrace, coarse, coarseTrace, first, fine, fineTrace, second, reason, displacedPeak) Then
            If first.CanResume Then
                If Not first.Follow(mSolver, equation, mOffset, mDirection, coarse, coarseTrace, nominal, prefixPeak, mMaximumLambda, _
                        mSearchAccuracy, absoluteTolerance, relativeTolerance, mMaxIterations, mProbeCount, mProbeBudget, inputGuide, _
                        True, recorded:=outputGuide, absoluteGuide:=True, growTail:=True, checkOvershoot:=True, earlierGuide:=earlierGuide, _
                        useMatchedSpacing:=(localCracking And triedRecoveredShoulder)) Then
                    reason = "возобновление крупного разбиения": GoTo Restore
                End If
                roughLower = first.PeakFactor - first.PeakUncertainty
            End If
            If second.CanResume Then
                ' Обе вершины сверены. Продлённое крупное разбиение задаёт прогноз на спаде,
                ' а уточнённая ветвь уравновешивает свои поля и сохраняет собственную историю бетона.
                If localCracking And triedRecoveredShoulder And Not (outputGuide Is Nothing) Then Set inputFineGuide = outputGuide
                If Not second.Follow(mSolver, equation, mOffset, mDirection, fine, fineTrace, nominal / 2#, prefixPeak, mMaximumLambda, _
                        mSearchAccuracy, absoluteTolerance, relativeTolerance, mMaxIterations, mProbeCount, mProbeBudget, inputFineGuide, _
                        True, roughLower, recorded:=fineGuide, absoluteGuide:=Not (inheritedGuide Is Nothing), _
                        growTail:=Not selectShoulder, checkOvershoot:=Not selectShoulder, earlierGuide:=earlierGuide, _
                        useMatchedSpacing:=(localCracking And triedRecoveredShoulder)) Then
                    reason = "возобновление спада": GoTo Restore
                End If
            End If
        End If
    End If
    If HasEarlierDrop(coarseTrace, first.PeakIndex) Or HasEarlierDrop(fineTrace, second.PeakIndex) Then reason = "предшествующий спад": GoTo Restore
    If Not CompareMeanTensionPeakNeighborhood(common, commonTrace, coarse, coarseTrace, first, fine, fineTrace, second, reason, displacedPeak) Then
        ' При частичном перекрытии интервалов обе ветви уточняются от принятого восходящего плеча.
        If localCracking And Not triedFinePrefix And displacedPeak And Not (fineGuide Is Nothing) Then
            Dim separation As Double, incomingStep As Double
            separation = Abs(first.PeakFactor - second.PeakFactor)
            If separation > GeomMin(first.PeakUncertainty, second.PeakUncertainty) And _
                    separation <= first.PeakUncertainty + second.PeakUncertainty Then
                refinedAnchor = PeakRecoveredShoulder(fineTrace, second, fineGuide, common.Count, initialPrefixPeak, incomingStep)
                If refinedAnchor > 0 Then
                    Set anchorFields = fine: Set anchorTrace = fineTrace: anchor = refinedAnchor
                    Set inheritedGuide = fineGuide: nominal = incomingStep / 2#
                    shareRisingIncrement = True
                    oldBest = GeomMax(oldBest, GeomMax(first.PeakFactor, second.PeakFactor))
                    recoveredLower = second.PeakFactor - second.PeakUncertainty
                    triedFinePrefix = True: triedRecoveredShoulder = True: selecting = False
                    mPeakVerificationDetails = mPeakVerificationDetails & "; уточнение пересекающихся интервалов, узел " & CStr(anchor)
                    GoTo StartMeshes
                End If
            End If
        End If
        If Not triedFinePrefix And (displacedPeak Or reason = "field corridor") And Not mSolver.WallTimeExpired Then
            refinedAnchor = PeakRefinementAnchor(fineTrace, common.Count, first, second, initialPrefixPeak)
            If refinedAnchor > 0 Then
                Set anchorFields = fine: Set anchorTrace = fineTrace: anchor = refinedAnchor
                If Not selectShoulder Then
                    Set inheritedGuide = fineGuide
                    mPeakVerificationDetails = mPeakVerificationDetails & "; прогноз на уточнении по принятым полям"
                End If
                oldBest = GeomMax(oldBest, GeomMax(first.PeakFactor, second.PeakFactor))
                triedFinePrefix = True: selecting = False: nominal = nominal / 8#
                mPeakVerificationDetails = mPeakVerificationDetails & "; уточнение из восходящего состояния " & CStr(anchor)
                If Not selectShoulder And displacedPeak And reason = "peak outside other bracket" Then
                    Set first = second: Set coarse = fine: Set coarseTrace = fineTrace
                    Set common = New Collection: Set fine = New Collection
                    Set commonTrace = anchorTrace.CopyPrefix(anchor): Set fineTrace = commonTrace.CopyPrefix(anchor)
                    For i = 1 To anchor: common.Add anchorFields(i): fine.Add anchorFields(i): Next i
                    prefixPeak = initialPrefixPeak
                    roughLower = first.PeakFactor - first.PeakUncertainty
                    Set second = New CCoupledASDPeakPass: Set fineGuide = New CCoupledASDPeakGuide
                    mPeakVerificationDetails = mPeakVerificationDetails & "; сохранено уже пройденное разбиение"
                    TrackAdmissiblePath fine, fineTrace
                    GoTo FollowFine
                End If
                GoTo StartMeshes
            End If
        End If
        If Not triedRecoveredShoulder And Not selectShoulder And Not mSolver.WallTimeExpired Then
            If displacedPeak Or reason = "field corridor" Or reason = "orientation" Then
                Dim recoveredPass As CCoupledASDPeakPass, recoveredFields As Collection, recoveredTrace As CCoupledLoadTrace
                Dim recoveredGuide As CCoupledASDPeakGuide
                If second.PeakFactor - second.PeakUncertainty > first.PeakFactor + first.PeakUncertainty Then
                    Set recoveredPass = second: Set recoveredFields = fine: Set recoveredTrace = fineTrace: Set recoveredGuide = fineGuide
                ElseIf first.PeakFactor - first.PeakUncertainty > second.PeakFactor + second.PeakUncertainty Then
                    Set recoveredPass = first: Set recoveredFields = coarse: Set recoveredTrace = coarseTrace: Set recoveredGuide = guide
                End If
                If Not recoveredPass Is Nothing And Not recoveredGuide Is Nothing Then
                    Dim recoveredStep As Double
                    refinedAnchor = PeakRecoveredShoulder(recoveredTrace, recoveredPass, recoveredGuide, common.Count, _
                        initialPrefixPeak, recoveredStep)
                    If refinedAnchor > 0 Then
                        Set anchorFields = recoveredFields: Set anchorTrace = recoveredTrace: anchor = refinedAnchor
                        Set inheritedGuide = recoveredGuide
                        oldBest = GeomMax(oldBest, recoveredPass.PeakFactor)
                        nominal = GeomMin(nominal, recoveredStep)
                        recoveredLower = recoveredPass.PeakFactor - recoveredPass.PeakUncertainty
                        triedFinePrefix = True: triedRecoveredShoulder = True: selecting = False
                        mPeakVerificationDetails = mPeakVerificationDetails & "; повтор перед подтверждённым подъёмом, узел " & CStr(anchor)
                        GoTo StartMeshes
                    End If
                End If
            End If
        End If
        If triedRecoveredShoulder And Not triedShiftedPeak And (reason = "peak outside other bracket" Or reason = "orientation" Or _
                reason = "field corridor" Or reason = "peak fields") Then
            mPeakVerificationDetails = mPeakVerificationDetails & "; проверка активации у вершин " & CStr(first.PeakFactor) & " и " & CStr(second.PeakFactor)
            Dim passA As New CCoupledASDActivationPass, passB As New CCoupledASDActivationPass
            Dim firstLower As Double, secondLower As Double, commonLower As Double, pairSolved As Boolean
            firstLower = first.PeakFactor - first.PeakUncertainty: secondLower = second.PeakFactor - second.PeakUncertainty
            commonLower = GeomMin(firstLower, secondLower)
            pairSolved = passA.Follow(mSolver, mOffset, mDirection, coarse, coarseTrace, first.PeakIndex, mSearchAccuracy, _
                absoluteTolerance, relativeTolerance, commonLower, mMaximumLambda, mProbeBudget - mProbeCount)
            mPeakVerificationDetails = mPeakVerificationDetails & "; первый переход " & CStr(passA.MaterialPoint) & " / " & CStr(passA.Station) & ", проб " & CStr(passA.ProbeCount)
            mProbeCount = mProbeCount + passA.ProbeCount
            If pairSolved Then
                pairSolved = passB.Follow(mSolver, mOffset, mDirection, fine, fineTrace, second.PeakIndex, mSearchAccuracy, _
                    absoluteTolerance, relativeTolerance, commonLower, mMaximumLambda, mProbeBudget - mProbeCount, guidePass:=passA)
                mPeakVerificationDetails = mPeakVerificationDetails & "; второй переход " & CStr(passB.MaterialPoint) & " / " & CStr(passB.Station) & ", проб " & CStr(passB.ProbeCount)
                mProbeCount = mProbeCount + passB.ProbeCount
            End If
            If pairSolved And passA.MaterialPoint = passB.MaterialPoint And passA.Station = passB.Station Then
                If Not HasEarlierDrop(passA.trace, passA.peakIndex) And Not HasEarlierDrop(passB.trace, passB.peakIndex) Then
                    Dim matchedEvent As Boolean
                    matchedEvent = SameSpatialPeakNeighborhood(common, commonTrace, passA.fields, passA.trace, passA.peakIndex, _
                        passB.Fields, passB.Trace, passB.PeakIndex, reason, pairedActivation:=True)
                    If matchedEvent Then
                        isEventPair = True
                        Set coarse = passA.fields: Set coarseTrace = passA.trace: Set fine = passB.fields: Set fineTrace = passB.trace
                        Set first = New CCoupledASDPeakPass: Set second = New CCoupledASDPeakPass
                        first.UseActivationPass passA: second.UseActivationPass passB
                        roughLower = commonLower
                        GoTo CheckMatchedPasses
                    End If
                End If
            End If
            If Not mSolver.ReplayAcceptedFields(fine, fine.Count) Then GoTo Restore
            If Abs(first.PeakFactor - second.PeakFactor) <= first.PeakUncertainty + second.PeakUncertainty Then
                If Not fineGuide Is Nothing And Not mSolver.WallTimeExpired Then
                    Dim fineStep As Double
                    refinedAnchor = PeakRecoveredShoulder(fineTrace, second, fineGuide, common.Count, initialPrefixPeak, fineStep)
                    If refinedAnchor > 0 Then
                        Set anchorFields = fine: Set anchorTrace = fineTrace: anchor = refinedAnchor
                        Set inheritedGuide = fineGuide
                        oldBest = GeomMax(oldBest, GeomMax(second.PeakFactor, first.PeakFactor))
                        triedShiftedPeak = True
                        mPeakVerificationDetails = mPeakVerificationDetails & "; вложенное разбиение перед вершиной, узел " & CStr(anchor)
                        Set first = second: Set coarse = fine: Set coarseTrace = fineTrace
                        Set inputGuide = inputFineGuide: Set outputGuide = fineGuide
                        Set common = New Collection: Set fine = New Collection
                        Set commonTrace = anchorTrace.CopyPrefix(anchor): Set fineTrace = commonTrace.CopyPrefix(anchor)
                        For i = 1 To anchor: common.Add anchorFields(i): fine.Add anchorFields(i): Next i
                        prefixPeak = initialPrefixPeak: roughLower = first.PeakFactor - first.PeakUncertainty
                        nominal = nominal / 2#: recoveredLower = roughLower: timingUpper = 0#
                        Set second = New CCoupledASDPeakPass: Set fineGuide = New CCoupledASDPeakGuide
                        TrackAdmissiblePath fine, fineTrace
                        GoTo FollowFine
                    End If
                End If
            End If
        End If
        GoTo Restore
    End If
    Dim peak As TBranchPoint, tail As TBranchPoint, fraction As Double, left As Double, right As Double
CheckMatchedPasses:
    Dim accuracy As Double, limitingDrop As Double, roughTail As Double
    peak.Lambda = second.PeakFactor: peak.uncertainty = second.PeakUncertainty: peak.historyIndex = second.PeakIndex
    tail.historyIndex = fine.Count: fineTrace.ReadPoint tail.historyIndex, fraction, tail.Lambda: tail.uncertainty = second.TailUncertainty
    fineTrace.ReadPoint peak.historyIndex - 1, fraction, left: fineTrace.ReadPoint peak.historyIndex + 1, fraction, right
    accuracy = GeomMax(peak.Lambda - GeomMin(left, right) + peak.uncertainty, _
        Abs(first.PeakFactor - peak.Lambda) + first.PeakUncertainty + peak.uncertainty)
    accuracy = GeomMax(accuracy, oldBest - peak.Lambda)
    limitingDrop = (1# - mSearchAccuracy.PeakDropPercent / 100#) * GeomMin(roughLower, peak.Lambda - peak.uncertainty)
    coarseTrace.ReadPoint coarse.Count, fraction, roughTail
    If GeomMax(roughTail + first.TailUncertainty, tail.Lambda + tail.uncertainty) > limitingDrop Then reason = "общий спад": GoTo Restore
    If Not mSearchAccuracy.HasVerifiedPeakDrop(peak.Lambda, accuracy, peak.uncertainty, tail.Lambda, tail.uncertainty) Then reason = "точность пика": GoTo Restore
    Dim savedPeak As TBranchPoint, savedAccuracy As Double, savedDesignIndex As Long
    Dim savedPeakFields As Collection, savedPeakTrace As CCoupledLoadTrace
    savedPeak = mVerifiedPeak: savedAccuracy = mVerifiedPeakAccuracy: savedDesignIndex = mVerifiedPeakDesignIndex
    Set savedPeakFields = mVerifiedPeakFields: Set savedPeakTrace = mVerifiedPeakTrace
    mSpatialPeakAttempted = True: Set mLimitTrace = fineTrace
    RetainVerifiedPeak common.Count, peak, accuracy, fine, mDesignHistoryIndex
    If TryCompleteFirstPeak(fine, tail, fineTrace) Then
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | Пик по средней координате растяжения ASD; общий участок " & CStr(common.Count) & _
            "; принятые максимумы " & CStr(first.PeakFactor) & " и " & CStr(peak.Lambda)
        If isEventPair Then mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; подтверждён переход растяжения ASD на двух разбиениях"
        VerifyMeanTensionPeak = True: Exit Function
    End If
    reason = "проверка усилий в точке пика"
    Set mVerifiedPeakFields = savedPeakFields: Set mVerifiedPeakTrace = savedPeakTrace
    mVerifiedPeak = savedPeak: mVerifiedPeakAccuracy = savedAccuracy: mVerifiedPeakDesignIndex = savedDesignIndex
    mSpatialPeakAttempted = originalSpatial: Set mLimitTrace = originalTrace
Restore:
    If Not restoreBudget Is Nothing Then mSolver.SetWallBudget restoreBudget
    mPeakVerificationDetails = mPeakVerificationDetails & "; остановка уточнения ASD: " & reason
    mSolver.DiscardStep
    If Not mSolver.ReplayAcceptedFields(history, history.Count) Then
        StopSearch "Не удалось восстановить историю после уточнения растягивающей координаты ASD."
        VerifyMeanTensionPeak = True
    End If
End Function

 ' Уточнение начинается на принятой восходящей части при неразличимых усилиях двух фактических вершин.
' Все более ранние поля сохраняются для восстановления истории материала.
Private Function PeakRefinementAnchor(ByVal trace As CCoupledLoadTrace, ByVal commonCount As Long, _
        ByVal first As CCoupledASDPeakPass, ByVal second As CCoupledASDPeakPass, ByRef prefixPeak As Double) As Long
    If Abs(first.PeakFactor - second.PeakFactor) > GeomMin(first.PeakUncertainty, second.PeakUncertainty) Then Exit Function
    Dim anchor As Long: anchor = second.PeakIndex - 1
    If anchor <= commonCount Or anchor < 2 Then Exit Function
    Dim fraction As Double, factor As Double, i As Long, best As Double, left As Double
    For i = 1 To anchor - 1
        trace.ReadPoint i, fraction, factor
        If fraction = 1# Then best = GeomMax(best, factor)
    Next i
    trace.ReadPoint anchor - 1, fraction, left: If fraction <> 1# Then Exit Function
    trace.ReadPoint anchor, fraction, factor: If fraction <> 1# Then Exit Function
    If factor <= best Or factor <= left Or factor >= second.PeakFactor Then Exit Function
    prefixPeak = factor: PeakRefinementAnchor = anchor
End Function

 ' Выбирает принятую точку на восходящем плече различимо более высокой вершины.
' В предыстории остаются все предыдущие максимумы, даже если локальная нагрузка в опоре ниже.
Private Function PeakRecoveredShoulder(ByVal trace As CCoupledLoadTrace, ByVal pass As CCoupledASDPeakPass, _
        ByVal guide As CCoupledASDPeakGuide, ByVal commonCount As Long, ByRef prefixPeak As Double, _
        ByRef stepSize As Double) As Long
    Dim candidate As Long: candidate = pass.PeakIndex - 2
    If candidate <= commonCount Or candidate < 3 Then Exit Function
    Dim fraction As Double, before As Double, after As Double, at As Double, following As Double
    trace.ReadPoint candidate - 1, fraction, before: If fraction <> 1# Then Exit Function
    trace.ReadPoint candidate, fraction, at: If fraction <> 1# Then Exit Function
    trace.ReadPoint candidate + 1, fraction, after: If fraction <> 1# Then Exit Function
    If Not (at > before And after > at And pass.PeakFactor > after) Then Exit Function
    stepSize = guide.IncomingStep(candidate - commonCount + 1)
    If stepSize <= 0# Then Exit Function
    Dim maximum As Double, i As Long
    For i = 1 To candidate
        trace.ReadPoint i, fraction, following
        If fraction = 1# Then maximum = GeomMax(maximum, following)
    Next i
    If maximum >= pass.PeakFactor Then Exit Function
    prefixPeak = maximum: PeakRecoveredShoulder = candidate
End Function

' Сравнивает положения максимумов и поля двух независимо принятых проходов.
Private Function CompareMeanTensionPeakNeighborhood(ByVal common As Collection, ByVal commonTrace As CCoupledLoadTrace, _
        ByVal coarse As Collection, ByVal coarseTrace As CCoupledLoadTrace, ByVal first As CCoupledASDPeakPass, _
        ByVal fine As Collection, ByVal fineTrace As CCoupledLoadTrace, ByVal second As CCoupledASDPeakPass, ByRef reason As String, Optional ByRef displacedPeak As Boolean = False) As Boolean
    Dim matched As Boolean, eligible As Boolean
    matched = SameSpatialPeakNeighborhood(common, commonTrace, coarse, coarseTrace, first.PeakIndex, fine, fineTrace, second.PeakIndex, reason, peakOutsideBracket:=displacedPeak)
    If Not matched Then
        eligible = (reason = "peak outside other bracket" Or reason = "peak fields")
        If eligible And first.LeadingLoadUnresolved(second) Then _
            matched = SameSpatialPeakNeighborhood(common, commonTrace, coarse, coarseTrace, first.PeakIndex, fine, fineTrace, second.PeakIndex, reason, leadingCoarse:=True)
        If Not matched And eligible And second.LeadingLoadUnresolved(first) Then _
            matched = SameSpatialPeakNeighborhood(common, commonTrace, coarse, coarseTrace, first.PeakIndex, fine, fineTrace, second.PeakIndex, reason, leadingFine:=True)
        If matched Then mPeakVerificationDetails = mPeakVerificationDetails & "; подтверждена неразличимая по усилию окрестность вершины"
    End If
    If Not matched Then mPeakVerificationDetails = mPeakVerificationDetails & "; сравнение полей: " & reason
    CompareMeanTensionPeakNeighborhood = matched
End Function

' Ссылки охватывают только равновесные принятые точки. Регистрируются до вызова, который может прервать общий бюджет.
Private Sub TrackAdmissiblePath(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace)
    If mExplorationFields Is Nothing Then
        Set mExplorationFields = New Collection: Set mExplorationTraces = New Collection: Set mExplorationOrigins = New Collection
    End If
    mExplorationFields.Add fields: mExplorationTraces.Add trace: mExplorationOrigins.Add fields.Count
End Sub

' При незавершённом поиске выбирает целую проверяемую историю до достигнутого усилия вместе с её фактическим хвостом.
Private Sub SelectReachedHistory()
    If mExplorationFields Is Nothing Then Exit Sub
    If mHasPeak Or mMaterialPoint > 0 Then Exit Sub
    Set mReachedFields = Nothing: Set mReachedTrace = Nothing: mReachedLambda = mBestLambda
    Dim branch As Long, i As Long, first As Long, fields As Collection, trace As CCoupledLoadTrace
    Dim fraction As Double, factor As Double, best As Double, maximum As Double
    For branch = 1 To mExplorationFields.Count
        Set fields = mExplorationFields(branch): Set trace = mExplorationTraces(branch): first = mExplorationOrigins(branch) + 1
        If fields.Count = trace.Count And first <= trace.Count Then
            best = -1#
            For i = first To trace.Count
                trace.ReadPoint i, fraction, factor
                If fraction = 1# And factor > best Then best = factor
            Next i
            If best > mReachedLambda Then
                Set mReachedFields = fields: Set mReachedTrace = trace: mReachedLambda = best
            End If
        End If
    Next branch
    If mReachedTrace Is Nothing Then Exit Sub
    mReachedTrace.ReadAcceptedStage mRelTol, maximum, mReachedAfterPeak, mReachedDescending
    mReachedLambda = maximum
End Sub

' Согласует короткую причину с траекторией, от которой публикуется достигнутая нагрузка.
Private Sub ReadSelectedStopStage(ByRef passedPeak As Boolean, ByRef rawDecline As Boolean, ByRef descending As Boolean, _
        ByRef verifiedPeak As Boolean, ByRef nearMaterial As Boolean, ByRef materialAwaitingPeak As Boolean)
    If TurnProvidesLowerBound() Then
        Dim maximum As Double
        mTurnTrace.ReadAcceptedStage mRelTol, maximum, rawDecline, descending
        passedPeak = False: materialAwaitingPeak = mTurnMaterialEnded
    ElseIf Not mReachedTrace Is Nothing Then
        passedPeak = mReachedAfterPeak: rawDecline = mReachedAfterPeak: descending = mReachedDescending
        materialAwaitingPeak = False
    Else
        Exit Sub
    End If
    verifiedPeak = False: nearMaterial = False
End Sub

Private Function CheckMaterialTurnBeforeAcceptance(ByRef anchor() As Double, ByRef previous() As Double, _
        ByVal currentLambda As Double, ByVal previousLambda As Double, ByVal measure As Double, ByVal nominal As Double, _
        ByVal point As Long, ByVal side As Long, ByRef trial As TBranchPoint, ByRef field() As Double, ByRef actual() As Double, _
        ByRef material As Double, ByRef steel As Double, ByRef critical As Long, ByRef kind As Long, ByVal iterations As Long) As Boolean
    CheckMaterialTurnBeforeAcceptance = True
    If mProbeCount + 2 > mProbeBudget Or mSolver.WallTimeExpired Then Exit Function
    If currentLambda <= previousLambda Or currentLambda - trial.Lambda <= currentLambda - previousLambda Then Exit Function
    If Not mSolver.CompressionTrialCrossesPrincipal() Then Exit Function

    Dim movement() As Double, projection() As Double, initial() As Double, coordinate As Double, length As Double, i As Long
    movement = anchor
    For i = 1 To UBound(movement): movement(i) = anchor(i) - previous(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, movement, projection, coordinate, length) Then Exit Function
    Dim spacing As Double, found As Double, guess As Double, raw As Double, restored As Double
    Dim moved() As Double, forces() As Double, seed As Variant
    Dim use As Double, bar As Double, index As Long, mechanism As Long
    If Not mSolver.ReadTrialCompressionControl(point, side, raw) Then Exit Function
    Dim originalControl As Double: originalControl = raw
    spacing = 0.25 * length ' Тот же масштаб локального перехода, что у контроллера знаковой границы.
    initial = anchor
    For i = 1 To UBound(initial): initial(i) = anchor(i) + 0.25 * movement(i): Next i
    guess = currentLambda + 0.25 * (currentLambda - previousLambda)
    mProbeCount = mProbeCount + 1
    mSolver.DiscardStep
    If mSolver.TryGuidedEquilibrium(mOffset, mDirection, projection, coordinate + spacing, guess, found, _
            initial, spacing, mAbsTol, 0.1 * mRelTol, iterations) Then
        mSolver.ReadSpatialMaterialUtilization use, bar, index, mechanism
        mSolver.copyTrial moved, forces
        If found > currentLambda And found <= mMaximumLambda And GeomMax(use, bar) <= 1# And _
                mSolver.SpatialFieldDistance(initial, moved) <= spacing Then
            If mSolver.ReadTrialCompressionControl(point, side, raw) Then
                If raw > measure And raw - measure <= nominal Then
                    trial.Lambda = found: field = moved: actual = forces
                    material = use: steel = bar: critical = index: kind = mechanism
                    mProbeDetails = "Восходящая ветвь подтверждена пространственным шагом перед знаковой границей."
                    Exit Function
                End If
            End If
        End If
    End If
    seed = field: mSolver.DiscardStep: mProbeCount = mProbeCount + 1
    CheckMaterialTurnBeforeAcceptance = mSolver.TryASDCompressionDriveStep(mOffset, mDirection, point, side, _
            originalControl, trial.Lambda, restored, mAbsTol, mRelTol, 1, initialField:=seed, checkSeed:=True)
End Function

' При наблюдённом пороговом спаде сохраняет приоритет отдельной проверки первого пика.
Private Function CanReturnFastMaterialPeak(ByVal trace As CCoupledLoadTrace) As Boolean
    If Not mSearchAccuracy.UserPeakRegrowth Then CanReturnFastMaterialPeak = True: Exit Function
    If trace Is Nothing Then Exit Function
    If trace.Count = 0 Then Exit Function
    CanReturnFastMaterialPeak = Not HasEarlierDrop(trace, trace.Count)
End Function

Private Function ConfirmSpatialPeak(ByVal analysis As CCoupledSectionAnalysis, ByVal spec As CMaterialModelSpec, _
        ByVal guide As CCoupledASDGuidedContinuation, ByVal previousBest As Double) As Boolean
    Dim fields As Collection, trace As CCoupledLoadTrace: guide.CopyAccepted fields, trace
    Dim fine As CCoupledASDGuidedContinuation, prefix As Collection, peakTrace As CCoupledLoadTrace
    Dim totalError As Double, point As Long, details As String, actual() As Double, top As Double
    If Not analysis.RefinedMaterialPeak(spec, mOffset, mDirection, fields, trace, mSearchAccuracy, mMaximumLambda, mMaxIterations, _
            GeomMax(previousBest, guide.BestLambda), fine, prefix, peakTrace, actual, point, totalError, details, guide) Then Exit Function
    top = fine.BestLambda
    fine.CopyAccepted fields, trace
    If Not CanReturnFastMaterialPeak(trace) Then Exit Function
    Set mReachedFields = Nothing: Set mReachedTrace = Nothing: mReachedLambda = -1#
    mBestLambda = top: mPeak.Lambda = top: mPeak.historyIndex = prefix.count: mHasPeak = True
    mPeakAccuracy = totalError: Set mLimitFields = prefix: Set mLimitTrace = peakTrace: mLimitResultants = actual
    mMaterialEventPoint = point: mMaterialEventKind = cplConcreteCompression
    mDesignHistoryIndex = fine.VerifiedDesignIndex
    If mDesignHistoryIndex > prefix.count Then mDesignHistoryIndex = 0
    mMaterialEventDetails = details
    mMeta.SetResult rsSuccess, rcCheckPassed, rkCapacity, "Пик ветви; предел сжатия бетона.", details
    mTurnTried = True ' Публикация подтверждённого результата завершает поиск этой ветви.
    NotifyProgress fields, trace
    NotifyProgress
    ConfirmSpatialPeak = True
End Function

' Сменяет меру при двух последовательных спадах и резком сокращении принятого шага.
' Начинает с точной принятой истории и использует общий срок полного поиска.
Private Function FollowShortenedDecline() As Boolean
    If mTurnTried Or mTurnSource Is Nothing Or Not mUnverifiedDecline Then Exit Function
    If mSearchAccuracy.StopAfterFirstPeak Or Not mSolver.UsesMixedASDRecovery(mOffset, mDirection) Then Exit Function
    Dim trace As CCoupledLoadTrace: Set trace = SavedTrace
    If trace Is Nothing Then Exit Function
    Dim count As Long: count = trace.Count
    If count < 3 Then Exit Function
    Dim fraction As Double, olderLoad As Double, previousLoad As Double, currentLoad As Double
    trace.ReadPoint count - 2, fraction, olderLoad
    If fraction <> 1# Then Exit Function
    trace.ReadPoint count - 1, fraction, previousLoad
    If fraction <> 1# Then Exit Function
    trace.ReadPoint count, fraction, currentLoad
    If fraction <> 1# Or currentLoad <= 0# Or currentLoad >= previousLoad Or previousLoad >= olderLoad Then Exit Function
    Dim peak As Double: peak = BestAdmissibleLambda
    If peak <= currentLoad Then Exit Function
    If peak - currentLoad <= mSearchAccuracy.PeakTolerance(peak) Then Exit Function
    Dim history As Collection: Set history = AcceptedFields
    If history Is Nothing Then Exit Function
    If history.Count <> count Then Exit Function
    Dim older() As Double, previous() As Double, current() As Double, spacing As Double
    older = history(count - 2): previous = history(count - 1): current = history(count)
    spacing = mSolver.SpatialFieldDistance(older, previous)
    If spacing <= 0# Or mSolver.SpatialFieldDistance(previous, current) > 0.25 * spacing Then Exit Function
    Dim deferred As Boolean
    mTurnTried = True
    FollowShortenedDecline = FollowRecoveredTurn(mTurnSource, mTurnSpec, history, trace, False, deferred, shortenedDecline:=True)
End Function

' Продолжает от последней принятой точки при первом наблюдаемом спаде пропорциональной пространственной нагрузки.
' Пробное поле спада в историю не входит. Публикация предела остаётся за проверкой материала и максимума.
Private Function TryFollowFirstSpatialDecline(ByVal history As Collection) As Boolean
    If Not mFollowFirstSpatialDecline Or mFirstSpatialDeclineTried Or mTurnSource Is Nothing Then Exit Function
    If history.Count < 6 Or mSolver.WallTimeExpired Then Exit Function
    mFirstSpatialDeclineTried = True
    mControlName = mControlName & "; пространственное продолжение от первого спада, поле " & CStr(history.Count)
    Dim deferred As Boolean
    TryFollowFirstSpatialDecline = FollowRecoveredTurn(mTurnSource, mTurnSpec, history, mTrace, False, deferred, firstSpatialDecline:=True)
End Function

' Воспроизводит принятую ветвь на отдельном экземпляре материала и сохраняет подтверждённое окончание.
Private Function FollowRecoveredTurn(ByVal analysis As CCoupledSectionAnalysis, ByVal spec As CMaterialModelSpec, _
        ByVal history As Collection, ByVal accepted As CCoupledLoadTrace, ByVal screenTurn As Boolean, ByRef deferred As Boolean, _
        Optional ByVal afterGrowth As Boolean = False, Optional ByVal useRefinedEntry As Boolean = False, _
        Optional ByVal shortenedDecline As Boolean = False, Optional ByVal firstSpatialDecline As Boolean = False, _
        Optional ByVal smallRebound As Boolean = False) As Boolean
    Dim pass As New CCoupledASDGuidedContinuation, expired As Boolean, previousBest As Double
    previousBest = BestAdmissibleLambda
    If afterGrowth Then
        ' Промежуточный проход использует длинную секущую и проверяет достаточную минимаксную поправку.
        pass.UseRecoveredGrowthPrediction useRefinedEntry, _
            allowSufficientMinimax:=(mRecoveryStages = 2 And Not mSearchAccuracy.StopAfterFirstPeak), axialSlab:=useRefinedEntry
    End If
    If shortenedDecline Then pass.UseShortenedDeclineControl
    If firstSpatialDecline Then
        If mSearchAccuracy.BiaxialShearTurn Then
            pass.UseCompressionForecastOnRebound
        Else
            pass.UseNearLimitCompressionPriority
        End If
    End If
    If smallRebound Then pass.UseSmallReboundControl
    On Error GoTo Interrupted
    Dim steelEnd As String, producer As CCoupledNewtonSolver
    analysis.FollowSpatialTurn pass, spec, mOffset, mDirection, history, accepted, mSearchAccuracy, mMaximumLambda, mMaxIterations, screenTurn, deferred, _
        trySteelTail:=firstSpatialDecline, steelEnd:=steelEnd, completedSolver:=producer, previousBest:=previousBest
    If deferred Then Exit Function
    If mSearchAccuracy.UserPeakRegrowth Then
        Dim candidate As Collection, candidateTrace As CCoupledLoadTrace
        pass.CopyAccepted candidate, candidateTrace
        If Not CanReturnFastMaterialPeak(candidateTrace) Then Exit Function
    End If
    If pass.HasForwardPeak Then
        If ConfirmSpatialPeak(analysis, spec, pass, previousBest) Then FollowRecoveredTurn = True: Exit Function
    End If
    Dim endFactor As Double, forces() As Double, atDesign As Boolean, witness As Long, why As String
    If pass.CopyLimit(endFactor, forces, atDesign, witness, why) Then
        If endFactor < pass.BestLambda Then
            If ConfirmSpatialPeak(analysis, spec, pass, previousBest) Then FollowRecoveredTurn = True: Exit Function
        End If
    End If
    On Error GoTo 0
    GoTo Collect
Interrupted:
    Dim number As Long, origin As String, description As String
    number = Err.number: origin = Err.source: description = Err.description: Err.Clear
    If number <> vbObjectError + 1874 Or origin <> "CCoupledWallBudget" Then Err.Raise number, origin, description
    expired = True
    Resume Collect
Collect:
    On Error GoTo 0
    mTurnMaterialAdvance = pass.MaterialAdvanceDetails
    Dim factor As Double, actual() As Double, design As Boolean, point As Long, details As String
    Dim materialEnded As Boolean: materialEnded = pass.CopyLimit(factor, actual, design, point, details)
    If Len(steelEnd) > 0 Then mTurnMaterialAdvance = mTurnMaterialAdvance & " " & steelEnd
    If materialEnded Then
        If factor >= previousBest And factor >= pass.BestLambda Then
            pass.CopyAccepted mLimitFields, mLimitTrace
            Set mLimitSolver = producer
            Set mReachedFields = Nothing: Set mReachedTrace = Nothing: mReachedLambda = -1#
            mBestLambda = factor: mMaterialLow = factor: mMaterialHigh = factor: mLimitResultants = actual
            mMaterialPoint = point: mMaterialEventPoint = point: mMaterialKind = cplConcreteCompression: mMaterialEventKind = cplConcreteCompression
            mMaterialProximityReached = True
            If Len(mTurnMaterialAdvance) > 0 Then details = details & " " & mTurnMaterialAdvance & "."
            mMeta.SetResult rsSuccess, rcCheckPassed, rkCapacity, "Достигнута предельная деформация сжатия бетона.", details

            NotifyProgress mLimitFields, mLimitTrace
            FollowRecoveredTurn = True: Exit Function
        End If
    End If
    If pass.BestLambda > previousBest Then
        pass.CopyAccepted mTurnFields, mTurnTrace: mTurnHighest = pass.BestLambda
        mTurnMaterialEnded = materialEnded Or Len(steelEnd) > 0
        mFirstDeclineTailRetained = False
    ElseIf firstSpatialDecline And pass.BestLambda = previousBest And pass.BestLambda >= mTurnHighest Then
        RetainFirstDeclineTail pass, history, accepted, materialEnded Or Len(steelEnd) > 0
    End If
    If expired Then Err.Raise vbObjectError + 1874, "CCoupledWallBudget", description
End Function

' При росте после серии малых спадов проверяет другую координату от той же принятой истории.
Private Function TryFollowSmallRebound(ByVal history As Collection) As Boolean
    If mSmallReboundTried Or mTurnSource Is Nothing Or Not mUnverifiedDecline Then Exit Function
    If mSolver.WallTimeExpired Or mSolver.BuildsCapacityGuide Or Not mSolver.HasPrincipalBoundaries Then Exit Function
    Dim count As Long: count = history.Count
    If count < 7 Or count <> mTrace.Count Then Exit Function
    Dim values(1 To 5) As Double, fraction As Double, i As Long, peak As Double
    For i = 1 To 5
        mTrace.ReadPoint count - 5 + i, fraction, values(i)
        If fraction <> 1# Or values(i) <= 0# Then Exit Function
    Next i
    If values(5) <= values(4) Then Exit Function
    For i = 2 To 4
        If values(i) >= values(i - 1) Then Exit Function
    Next i
    peak = BestAdmissibleLambda
    If peak <= values(5) Or peak - values(5) > mSearchAccuracy.PeakTolerance(peak) Then Exit Function
    mSmallReboundTried = True
    Dim deferred As Boolean
    If FollowRecoveredTurn(mTurnSource, mTurnSpec, history, mTrace, False, deferred, smallRebound:=True) Then
        TryFollowSmallRebound = True: Exit Function
    End If
    If mTurnHighest <= peak Then Exit Function
    StopSearch "Восстановление после малого спада продолжено по новой координате. Материальный предел не подтверждён."
    TryFollowSmallRebound = True
End Function

' Сохраняет продолжение того же пути, даже если на спаде прежний максимум нагрузки не вырос.
' Граница сохраняется только на точно воспроизведённом префиксе принятой материальной истории.
Private Sub RetainFirstDeclineTail(ByVal pass As CCoupledASDGuidedContinuation, ByVal history As Collection, _
        ByVal accepted As CCoupledLoadTrace, ByVal materialEnded As Boolean)
    Dim fields As Collection, trace As CCoupledLoadTrace
    pass.CopyAccepted fields, trace
    If fields Is Nothing Or trace Is Nothing Then Exit Sub
    If fields.Count <> trace.Count Or fields.Count <= history.Count Then Exit Sub
    Dim i As Long, degree As Long, fraction As Double, factor As Double, oldFraction As Double, oldFactor As Double
    Dim field() As Double, original() As Double
    For i = 1 To history.Count
        trace.ReadPoint i, fraction, factor
        accepted.ReadPoint i, oldFraction, oldFactor
        If fraction <> oldFraction Or factor <> oldFactor Then Exit Sub
        field = fields(i): original = history(i)
        For degree = 1 To UBound(field)
            If field(degree) <> original(degree) Then Exit Sub
        Next degree
    Next i
    Set mTurnFields = fields: Set mTurnTrace = trace: mTurnHighest = pass.BestLambda
    mTurnMaterialEnded = materialEnded: mFirstDeclineTailRetained = True
End Sub

Private Function HasRecoveredSpatialTurn(ByVal accepted As CCoupledLoadTrace) As Boolean
    If mPostPeakArcStartIndex < 1 Then Exit Function
    HasRecoveredSpatialTurn = accepted.HasRecoveredTurn(mSearchAccuracy, mPostPeakArcStartIndex)
End Function

Friend Sub RecoverRecordedTurn()
    If mTurnAnchor Is Nothing Or mTurnAnchorTrace Is Nothing Or mTurnSource Is Nothing Then Exit Sub
    If mMeta.InternalStatus <> rsNumericalFailure Or mSolver.WallTimeExpired Then Exit Sub
    Dim anchor As Collection, trace As CCoupledLoadTrace, deferred As Boolean
    Set anchor = mTurnAnchor: Set trace = mTurnAnchorTrace
    Set mTurnAnchor = Nothing: Set mTurnAnchorTrace = Nothing
    Call FollowRecoveredTurn(mTurnSource, mTurnSpec, anchor, trace, False, deferred)
End Sub

Private Function TurnProvidesLowerBound() As Boolean
    If mHasPeak Or mMaterialPoint > 0 Or mTurnFields Is Nothing Then Exit Function
    Dim best As Double: best = GeomMax(mBestLambda, mReachedLambda)
    If mTurnHighest > best Then
        TurnProvidesLowerBound = True
    ElseIf mFirstDeclineTailRetained And mTurnHighest = best Then
        If Not mReachedFields Is Nothing Or mCurrentFields Is Nothing Then Exit Function
        TurnProvidesLowerBound = (mTurnFields.Count > mCurrentFields.Count)
    End If
End Function

' Подключает отдельный пространственный проход к текущему пути и его материальной модели.
Friend Sub UseSpatialTurnSource(ByVal source As CCoupledSectionAnalysis, ByVal spec As CMaterialModelSpec, _
        Optional ByVal followFirstDecline As Boolean = False)
    Set mTurnSource = source: Set mTurnSpec = spec
    mFollowFirstSpatialDecline = followFirstDecline
End Sub


' После отказа материального шага пробует пространственное продолжение от того же равновесия.
' Требует превышения предыдущей вершины с учётом её погрешности и нескольких принятых приростов.
Private Function TryCompressionDeparture(ByVal currentLambda As Double) As Boolean
    If mTurnSource Is Nothing Or mTrace Is Nothing Then Exit Function
    If mTurnTried Or mRecoveryEntryIndex <> 0 Or mCompressionControlPoints < 3 Then Exit Function
    If mSolver.WallTimeExpired Or mLocalPeak <= 0# Or currentLambda <= mLocalPeak + mLocalPeakAccuracy Then Exit Function
    If Not HasRecoveredGrowth(mTrace, afterMaterialRejection:=True) Then Exit Function
    TryCompressionDeparture = FollowRecoveredGrowth(AcceptedFields, SavedTrace)
    If TryCompressionDeparture Then mMeta.DiagnosticDetails = mMeta.DiagnosticDetails & _
        " Пространственное продолжение после отказа шага сжатия, поле " & CStr(mRecoveryEntryIndex) & "."
End Function

' Повторяет пространственную поправку только от новой принятой истории с ростом нагрузки, в том же бюджете.
Private Function FollowRecoveredGrowth(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace) As Boolean
    mRecoveryEntryIndex = trace.count
    Dim deferred As Boolean, stage As Long
    For stage = 1 To 4
        If mSolver.WallTimeExpired Then Exit For
        mRecoveryStages = stage
        If FollowRecoveredTurn(mTurnSource, mTurnSpec, fields, trace, False, deferred, afterGrowth:=True, useRefinedEntry:=stage >= 3) Then
            FollowRecoveredGrowth = True: Exit Function
        End If
        If mTurnFields Is Nothing Or mTurnMaterialEnded Then Exit For
        If mTurnFields.count <= fields.count Then Exit For
        Set fields = mTurnFields: Set trace = mTurnTrace
    Next stage
End Function

' Суммарный рост применим до материального продолжения или после отказа его шага.
' При работающем материальном продолжении проверяется прирост каждого шага.
Private Function HasRecoveredGrowth(ByVal trace As CCoupledLoadTrace, Optional ByVal afterMaterialRejection As Boolean = False) As Boolean
    If trace.Count < 4 Then Exit Function
    If mRecoveredPeaks < 1 And Not afterMaterialRejection Then
        If Not mSearchAccuracy.UserPeakRegrowth Or mRecoveredDips = 0 Or mUnverifiedDecline Then Exit Function
    End If
    Dim index As Long, fraction As Double, value As Double, previous As Double, first As Double
    For index = trace.count - 3 To trace.count
        trace.ReadPoint index, fraction, value
        If fraction <> 1# Or value <= previous Then Exit Function
        If index = trace.count - 3 Then
            first = value
        ElseIf mCompressionControlPoints > 0 And Not afterMaterialRejection Then
            ' Не прерываем работающее материальное продолжение из-за малых приростов нагрузки.
            If value - previous <= mSearchAccuracy.PeakTolerance(previous) Then Exit Function
        End If
        previous = value
    Next index
    HasRecoveredGrowth = (value - first > mSearchAccuracy.PeakTolerance(value) And value >= mBestLambda)
End Function


' Если три уточнённых поля уже отделяют вершину, выбирает более близкую правую цель.
Private Function TryShortenPeakShoulder(ByRef point As TBranchPoint, ByRef left As TBranchPoint, _
        ByRef peak As TBranchPoint, ByRef right As TBranchPoint, ByVal refined As Collection, ByVal toleranceScale As Double, _
        ByVal originalRightIndex As Long, ByVal history As Collection) As Boolean
    If Not UsesRefinedTransverseShoulders() Then Exit Function
    If toleranceScale >= 1# Or mProbeCount + 2 > mProbeBudget Or mSolver.WallTimeExpired Then Exit Function
    Dim lower As Double: lower = peak.Lambda - peak.uncertainty
    If lower <= left.Lambda + left.uncertainty Then Exit Function
    If lower - (right.Lambda + right.uncertainty) <= mSearchAccuracy.PeakTolerance(peak.Lambda) Then Exit Function
    Dim original As Double: original = point.coordinate
    ' У непринятой точки индекс может остаться от предыдущей пробы. Сверяем саму координату.
    If originalRightIndex > 0 And originalRightIndex <= history.Count Then
        Dim archived() As Double, archivedCoordinate As Double
        archived = history(originalRightIndex): archivedCoordinate = CoordinateOf(archived)
        If Abs(original - archivedCoordinate) <= 0.00000000000002 * GeomMax(Abs(original), Abs(archivedCoordinate)) Then Exit Function
    End If
    Dim target As Double: target = right.coordinate + 0.5 * (original - right.coordinate)
    If target <= right.coordinate Or target >= original Or right.coordinate <= peak.coordinate Then Exit Function
    Dim previous() As Double, current() As Double, seed As Variant, share As Double, guess As Double, i As Long
    previous = refined(refined.Count - 1): current = refined(refined.Count)
    share = (target - right.coordinate) / (right.coordinate - peak.coordinate)
    guess = right.Lambda + share * (right.Lambda - peak.Lambda)
    If guess <= 0# Then Exit Function
    For i = 1 To UBound(current): current(i) = current(i) + share * (current(i) - previous(i)): Next i
    seed = current: point.coordinate = target
    mPeakVerificationDetails = mPeakVerificationDetails & " | Половина крайнего правого шага, цель " & CStr(target)
    mShoulderProbes = mShoulderProbes + 1
    If probe(point, guess, keepYieldControl:=True, initialField:=seed, _
            allowHybridRecovery:=mSolver.SupportsHybridRecovery, acceptedLambda:=right.Lambda, equilibriumScale:=toleranceScale) Then
        TryShortenPeakShoulder = True
    Else
        mSolver.DiscardStep: point.coordinate = original
        mPeakVerificationDetails = mPeakVerificationDetails & " | Возврат к полной правой цели."
    End If
End Function

' Уточняет плечи вершины при активном управлении средним сдвигом и законе ASD.
Private Function UsesRefinedTransverseShoulders() As Boolean
    UsesRefinedTransverseShoulders = mUsesTransverseControl And mSolver.HasPrincipalBoundaries And _
        (mRefinesTransversePeak Or mSearchAccuracy.StopAfterFirstPeak)
End Function

' Меняет координату после различимого спада, если прогноз роста даёт плохо обусловленную задачу.
Private Function TryStartStrainMetricContinuation(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint) As Boolean
    If mStrainMetricTried Or mSearchAccuracy.StopAfterFirstPeak Or mSolver.WallTimeExpired Then Exit Function
    If left.Lambda - current.Lambda <= mSearchAccuracy.PeakTolerance(current.Lambda) Then Exit Function
    Dim previous() As Double, anchor() As Double, field() As Double, row() As Double
    Dim measure As Double, estimate As Double, width As Double, conditioning As Double
    previous = history(history.Count - 1): anchor = history(history.Count)
    width = 0.5 * mSolver.SpatialFieldDistance(previous, anchor)
    If width <= 0# Then Exit Function
    If Not mSolver.TryPredictSpatialContinuation(mOffset, mDirection, previous, anchor, current.Lambda, width, field, estimate, row, measure, _
            inspectCondition:=True, reciprocalCondition:=conditioning) Then Exit Function
    If estimate <= current.Lambda Then Exit Function
    If conditioning >= Sqr((UBound(field) + 1#) / (2# ^ 52)) Then Exit Function
    mStrainMetricTried = True
    TryStartStrainMetricContinuation = ContinueOnStrainMetric(history, left, current, field, row, measure, estimate, width)
End Function

' Продолжает равновесную ветвь на общей истории и общем таймере.
Private Function ContinueOnStrainMetric(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint, ByRef prediction() As Double, ByRef row() As Double, ByVal target As Double, _
        ByVal estimate As Double, ByVal width As Double) As Boolean
    Dim previous() As Double, anchor() As Double, field() As Double, actual() As Double
    Dim share As Double, trial As Double, variation As Double
    Dim advance As Double, span As Double, distance As Double, forceUse As Double, growth As Double
    Dim anchorUse As Double, materialUse As Double, steelUse As Double, priorGain As Double, terminalShare As Double
    Dim stepIndex As Long, attempt As Long, materialPoint As Long, materialKind As Long
    Dim solved As Boolean, reduce As Boolean, nearMaterial As Boolean, checked As Boolean, predicted As Boolean
    Dim point As TBranchPoint
    previous = history(history.Count - 1): anchor = history(history.Count): share = 0.5
    For stepIndex = 1 To 160
        If mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit Function
        solved = False: anchorUse = mSolver.GoverningMaterialUse(True)
        If anchorUse >= 0.98 And priorGain > 0# Then
            terminalShare = (0.995 - anchorUse) / priorGain
            If terminalShare > 0# And terminalShare < share Then
                share = terminalShare
            End If
        End If
        For attempt = 1 To 4
            If mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit Function
            mProbeCount = mProbeCount + 1
            If stepIndex = 1 And attempt = 1 Then
                predicted = True
            Else
                width = share * mSolver.SpatialFieldDistance(previous, anchor)
                predicted = mSolver.TryPredictSpatialContinuation(mOffset, mDirection, previous, anchor, current.Lambda, width, _
                    prediction, estimate, row, target)
            End If
            If predicted Then
                distance = mSolver.SpatialFieldDistance(anchor, prediction): advance = 0#
                reduce = Not mSolver.SpatialIncrementAdvances(previous, anchor, prediction, advance, span)
                If Not reduce Then reduce = (advance < 0.5 * distance)
                If Not reduce Then reduce = mSolver.SpatialForecastNeedsReduction(prediction, estimate, row, target, _
                    mAbsTol, mRelTol, forceUse, growth)
                If Not reduce Then
                    solved = mSolver.TryGuidedEquilibrium(mOffset, mDirection, row, target, estimate, trial, _
                        prediction, width, mAbsTol, mRelTol, CLng(GeomMin(24, mMaxIterations)), fullSectionCorrection:=True, useStrainMetric:=True)
                End If
            End If
            If solved Then
                mSolver.copyTrial field, actual
                mSolver.ReadSpatialMaterialUtilization materialUse, steelUse, materialPoint, materialKind
                solved = mSolver.SpatialIncrementAdvances(previous, anchor, field, advance, span)
                distance = mSolver.SpatialFieldDistance(anchor, field)
                solved = (solved And advance >= 0.25 * distance And distance >= 0.2 * width And distance <= 2.5 * width And _
                    mSolver.SpatialFieldDistance(prediction, field) <= width And GeomMax(materialUse, steelUse) <= 1# And _
                    trial > 0# And trial <= mMaximumLambda)
                If solved And trial < current.Lambda Then
                    variation = GeomMax(0#, materialUse - anchorUse)
                    solved = (variation * mSolver.CandidateEquilibriumUse(mAbsTol, mRelTol) <= 0.05)
                End If
            End If
            If solved Then Exit For
            mSolver.DiscardStep: share = 0.5 * share
        Next attempt
        If Not solved Then Exit Function
        point.Lambda = trial: point.coordinate = target: point.uncertainty = LoadResolution(trial)
        nearMaterial = mSearchAccuracy.IsMaterialStrainLocalized(GeomMax(materialUse, steelUse))
        checked = False
        If nearMaterial Then
            checked = mSolver.TrialMeasuredLambdaUncertainty(point.uncertainty)
            If Not checked Then mSolver.DiscardStep: Exit Function
        End If
        priorGain = 0#
        If trial > current.Lambda Then priorGain = materialUse - anchorUse
        AcceptPoint history, point
        left = current: current = point
        If checked Then
            If steelUse > materialUse Then
                ContinueOnStrainMetric = TryCompleteNearMaterial(history, left, current, anchorUse)
            Else
                ContinueOnStrainMetric = TryCompleteNearMaterial(history, left, current, anchorUse, materialUse, materialPoint, materialKind)
            End If
            If ContinueOnStrainMetric Then
                Exit Function
            End If
        End If
        previous = anchor: anchor = field
        share = GeomMin(2#, 1.35 * share)
    Next stepIndex
End Function
' Оценивает погрешность равновесия от его фактической входящей материальной истории.
Private Function MeasureBranchEquilibrium(ByVal history As Collection, ByVal first As Long, _
        ByRef point As TBranchPoint, ByVal guideTrace As CCoupledLoadTrace, Optional ByVal extendPrefix As Boolean = False) As Boolean
    If extendPrefix Then
        If Not mSolver.ExtendObservedHistory(history, first - 1) Then Exit Function
    Else
        If Not mSolver.ReplayAcceptedFields(history, first - 1) Then Exit Function
    End If
    Dim a() As Double, b() As Double, movement() As Double, phase() As Double, actual() As Double, field() As Double
    Dim width As Double, coordinate As Double, found As Double, fraction As Double, i As Long, start As Variant
    a = history(first - 1): b = history(first): movement = b: start = b
    For i = 1 To UBound(b): movement(i) = b(i) - a(i): Next i
    guideTrace.ReadPoint first, fraction, point.Lambda: point.historyIndex = first
    If Not mSolver.SelectSpatialDirectionControl(a, b, movement, phase, coordinate, width) Then Exit Function
    mProbeCount = mProbeCount + 1
    If Not mSolver.TryDeformationStep(mOffset, mDirection, phase, coordinate, point.Lambda, found, mAbsTol, mRelTol, 1, initialField:=start) Then Exit Function
    If found <> point.Lambda Or BeyondMaterialLimit() Then Exit Function
    mSolver.CopyTrial field, actual
    For i = 1 To UBound(b)
        If field(i) <> b(i) Then Exit Function
    Next i
    MeasureBranchEquilibrium = mSolver.TrialLambdaUncertainty(mAbsTol, 0#, point.uncertainty, componentwise:=True)
    mSolver.DiscardStep
End Function

' Решает вложенные плоскости вершины и продолжает движение по фактическим направлениям нисходящей ветви.
Private Function RefineSpatialPeak(ByVal guide As Collection, ByRef anchor As TBranchPoint, ByVal last As Long, _
        ByRef phase() As Double, ByRef coordinates() As Double, ByVal parts As Long, _
        ByRef fields As Collection, ByRef trace As CCoupledLoadTrace, ByRef peak As TBranchPoint, ByRef tail As TBranchPoint, _
        ByRef sample As Double, ByRef leftShoulder As Long, ByRef rightShoulder As Long, ByVal guideTrace As CCoupledLoadTrace, _
        Optional ByVal earlyPair As Boolean = False, Optional ByVal coarse As Collection = Nothing, Optional ByVal ct As CCoupledLoadTrace = Nothing, _
        Optional ByVal coarseParts As Long = 0) As Boolean
    Dim first As Long: first = anchor.historyIndex
    If Not mSolver.ReplayAcceptedFields(guide, first) Then Exit Function
    Set trace = guideTrace.CopyPrefix(first): Set fields = New Collection
    Dim i As Long, j As Long, index As Long, left As Long, n As Long
    For i = 1 To first: fields.Add guide(i): Next i
    Dim uncertainty() As Double: ReDim uncertainty(first To first + parts + guide.Count - last)
    uncertainty(first) = anchor.uncertainty: peak = anchor
    Dim low() As Double, high() As Double, movement() As Double, row() As Double, current() As Double, seed() As Double
    Dim field() As Double, actual() As Double, target As Double, between As Double, advance As Double, width As Double
    Dim leftFactor As Double, rightFactor As Double, guess As Double, orig As Double, fraction As Double, distance As Double
    Dim point As TBranchPoint, solved As Boolean, coarseLeft As Long, coarseAlpha As Double
    Dim coarseSeed() As Double, coarseFactor As Double, coarseRadius As Double
    Dim normalFactor As Double, normalSeed() As Double, savedSeed As Variant, refined As Boolean
    Dim guideMaximum As Double
    If earlyPair Then guideMaximum = PrefixMaximumLambda(last, guideTrace)
    current = guide(first): orig = coordinates(first): left = first: row = phase
    For index = 1 To parts + guide.Count - last
        If mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit Function
        If index <= parts Then
            target = coordinates(first) + (coordinates(last) - coordinates(first)) * CDbl(index) / parts
            Do While left < last - 1 And coordinates(left + 1) < target: left = left + 1: Loop
            low = guide(left): high = guide(left + 1)
            width = coordinates(left + 1) - coordinates(left)
            between = (target - coordinates(left)) / width: advance = target - orig
            guideTrace.ReadPoint left, fraction, leftFactor: guideTrace.ReadPoint left + 1, fraction, rightFactor
            guess = leftFactor + between * (rightFactor - leftFactor)
            movement = high: seed = high: field = current
            For j = 1 To UBound(current)
                movement(j) = high(j) - low(j)
                seed(j) = low(j) + between * movement(j)
                field(j) = current(j) + (advance / width) * movement(j)
            Next j
            distance = mSolver.SpatialFieldDistance(current, field)
        Else
            i = last + index - parts
            low = guide(i - 1): high = guide(i): movement = high: seed = high
            For j = 1 To UBound(high): movement(j) = high(j) - low(j): Next j
            If Not mSolver.SelectSpatialDirectionControl(low, high, movement, row, target, width) Then Exit Function
            advance = target
            For j = 1 To UBound(row): advance = advance - row(j) * current(j): Next j
            If advance > 2# * width Then Exit Function
            guideTrace.ReadPoint i, fraction, guess
            distance = mSolver.SpatialFieldDistance(current, seed)
        End If
        If advance <= 0# Or distance <= 0# Then Exit Function
        mProbeCount = mProbeCount + 1: mShoulderProbes = mShoulderProbes + 1
        solved = False
        If index <= parts And Not coarse Is Nothing Then
            coarseAlpha = CDbl(index) * coarseParts / parts
            coarseLeft = Fix(coarseAlpha)
            If coarseLeft = coarseParts Then coarseLeft = coarseLeft - 1
            coarseAlpha = coarseAlpha - coarseLeft
            low = coarse(first + coarseLeft): high = coarse(first + coarseLeft + 1): coarseSeed = low
            For j = 1 To UBound(low): coarseSeed(j) = low(j) + coarseAlpha * (high(j) - low(j)): Next j
            ct.ReadPoint first + coarseLeft, fraction, leftFactor: ct.ReadPoint first + coarseLeft + 1, fraction, rightFactor
            coarseFactor = leftFactor + coarseAlpha * (rightFactor - leftFactor)
            coarseRadius = mSolver.SpatialFieldDistance(current, coarseSeed)
            If coarseRadius > 0# And coarseRadius <= 3# * distance Then
                solved = mSolver.TryGuidedEquilibrium(mOffset, mDirection, row, target, coarseFactor, point.Lambda, coarseSeed, coarseRadius, _
                    mAbsTol, mRelTol, CLng(GeomMin(mMaxIterations, 5)), fullSectionCorrection:=True, allowDifferenceTangent:=True, scaledTrustRegion:=True)
            End If
        End If
        If Not solved And Not mSolver.WallTimeExpired Then
            If earlyPair Then mSolver.DiscardStep
            solved = mSolver.TryGuidedEquilibrium(mOffset, mDirection, row, target, guess, point.Lambda, seed, distance, _
                mAbsTol, mRelTol, CLng(GeomMin(mMaxIterations, 12)), fullSectionCorrection:=True, allowDifferenceTangent:=True, scaledTrustRegion:=True)
        End If
        If Not solved And index <= parts And Not mSolver.WallTimeExpired And mProbeCount < mProbeBudget Then
            mSolver.DiscardStep: mProbeCount = mProbeCount + 1: mShoulderProbes = mShoulderProbes + 1
            solved = mSolver.TryGuidedEquilibrium(mOffset, mDirection, row, target, guess, point.Lambda, field, distance, _
                mAbsTol, mRelTol, CLng(GeomMin(mMaxIterations, 12)), fullSectionCorrection:=True, allowDifferenceTangent:=True, scaledTrustRegion:=True)
        End If
        If Not solved Then Exit Function
        If earlyPair And index <= parts And point.Lambda >= (1# - mSearchAccuracy.PeakDropPercent / 100#) * guideMaximum Then
            If mSolver.CandidateEquilibriumUse(mAbsTol, mRelTol) > 0.1 Then
                mSolver.CopyTrial normalSeed, actual: normalFactor = point.Lambda
                mSolver.DiscardStep: mProbeCount = mProbeCount + 1
                refined = mSolver.TryGuidedEquilibrium(mOffset, mDirection, row, target, normalFactor, point.Lambda, normalSeed, distance, _
                    0.1 * mAbsTol, 0.1 * mRelTol, CLng(GeomMin(mMaxIterations, 8)), fullSectionCorrection:=True, useStrainMetric:=True)
                If Not refined Then
                    mSolver.DiscardStep: savedSeed = normalSeed: mProbeCount = mProbeCount + 1
                    If Not mSolver.TryDeformationStep(mOffset, mDirection, row, target, normalFactor, point.Lambda, _
                            mAbsTol, mRelTol, 1, initialField:=savedSeed) Then Exit Function
                End If
            End If
        End If
        If point.Lambda <= 0# Or point.Lambda > mMaximumLambda Or BeyondMaterialLimit() Then Exit Function
        If mSolver.CandidateEquilibriumUse(mAbsTol, mRelTol) > 1# Then Exit Function
        mSolver.CopyTrial field, actual
        If mSolver.SpatialFieldDistance(current, field) > 3# * distance Then Exit Function
        Dim followingLoad As Boolean, confirmedDrop As Boolean
        If index > parts Then
            If point.Lambda > peak.Lambda Then Exit Function ' Вершина вышла за предел проверенного окна.
            followingLoad = mSearchAccuracy.HasRequiredPeakDrop(peak.Lambda, peak.uncertainty, point.Lambda, 0#)
        End If
        point.uncertainty = 0#
        If index <= parts Or followingLoad Then
            If Not mSolver.TrialLambdaUncertainty(mAbsTol, 0#, point.uncertainty, componentwise:=True) Then Exit Function
        End If
        point.coordinate = CoordinateOf(field)
        mSolver.AcceptStep: fields.Add field: trace.Add 1#, point.Lambda
        point.historyIndex = fields.Count: uncertainty(fields.Count) = point.uncertainty
        If point.Lambda > peak.Lambda Then peak = point
        current = field: orig = target: tail = point
        If index > parts And followingLoad Then
            confirmedDrop = mSearchAccuracy.HasRequiredPeakDrop(peak.Lambda, peak.uncertainty, point.Lambda, point.uncertainty)
            If confirmedDrop Then Exit For
        End If
    Next index
    n = fields.Count
    If peak.historyIndex <= first Or peak.historyIndex >= first + parts Then Exit Function
    For i = peak.historyIndex - 1 To first Step -1
        trace.ReadPoint i, fraction, guess
        If peak.Lambda - peak.uncertainty > guess + uncertainty(i) Then
            sample = peak.Lambda - guess + uncertainty(i): leftShoulder = i: Exit For
        End If
    Next i
    For i = peak.historyIndex + 1 To first + parts
        trace.ReadPoint i, fraction, guess
        If peak.Lambda - peak.uncertainty > guess + uncertainty(i) Then
            sample = GeomMax(sample, peak.Lambda - guess + uncertainty(i)): rightShoulder = i: Exit For
        End If
    Next i
    sample = sample + peak.uncertainty
    RefineSpatialPeak = (leftShoulder > 0 And rightShoulder > 0 And n = tail.historyIndex And confirmedDrop)
End Function

' Сопоставляет поля и направление движения на общей координате до обоих различимых правых плеч.
Private Function CompareSpatialRefinement(ByVal coarse As Collection, ByVal fine As Collection, ByVal first As Long, _
        ByRef phase() As Double, ByVal cp As Long, ByVal fp As Long, ByVal cl As Long, ByVal fl As Long, _
        ByVal cr As Long, ByVal fr As Long, ByVal cEnd As Long, ByVal fEnd As Long) As Boolean
    Dim c() As Double, f() As Double
    If Not ReadSpatialPhaseCoordinates(coarse, first, cEnd, phase, c) Or Not ReadSpatialPhaseCoordinates(fine, first, fEnd, phase, f) Then Exit Function
    Dim target As Double, eps As Double
    target = GeomMax(c(cr), f(fr))
    eps = 32# * 2.22044604925031E-16 * (GeomMax(cp, fp) - first + 2#) * GeomMax(Abs(c(first)), Abs(target))
    If c(cp) < f(fl) - eps Or c(cp) > f(fr) + eps Or f(fp) < c(cl) - eps Or f(fp) > c(cr) + eps Then Exit Function
    If target > GeomMin(c(UBound(c)), f(UBound(f))) + eps Then Exit Function
    Dim i As Long, j As Long, lo As Double, hi As Double, nextC As Double, nextF As Double
    Dim different As Boolean, ratio As Double, cosine As Double, reason As String
    i = first: j = first: cosine = 1#
    Do While i < UBound(c) And j < UBound(f)
        lo = GeomMax(c(i), f(j)): nextC = c(i + 1): nextF = f(j + 1)
        hi = GeomMin(target, GeomMin(nextC, nextF))
        If lo >= target - eps Then Exit Do
        If Abs(nextC - nextF) > eps Then different = True
        If hi > lo + eps Then
            If Not ComparePeakSegments(coarse, fine, c, f, i, j, lo, hi, eps, ratio, cosine, reason, True) Then Exit Function
        End If
        If nextC <= nextF + eps Then i = i + 1
        If nextF <= nextC + eps Then j = j + 1
    Loop
    CompareSpatialRefinement = different
End Function

' Читает возрастающие координаты принятых полей в общей тензорной проекции.
Private Function ReadSpatialPhaseCoordinates(ByVal fields As Collection, ByVal first As Long, ByVal last As Long, _
        ByRef phase() As Double, ByRef coordinates() As Double) As Boolean
    Dim i As Long, j As Long, field() As Double
    ReDim coordinates(first To last)
    For i = first To last
        field = fields(i)
        For j = 1 To UBound(phase): coordinates(i) = coordinates(i) + phase(j) * field(j): Next j
        If i > first Then
            If coordinates(i) <= coordinates(i - 1) Then Exit Function
        End If
    Next i
    ReadSpatialPhaseCoordinates = True
End Function


' Проверяет исходную ветвь и одно независимое разбиение между различимыми плечами.
Private Function VerifyPeakFromSpatialTail(ByVal observed As Collection, ByVal ot As CCoupledLoadTrace, _
        Optional ByVal refineSphere As Boolean = False) As Boolean
    If observed.Count <> ot.Count Or mSolver.WallTimeExpired Then Exit Function
    Dim i As Long, fraction As Double, factor As Double, maximum As Double, index As Long
    For i = 1 To ot.Count
        ot.ReadPoint i, fraction, factor
        If fraction = 1# And factor > maximum Then maximum = factor: index = i
    Next i
    If index < 3 Or index + 3 > ot.Count Or maximum < mBestLambda Then Exit Function
    If mDesignHistoryIndex = 0 Or mDesignHistoryIndex >= index - 1 Then Exit Function
    Dim prior As Double
    For i = mDesignHistoryIndex To index - 1
        ot.ReadPoint i, fraction, factor
        If fraction <> 1# Then Exit Function
        If prior > 0# And factor > 0# Then
            If mSearchAccuracy.HasRequiredPeakDrop(prior, 0#, factor, 0#) Then Exit Function
        End If
        prior = GeomMax(prior, factor)
    Next i
    Dim op As TBranchPoint, ol As TBranchPoint, oright As TBranchPoint, otail As TBranchPoint
    If Not MeasureBranchEquilibrium(observed, index - 1, ol, ot) Then Exit Function
    If Not MeasureBranchEquilibrium(observed, index, op, ot, extendPrefix:=True) Then Exit Function
    If Not MeasureBranchEquilibrium(observed, index + 1, oright, ot, extendPrefix:=True) Then Exit Function
    If refineSphere Then
        Do While op.Lambda - op.uncertainty <= oright.Lambda + oright.uncertainty
            If oright.historyIndex + 2 >= ot.Count Then Exit Function
            If Not MeasureBranchEquilibrium(observed, oright.historyIndex + 1, oright, ot, extendPrefix:=True) Then Exit Function
        Loop
    End If
    If Not MeasureBranchEquilibrium(observed, ot.Count, otail, ot, extendPrefix:=True) Then Exit Function
    If op.Lambda - op.uncertainty <= GeomMax(ol.Lambda + ol.uncertainty, oright.Lambda + oright.uncertainty) Then Exit Function
    Dim sample As Double
    sample = GeomMax(op.Lambda - ol.Lambda + ol.uncertainty, op.Lambda - oright.Lambda + oright.uncertainty) + op.uncertainty
    If Not mSearchAccuracy.HasVerifiedPeakDrop(op.Lambda, sample, op.uncertainty, otail.Lambda, otail.uncertainty) Then Exit Function
    Dim first As Long, last As Long, parts As Long
    first = ol.historyIndex: last = oright.historyIndex + 1
    parts = last - first + 1
    If refineSphere Then parts = 2 * parts
    Dim a() As Double, b() As Double, delta() As Double, phase() As Double, coordinates() As Double
    Dim center As Double, width As Double
    a = observed(first): b = observed(last): delta = b
    For i = 1 To UBound(b): delta(i) = b(i) - a(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(a, b, delta, phase, center, width) Then Exit Function
    If Not ReadSpatialPhaseCoordinates(observed, first, last, phase, coordinates) Then Exit Function
    Dim refined As Collection, rt As CCoupledLoadTrace, rp As TBranchPoint, rtail As TBranchPoint
    Dim bound As Double, leftShoulder As Long, rightShoulder As Long, solved As Boolean
    solved = RefineSpatialPeak(observed, ol, last, phase, coordinates, parts, refined, rt, rp, rtail, bound, leftShoulder, rightShoulder, ot)
    If Not solved Then Exit Function
    bound = GeomMax(bound, GeomMax(sample, Abs(op.Lambda - rp.Lambda) + op.uncertainty + rp.uncertainty))
    If Not mSearchAccuracy.HasVerifiedPeakDrop(rp.Lambda, bound, rp.uncertainty, rtail.Lambda, rtail.uncertainty) Then Exit Function
    If Not CompareSpatialRefinement(observed, refined, first, phase, index, rp.historyIndex, first, leftShoulder, _
            oright.historyIndex, rightShoulder, last, first + parts) Then Exit Function
    If Not mVerifiedPeakFields Is Nothing Then
        If mVerifiedPeak.historyIndex > first Or mVerifiedPeak.Lambda + mVerifiedPeakAccuracy >= rp.Lambda - bound Then Exit Function
    End If
    Dim savedPeak As TBranchPoint, savedAccuracy As Double, savedDesignIndex As Long, savedSpatial As Boolean, savedDecline As Boolean
    Dim savedPeakFields As Collection, savedPeakTrace As CCoupledLoadTrace, savedLimitTrace As CCoupledLoadTrace
    savedPeak = mVerifiedPeak: savedAccuracy = mVerifiedPeakAccuracy: savedDesignIndex = mVerifiedPeakDesignIndex
    Set savedPeakFields = mVerifiedPeakFields: Set savedPeakTrace = mVerifiedPeakTrace: Set savedLimitTrace = mLimitTrace
    savedSpatial = mSpatialPeakAttempted: savedDecline = mUnverifiedDecline
    mSpatialPeakAttempted = True: mUnverifiedDecline = False: Set mLimitTrace = rt
    RetainVerifiedPeak first, rp, bound, refined, mDesignHistoryIndex
    If TryCompleteFirstPeak(refined, rtail, rt, useStrictFollowing:=True) Then
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | Пространственная проверка от поля " & CStr(first) & _
            "; исходный и уточнённый пики " & CStr(op.Lambda) & "/" & CStr(rp.Lambda) & "; погрешность " & CStr(bound)
        VerifyPeakFromSpatialTail = True: Exit Function
    End If
    Set mVerifiedPeakFields = savedPeakFields: Set mVerifiedPeakTrace = savedPeakTrace: Set mLimitTrace = savedLimitTrace
    mVerifiedPeak = savedPeak: mVerifiedPeakAccuracy = savedAccuracy: mVerifiedPeakDesignIndex = savedDesignIndex
    mSpatialPeakAttempted = savedSpatial: mUnverifiedDecline = savedDecline
End Function




' Проверяет раннюю окрестность пика на двух вложенных разбиениях одной координаты поля.
Private Function VerifyEarlyPhasePair(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef middle As TBranchPoint, ByRef right As TBranchPoint, ByRef declined() As Double, ByRef attempted As Boolean) As Boolean
    If mUnverifiedDecline Or Not mVerifiedPeakFields Is Nothing Then Exit Function
    If mTrace Is Nothing Or history.Count <> mTrace.Count Or history.Count <> middle.historyIndex Then Exit Function
    Dim first As Long: first = left.historyIndex - 1
    If first <= 2 Or mDesignHistoryIndex = 0 Or first <= mDesignHistoryIndex Or first >= middle.historyIndex - 1 Then Exit Function
    If Not HasRisingPhasePrefix(first, left.historyIndex, mTrace) Then Exit Function
    If Not HasPhaseGuideField(declined) Then Exit Function
    Dim shoulderTolerance As Double: shoulderTolerance = mSearchAccuracy.PeakTolerance(middle.Lambda)
    If middle.Lambda - left.Lambda > shoulderTolerance Or middle.Lambda - right.Lambda > shoulderTolerance Then Exit Function
    attempted = True

    Dim guide As New Collection, guideTrace As CCoupledLoadTrace, i As Long
    For i = 1 To history.Count: guide.Add history(i): Next i
    Set guideTrace = mTrace.CopyPrefix(history.Count)
    guide.Add declined: guideTrace.Add 1#, right.Lambda
    Dim anchor As TBranchPoint
    If Not MeasureBranchEquilibrium(history, first, anchor, mTrace) Then GoTo Abandoned
    mPeakVerificationDetails = mPeakVerificationDetails & " | Раннее уточнение от поля " & CStr(first)
    If Not mSolver.ReplayAcceptedFields(guide, guide.Count) Then GoTo Abandoned
    If Not ExtendPhaseGuide(guide, guideTrace) Then GoTo Abandoned
    Dim last As Long: last = guide.Count
    ' Следующее направляющее поле нужно только для контрольного спада за основным окном.
    If Not ExtendPhaseGuide(guide, guideTrace) Then GoTo Abandoned

    Dim plane() As Double, phaseCoordinates() As Double, a() As Double, b() As Double, movement() As Double
    Dim target As Double, width As Double, parts As Long
    a = guide(first): b = guide(last): movement = b
    For i = 1 To UBound(b): movement(i) = b(i) - a(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(a, b, movement, plane, target, width) Then GoTo Abandoned
    If Not ReadSpatialPhaseCoordinates(guide, first, last, plane, phaseCoordinates) Then GoTo Abandoned
    parts = 3 * (last - first)
    mPeakVerificationDetails = mPeakVerificationDetails & " | Общая плоскость " & CStr(first) & "–" & CStr(last) & _
        "; шагов " & CStr(parts) & "/" & CStr(2 * parts)
    Dim coarse As Collection, fine As Collection, ct As CCoupledLoadTrace, ft As CCoupledLoadTrace
    Dim cp As TBranchPoint, fp As TBranchPoint, ctail As TBranchPoint, ftail As TBranchPoint
    Dim cBound As Double, fBound As Double, cl As Long, cr As Long, fl As Long, fr As Long
    If Not RefineSpatialPeak(guide, anchor, last, plane, phaseCoordinates, parts, coarse, ct, cp, ctail, cBound, cl, cr, guideTrace, earlyPair:=True) Then
        GoTo Abandoned
    End If
    If Not RefineSpatialPeak(guide, anchor, last, plane, phaseCoordinates, 2 * parts, fine, ft, fp, ftail, fBound, fl, fr, _
            guideTrace, True, coarse, ct, parts) Then
        GoTo Abandoned
    End If
    Dim accuracy As Double
    accuracy = GeomMax(cBound, fBound)
    accuracy = GeomMax(accuracy, Abs(cp.Lambda - fp.Lambda) + cp.uncertainty + fp.uncertainty)
    accuracy = GeomMax(accuracy, mBestLambda - fp.Lambda)
    accuracy = GeomMax(accuracy, PrefixMaximumLambda(guide.Count, guideTrace) - fp.Lambda)
    accuracy = GeomMax(accuracy, PrefixMaximumLambda(first) - fp.Lambda)
    mPeakVerificationDetails = mPeakVerificationDetails & " | Ранние пики " & CStr(cp.Lambda) & "/" & CStr(fp.Lambda) & _
        "; оценка погрешности " & CStr(accuracy)
    If Not mSearchAccuracy.HasVerifiedPeakDrop(fp.Lambda, accuracy, fp.uncertainty, ftail.Lambda, ftail.uncertainty) Then GoTo Abandoned
    If Not CompareSpatialRefinement(coarse, fine, first, plane, cp.historyIndex, fp.historyIndex, cl, fl, cr, fr, _
            first + parts, first + 2 * parts) Then
        mPeakVerificationDetails = mPeakVerificationDetails & " | Не совпала пространственная окрестность ранних пиков."
        GoTo Abandoned
    End If
    Dim oldLimit As CCoupledLoadTrace, oldPeak As TBranchPoint, oldAccuracy As Double, oldDesign As Long, oldBest As Double
    oldBest = mBestLambda: Set oldLimit = mLimitTrace: oldPeak = mVerifiedPeak
    oldAccuracy = mVerifiedPeakAccuracy: oldDesign = mVerifiedPeakDesignIndex
    Set mLimitTrace = ft: mSpatialPeakAttempted = True
    RetainVerifiedPeak first, fp, accuracy, fine, mDesignHistoryIndex
    mBestLambda = GeomMax(PrefixMaximumLambda(first), fp.Lambda)
    If TryCompleteFirstPeak(fine, ftail, ft, useStrictFollowing:=True) Then
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | Ранняя парная проверка от поля " & CStr(first) & _
            "; оценка точности " & CStr(accuracy) & "; спад до " & CStr(ftail.Lambda)
        VerifyEarlyPhasePair = True
        Exit Function
    End If
    mBestLambda = oldBest: Set mLimitTrace = oldLimit: mSpatialPeakAttempted = False
    Set mVerifiedPeakFields = Nothing: Set mVerifiedPeakTrace = Nothing: mVerifiedPeak = oldPeak
    mVerifiedPeakAccuracy = oldAccuracy: mVerifiedPeakDesignIndex = oldDesign
Abandoned:
    mSolver.DiscardStep
    mPeakVerificationDetails = mPeakVerificationDetails & " | Ранняя пара не подтвердила критерий."
End Function

' Начало уточнения допускается только после заданного НДС на возрастающей части до первого спада.
Private Function HasRisingPhasePrefix(ByVal first As Long, ByVal left As Long, ByVal trace As CCoupledLoadTrace) As Boolean
    Dim fraction As Double, factor As Double, latest As Double, best As Double, i As Long
    For i = mDesignHistoryIndex To left
        trace.ReadPoint i, fraction, factor
        If fraction <> 1# Then Exit Function
        If best > 0# And factor > 0# Then
            If mSearchAccuracy.HasRequiredPeakDrop(best, 0#, factor, 0#) Then Exit Function
        End If
        If i >= first And factor <= latest Then Exit Function
        best = GeomMax(best, factor): latest = factor
    Next i
    HasRisingPhasePrefix = True
End Function

' Отличает сохранённое поле спада от случая, когда обычная ветвь его не сформировала.
Private Function HasPhaseGuideField(ByRef field() As Double) As Boolean
    On Error GoTo Missing
    HasPhaseGuideField = (UBound(field) > 0)
Missing:
End Function

' Строит следующее поле направляющей по принятой секущей с проверкой равновесия и материалов.
Private Function ExtendPhaseGuide(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace) As Boolean
    If mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit Function
    Dim a() As Double, b() As Double, direction() As Double, phase() As Double, seed() As Double, field() As Double, actual() As Double
    Dim target As Double, width As Double, guess As Double, lambdaA As Double, lambdaB As Double, fraction As Double, factor As Double
    Dim i As Long, second As Long
    second = fields.Count: a = fields(second - 1): b = fields(second): direction = b: seed = b
    For i = 1 To UBound(b): direction(i) = b(i) - a(i): seed(i) = b(i) + direction(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(a, b, direction, phase, target, width) Then Exit Function
    trace.ReadPoint second - 1, fraction, lambdaA
    If fraction <> 1# Then Exit Function
    trace.ReadPoint second, fraction, lambdaB
    If fraction <> 1# Then Exit Function
    guess = lambdaB + (lambdaB - lambdaA)
    If guess <= 0# Then Exit Function
    mProbeCount = mProbeCount + 1
    If Not mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, target + width, guess, factor, seed, width, _
            mAbsTol, mRelTol, CLng(GeomMin(mMaxIterations, 12)), fullSectionCorrection:=True, allowDifferenceTangent:=True, scaledTrustRegion:=True) Then Exit Function
    If factor <= 0# Or factor > mMaximumLambda Or BeyondMaterialLimit() Then Exit Function
    If mSolver.CandidateEquilibriumUse(mAbsTol, mRelTol) > 1# Then Exit Function
    mSolver.CopyTrial field, actual
    If mSolver.SpatialFieldDistance(b, field) > 3# * width Then Exit Function
    mSolver.AcceptStep: fields.Add field: trace.Add 1#, factor
    ExtendPhaseGuide = True
End Function


' Возвращает длину предыдущего пространственного шага, если равновесная проба среднего сдвига превысила удвоенный прогноз.
' Прогноз строится от последних двух равновесий на текущей квадратуре, с той же скалярной целью.
Private Function ResolveTransverseTrialRadius(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint, ByRef trial As TBranchPoint) As Double
    If left.historyIndex <> current.historyIndex - 1 Or left.historyIndex <= 0 Then Exit Function
    Dim spacing As Double: spacing = current.coordinate - left.coordinate
    If spacing <= 0# Or trial.coordinate <= current.coordinate Then Exit Function
    Dim before() As Double, anchor() As Double, field() As Double, forces() As Double
    before = history(left.historyIndex): anchor = history(current.historyIndex)
    mSolver.copyTrial field, forces
    Dim previousLength As Double, plannedLength As Double, length As Double
    previousLength = mSolver.SpatialFieldDistance(before, anchor)
    plannedLength = previousLength * (trial.coordinate - current.coordinate) / spacing
    length = mSolver.SpatialFieldDistance(anchor, field)
    ' Уменьшение скалярной цели само по себе не делает обычный пространственный шаг чрезмерным.
    If plannedLength <= 0# Or length <= 2# * GeomMax(previousLength, plannedLength) Then Exit Function
    ResolveTransverseTrialRadius = previousLength
    mProbeDetails = "Шаг среднего сдвига превысил прогноз длины поля. Поле " & CStr(current.historyIndex) & _
        "; длина " & CStr(length) & "; прогноз " & CStr(plannedLength) & "; предыдущий шаг " & CStr(previousLength)
End Function

' Пробует дугу с предыдущим пространственным шагом, сохраняя исходную историю.
' Равновесие, продвижение, предельные деформации и максимумы далее проверяет общий цикл.
Private Function TryReplaceTransverseTrial(ByVal history As Collection, ByRef left As TBranchPoint, _
        ByRef current As TBranchPoint, ByRef trial As TBranchPoint, ByVal radius As Double, _
        ByVal originalLambda As Double, ByRef originalField() As Double) As Boolean
    mSolver.DiscardStep
    Dim anchor() As Double, seed As Variant, degree As Long, ratio As Double, initialLambda As Double
    anchor = history(current.historyIndex)
    ratio = radius / mSolver.SpatialFieldDistance(anchor, originalField)
    Dim field() As Double: field = anchor
    For degree = 1 To UBound(field): field(degree) = anchor(degree) + ratio * (originalField(degree) - anchor(degree)): Next degree
    seed = field: initialLambda = current.Lambda + ratio * (originalLambda - current.Lambda)
    If mProbeCount >= mProbeBudget Or mSolver.WallTimeExpired Then Exit Function
    ' У исходной пробы уже есть равновесие. Для дуги достаточно штатной поправки без повторного гибридного резерва.
    Dim budget As CCoupledWallBudget: Set budget = mSolver.WallBudget
    Dim elapsedStart As Double: If Not budget Is Nothing Then elapsedStart = budget.ElapsedSeconds
    mProbeCount = mProbeCount + 1: mSpatialRadiusProbes = mSpatialRadiusProbes + 1: NotifyProgress
    trial.uncertainty = 0#
    Dim solved As Boolean
    solved = mSolver.TryDeformationStep(mOffset, mDirection, mProjection, trial.coordinate, initialLambda, trial.Lambda, _
        mAbsTol * POST_PEAK_ARC_EQUILIBRIUM_SCALE, mRelTol * POST_PEAK_ARC_EQUILIBRIUM_SCALE, mMaxIterations, _
        initialField:=seed, allowSmallCorrection:=(mFieldControlChanges > 0), spatialArcRadius:=radius)
    Dim elapsed As Double: If Not budget Is Nothing Then elapsed = budget.ElapsedSeconds - elapsedStart
    mTransverseArcSeconds = mTransverseArcSeconds + elapsed
    mTransverseArcIterations = mTransverseArcIterations + mSolver.IterationCount
    If Not solved Then Exit Function
    If UpdateTrialCoordinate(trial, current.coordinate) Then
        If SpatialTrialAdvances(history, current) Then TryReplaceTransverseTrial = True: Exit Function
    End If
    mSolver.DiscardStep
End Function


' Резервирует время для основной ветви, пока достаточный спад не наблюдался.
Private Function VerifyDeferredCrackWithinBudget(ByVal equation As CCoupledASDMeanTension, _
        ByVal history As Collection, ByVal anchor As Long, ByVal nominal As Double) As Boolean
    Dim parent As CCoupledWallBudget: Set parent = mSolver.WallBudget
    If parent Is Nothing Or Not mSearchAccuracy.UserPeakRegrowth Or HasEarlierDrop(mTrace, mTrace.Count) Then
        VerifyDeferredCrackWithinBudget = VerifyMeanTensionPeak(equation, history, anchor, nominal, selectShoulder:=False, localCracking:=True)
        Exit Function
    End If
    Dim remaining As Double: remaining = parent.SecondsRemainingAt(CDbl(Timer))
    If remaining <= 0# Then Exit Function
    If mDeferredCrackSecondsRemaining = 0# And Not mDeferredCrackBudgetStarted Then
        mDeferredCrackSecondsRemaining = remaining * DEFERRED_CRACK_BUDGET_SHARE
        mDeferredCrackBudgetStarted = True
    End If
    If mDeferredCrackSecondsRemaining <= 0# Then Exit Function
    Dim child As New CCoupledWallBudget: child.Initialize mDeferredCrackSecondsRemaining, parent
    Dim originalTrace As CCoupledLoadTrace, originalSpatial As Boolean
    Set originalTrace = mLimitTrace: originalSpatial = mSpatialPeakAttempted
    Dim oldPeak As TBranchPoint, oldAccuracy As Double, oldDesign As Long
    Dim oldFields As Collection, oldTrace As CCoupledLoadTrace
    oldPeak = mVerifiedPeak: oldAccuracy = mVerifiedPeakAccuracy: oldDesign = mVerifiedPeakDesignIndex
    Set oldFields = mVerifiedPeakFields: Set oldTrace = mVerifiedPeakTrace
    Dim elapsedStart As Double: elapsedStart = parent.ElapsedSeconds
    On Error GoTo Interrupted
    mSolver.SetWallBudget child
    VerifyDeferredCrackWithinBudget = VerifyMeanTensionPeak(equation, history, anchor, nominal, _
        selectShoulder:=False, localCracking:=True, restoreBudget:=parent)
    GoTo CompleteTrial
Interrupted:
    Dim number As Long, origin As String, description As String
    number = Err.Number: origin = Err.Source: description = Err.Description
    mSolver.SetWallBudget parent
    If number <> vbObjectError + 1874 Or origin <> "CCoupledWallBudget" Or parent.IsExpired Or mFirstPeakDropReached Then _
        Err.Raise number, origin, description
    Resume RestoreAccepted
RestoreAccepted:
    On Error GoTo 0
    mVerifiedPeak = oldPeak: mVerifiedPeakAccuracy = oldAccuracy: mVerifiedPeakDesignIndex = oldDesign
    Set mVerifiedPeakFields = oldFields: Set mVerifiedPeakTrace = oldTrace
    Set mLimitTrace = originalTrace: mSpatialPeakAttempted = originalSpatial
    mSolver.DiscardStep
    If Not mSolver.ReplayAcceptedFields(history, history.Count) Then
        StopSearch "Не удалось восстановить историю после ограниченного предпоиска раннего пика."
        VerifyDeferredCrackWithinBudget = True
    End If
CompleteTrial:
    On Error GoTo 0
    mSolver.SetWallBudget parent
    Dim spent As Double: spent = parent.ElapsedSeconds - elapsedStart
    mDeferredCrackSecondsRemaining = GeomMax(0#, mDeferredCrackSecondsRemaining - spent)
    mPeakVerificationDetails = mPeakVerificationDetails & " | Предпоиск на поле " & CStr(history.Count) & _
        ": затрачено " & CStr(spent) & " с, начальный срок " & CStr(child.MaximumSeconds) & " с."
End Function


' Возвращается к последнему растущему полю, если следующее направление развернулось.
Private Function TryFollowSpatialTurn(ByVal history As Collection, ByRef current As TBranchPoint, _
        ByRef trial As TBranchPoint, ByRef declinedField() As Double) As Boolean
    If mSphereTurnAttempted Or Not mSearchAccuracy.UserPeakRegrowth Then Exit Function
    If Not mSolver.HasPrincipalBoundaries Or mSolver.WallTimeExpired Or mDesignHistoryIndex = 0 Then Exit Function
    If Not (mUsesTransverseControl Or mUsesFieldControl Or UsesASDGeometricControl()) Then Exit Function
    If trial.Lambda <= 0# Or current.historyIndex < 3 Or current.historyIndex <> history.Count Then Exit Function
    Dim n As Long: n = history.Count
    If n <= mDesignHistoryIndex + 2 Then Exit Function
    Dim turnIndex As Long, nextField() As Double, nextLoad As Double, previousLoad As Double, olderLoad As Double, previousLength As Double
    If HasEarlierDrop(mTrace, n) Then Exit Function
    For turnIndex = n To n - 1 Step -1
        If turnIndex = n Then
            If Not HasDeclinedField(declinedField) Then GoTo NextTurn
            nextField = declinedField: nextLoad = trial.Lambda
        Else
            nextField = history(n): nextLoad = current.Lambda
        End If
        If IsSpatialTurn(history, turnIndex, nextField, nextLoad, previousLoad, olderLoad, previousLength) Then Exit For
NextTurn:
    Next turnIndex
    If turnIndex < n - 1 Then Exit Function
    mSphereTurnAttempted = True

    Dim fields As New Collection, trace As CCoupledLoadTrace, i As Long, k As Long, count As Long, fraction As Double
    count = turnIndex - 1: Set trace = mTrace.CopyPrefix(count)
    For i = 1 To count: fields.Add history(i): Next i
    Dim saved As CCoupledASDHistoryCheckpoint: Set saved = mSolver.CaptureASDHistory
    Dim weight As Double: weight = mSolver.JointElasticWeight(mDirection)
    If weight <= 0# Then Exit Function
    Dim radius As Double, minimum As Double, peak As Double, peakError As Double
    radius = Sqr(previousLength ^ 2 + (weight * (previousLoad - olderLoad)) ^ 2) / 16#: minimum = radius / 32#
    peak = PrefixMaximumLambda(count)
    Dim tangentMask As Long: tangentMask = mSolver.JointSpectralTangentMask
    mPeakVerificationDetails = mPeakVerificationDetails & " | Сферическая проба от поля " & CStr(count) & _
        "; lambda начала " & CStr(previousLoad) & "; время " & CStr(mSolver.WallBudget.ElapsedSeconds) & " с."
    If Not mSolver.ReplayAcceptedFields(fields, count) Then GoTo RestoreOriginal
    TrackAdmissiblePath fields, trace
    mSolver.UseJointSpectralTangent
    Dim last() As Double, before() As Double, seed() As Double, row() As Double, field() As Double, forces() As Double
    Dim factor As Double, estimate As Double, reached As Double, oldFactor As Double, gap As Double, merit As Double
    Dim advance As Double, reference As Double
    Dim trialError As Double, hasPeakError As Boolean, done As Boolean, solved As Boolean, calls As Long, targetDrop As Boolean
    Dim previousRadius As Double, previousSlope As Double, slope As Double, nextRadius As Double, vertexDistance As Double
    On Error GoTo Interrupted
    Do While Not mSolver.WallTimeExpired And mProbeCount < mProbeBudget And radius >= minimum
        last = fields(fields.Count): trace.ReadPoint trace.Count, fraction, factor
        done = False
        For k = 1 To 2
            If mSolver.WallTimeExpired Or mProbeCount >= mProbeBudget Then Exit For
            i = fields.Count - 1
            If k = 2 Then i = fields.Count - 3
            before = fields(i): trace.ReadPoint i, fraction, oldFactor
            seed = last: ReDim row(1 To UBound(last))
            For i = 1 To UBound(last): seed(i) = 2# * last(i) - before(i): Next i
            estimate = 2# * factor - oldFactor
            mProbeCount = mProbeCount + 1
            calls = 0
            solved = TrySphereDeformationStep(last, fields(fields.Count - 1), seed, factor, estimate, radius, weight, reached)
            If Not solved And Not mSolver.WallTimeExpired Then
                mProbeCount = mProbeCount + 1
                solved = mSolver.TryJointArcCorrection(mOffset, mDirection, row, 0#, 0#, seed, estimate, factor, radius, _
                    weight, mAbsTol, mRelTol, cjcPowell, reached, calls, exactRadius:=True)
            End If
            merit = -1#: gap = -1#
            If solved Then
                mSolver.CopyTrial field, forces
                gap = Sqr(mSolver.SpatialFieldDistance(last, field) ^ 2 + (weight * (reached - factor)) ^ 2)
                merit = mSolver.CandidateEquilibriumUse(mAbsTol, mRelTol)
                before = fields(fields.Count - 1)
                done = reached > 0# And reached <= mMaximumLambda And Abs(gap / radius - 1#) < 0.00000001 _
                    And merit <= 1# And Not BeyondMaterialLimit() _
                    And mSolver.SpatialIncrementAdvances(before, last, field, advance, reference)
            End If
            If done Then Exit For
            mSolver.DiscardStep
        Next k
        If done Then
            If reached > peak Then
                peak = reached
                hasPeakError = mSolver.TrialLambdaUncertainty(mAbsTol, 0#, peakError, componentwise:=True)
            End If
            If hasPeakError And reached < peak Then
                If mSearchAccuracy.HasRequiredPeakDrop(peak, peakError, reached, 0#) Then
                    If mSolver.TrialLambdaUncertainty(mAbsTol, 0#, trialError, componentwise:=True) Then _
                        targetDrop = mSearchAccuracy.HasRequiredPeakDrop(peak, peakError, reached, trialError)
                End If
            End If
            mSolver.AcceptStep: fields.Add field: trace.Add 1#, reached
            If targetDrop Then Exit Do
            slope = (reached - factor) / radius
            nextRadius = 1.3 * radius
            If calls > mMaxIterations And slope > 0# And slope < previousSlope Then
                ' Оценка нуля наклона по секущим в серединах двух последних дуг.
                vertexDistance = 0.5 * (slope * (radius + previousRadius) / (previousSlope - slope) - radius)
                If vertexDistance >= 0# And vertexDistance < 0.5 * nextRadius Then
                    nextRadius = 0.5 * nextRadius
                End If
            End If
            previousRadius = radius: previousSlope = slope: radius = nextRadius
        Else
            radius = 0.5 * radius
        End If
    Loop
    On Error GoTo 0
    If targetDrop And Not mSolver.WallTimeExpired Then
        If VerifyPeakFromSpatialTail(fields, trace, refineSphere:=True) Then
            mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | Сферическое продолжение перед разворотом от поля " & CStr(count)
            TryFollowSpatialTurn = True: Exit Function
        End If
    End If
RestoreOriginal:
    mSolver.UseJointSpectralTangent tangentMask
    If Not mSolver.WallTimeExpired Then
        mSolver.DiscardStep
        If Not mSolver.TryRestoreASDHistory(saved, history, n) Then
            If Not mSolver.ReplayAcceptedFields(history, n) Then Err.Raise 5, , "Не восстановлена исходная ветвь после пробы разворота."
        End If
    End If
    Exit Function
Interrupted:
    If Err.Source <> "CCoupledWallBudget" Then
        Dim number As Long, origin As String, description As String
        number = Err.Number: origin = Err.Source: description = Err.Description
        On Error GoTo 0
        Err.Raise number, origin, description
    End If
    Resume RestoreOriginal
End Function

' Различает разворот от обычного следования вниз. Допускает одно уже принятое поле спада.
Private Function IsSpatialTurn(ByVal history As Collection, ByVal turnIndex As Long, ByRef nextField() As Double, _
        ByVal nextLoad As Double, ByRef previousLoad As Double, ByRef olderLoad As Double, ByRef previousLength As Double) As Boolean
    Dim prior() As Double, anchor() As Double, older() As Double, pivot As Double, fraction As Double
    mTrace.ReadPoint turnIndex, fraction, pivot: If fraction <> 1# Then Exit Function
    mTrace.ReadPoint turnIndex - 1, fraction, previousLoad: If fraction <> 1# Then Exit Function
    mTrace.ReadPoint turnIndex - 2, fraction, olderLoad: If fraction <> 1# Then Exit Function
    older = history(turnIndex - 2): prior = history(turnIndex - 1): anchor = history(turnIndex)
    Dim latestLength As Double, advance As Double, reference As Double, movesForward As Boolean
    latestLength = mSolver.SpatialFieldDistance(prior, anchor)
    previousLength = mSolver.SpatialFieldDistance(older, prior)
    If previousLength <= 0# Then Exit Function
    movesForward = mSolver.SpatialIncrementAdvances(prior, anchor, nextField, advance, reference)
    IsSpatialTurn = (nextLoad > 0# And nextLoad < pivot And pivot >= previousLoad And previousLoad > olderLoad _
        And Not movesForward And latestLength <= previousLength / 4#)
End Function

' Проверяет, сохранено ли поле обычной нисходящей пробы.
Private Function HasDeclinedField(ByRef field() As Double) As Boolean
    On Error Resume Next
    HasDeclinedField = (UBound(field) > 0)
End Function

' Пробует обычную поправку Ньютона на том же точном радиусе. Слабое решение уточняет параметрический корректор.
Private Function TrySphereDeformationStep(ByRef last() As Double, ByVal preceding As Variant, ByRef seed() As Double, ByVal factor As Double, _
        ByVal estimate As Double, ByVal radius As Double, ByVal weight As Double, ByRef reached As Double) As Boolean
    Dim direction() As Double, row() As Double, scaled() As Double, control As Double, extent As Double, increment As Double
    Dim coordinate As Double, target As Double, relativeWidth As Double, degree As Long, converted As Variant
    direction = seed: scaled = last
    For degree = 1 To UBound(last): direction(degree) = seed(degree) - last(degree): Next degree
    If Not mSolver.SelectSpatialDirectionControl(last, seed, direction, row, coordinate, increment) Then Exit Function
    extent = Sqr(increment ^ 2 + (weight * (estimate - factor)) ^ 2)
    If extent <= 0# Then Exit Function
    relativeWidth = radius / extent
    estimate = factor + relativeWidth * (estimate - factor)
    control = weight * weight * (estimate - factor) / radius
    target = control * estimate
    For degree = 1 To UBound(last)
        scaled(degree) = last(degree) + relativeWidth * direction(degree)
        row(degree) = row(degree) * increment / extent
        target = target + row(degree) * scaled(degree)
    Next degree
    converted = scaled
    If mSolver.TryDeformationStep(mOffset, mDirection, row, target, estimate, reached, mAbsTol, mRelTol, _
        CLng(GeomMin(6, mMaxIterations)), initialField:=converted, spatialArcRadius:=radius, _
        spatialArcLoadWeight:=weight, spatialArcBaseLambda:=factor) Then
        If mSolver.CandidateEquilibriumUse(mAbsTol, mRelTol) <= 0.1 Then
            Dim refined() As Double, forces() As Double, previous() As Double, moved As Double, advance As Double, reference As Double
            mSolver.CopyTrial refined, forces: previous = preceding
            moved = Sqr(mSolver.SpatialFieldDistance(last, refined) ^ 2 + (weight * (reached - factor)) ^ 2)
            If moved > 0# And Abs(moved / radius - 1#) <= 0.01 Then
                If Abs(moved / radius - 1#) >= 0.00000001 Then
                    relativeWidth = radius / moved
                    For degree = 1 To UBound(last): refined(degree) = last(degree) + relativeWidth * (refined(degree) - last(degree)): Next degree
                    reached = factor + relativeWidth * (reached - factor)
                    target = 0#
                    For degree = 1 To UBound(last): target = target + row(degree) * refined(degree): Next degree
                    mSolver.DiscardStep
                    If Not mSolver.TryRestoreProjectedSphere(mOffset, mDirection, row, target, reached, refined, _
                        factor, weight, radius, mAbsTol, mRelTol) Then Exit Function
                End If
                If mSolver.SpatialIncrementAdvances(previous, last, refined, advance, reference) And Not BeyondMaterialLimit() Then
                    TrySphereDeformationStep = True: Exit Function
                End If
            End If
        End If
    End If
    mSolver.DiscardStep
End Function
