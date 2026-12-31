Attribute VB_Name = "CCoupledNewtonSolver"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------
Private mCompletionField() As Double
Private mCompletionRevision As Long, mCompletionContext As Long
Private mCompletionLambda As Double
Private mCompletionReady As Boolean, mCacheMaterialTrial As Boolean

Private mGuideContractionCheck As Boolean, mGuideProbeDeferred As Boolean
Private mConfirmFirstGuidePeak As Boolean


' ==========================================================================
' Нелинейное равновесие связанного сечения при заданном силовом винте
' ==========================================================================
' Использует те же геометрические операторы, что и упругий расчёт.
' Каждая проба демпфирования пересчитывает весь остаток. С боковыми
' историями градиент напряжений определяется по двум продольным точкам.
Implements ICoupledEquationSystem
Implements ICoupledDifferenceObserver
Implements ICoupledEquationAcceptance

Private mHybridAbsoluteTolerance As Double, mHybridRelativeTolerance As Double
Private Const JOINT_GRADIENT_ROWS As Long = 4
Private Const JOINT_NORMALIZED_TARGET As Double = 0.75
Private Const JOINT_SCALE_FACTOR As Double = 100#
Private Const AXIAL_ROW_RELATIVE_TOLERANCE As Double = 0.0001
Private Const LAMBDA_BOUND_ROUNDOFF As Double = 0.000000000002
Private mJointReflector() As Double, mJointScales() As Double
Private mJointSphereRadius As Double, mJointSphereWeight As Double, mJointSphereSeed() As Double
Private Const JOINT_SPHERE_TRUST_TARGET As Double = 0.6
Private mJointScalesReady As Boolean
Private mJointPlaneActive As Boolean, mJointGradientBlend As Boolean, mJointGradientFraction As Double
Private mJointNormalize As Boolean, mJointBestUse As Double, mJointBest() As Double
Private mJointSlabActive As Boolean, mJointSlabLower As Double, mJointSlabUpper As Double
Private mJointSlabNormal() As Double, mJointSlabNormalSquare As Double
Private mJointGradientAnchor() As Double, mJointGradientResidual() As Double, mJointGradientTangent() As Double
Private mJointMaterialRows() As Double, mJointMaterialKinematics() As Double
Private mJointMaterialRowCount As Long, mJointConcreteArea As Double, mJointMaterialKinematicsReady As Boolean

Private mNearArcHybrid As CCoupledHybridSolver
Private mNearArcIterationOffset As Long, mNearArcStrictSteps As Long

Private mTestHybridGateCapture As Boolean, mTestHybridGateRecords As Collection
Private mTestPrincipalEventRecords As Collection


Private Const COMPONENT_COUNT As Long = 6
Private Const GAUGE_COUNT As Long = 4
Private Const MIN_FRACTION As Double = 0.0078125
Private Const STEEL_MIN_FRACTION As Double = 0.000244140625 ' Дополнительные пробы силового шага после смены ветви стали.
Private Const MAX_STEEL_FIELD_TANGENTS As Long = 2 ' Ограничивает дорогие разностные сборки одним силовым шагом.
Private Const MIN_PROGRESS As Double = 0.0001
Private Const COMPRESSION_ADVANCE_MIN_USE As Double = 0.0001001
Private Const SMALL_STRAIN_MAX_NORM As Double = 2# ' Локальная поправка завершает состояние вблизи допуска.
Private Const SMALL_STRAIN_RADIUS As Double = 2.5 ' Радиус через силовую невязку в масштабированных столбцах.
Private Const SMALL_STRAIN_FORCE_FRACTION As Double = 0.92 ' Запас до допуска для нелинейной пробы.
Private Const SPATIAL_HALF_STEP As Double = 0.001 ' Полушаг секущей по безразмерной координате z/L.
Private Const GRADIENT_DIFFERENCE_STEP As Double = 0.0000006 ' Амплитуда возмущения максимальной компоненты деформации.
Private Const LOCAL_GRADIENT_DIFFERENCE_STEP As Double = 0.00000000025 ' Амплитуда пробы внутри перехода разностной материальной касательной.
Private Const GRADIENT_TANGENT_CHANGE_RATIO As Double = 0.1 ' Изменение касательной в долях опорного модуля для выбора линеаризации.
Private Const YIELD_TRACE_ITERATIONS As Long = 3
Private Const YIELD_DAMPING_STEPS As Long = 8
Private Const YIELD_ROOT_TOLERANCE As Double = 0.0000001 ' МПа в пробном критерии бетона.
Private Const PRINCIPAL_EVENT_TOLERANCE As Double = 0.000001 ' МПа: общая точка проверяется строже штатного равновесия.
Private Const PEAK_SPECTRAL_CANDIDATES As Long = 4 ' Число ближайших переходов для сравнительной оценки чувствительности.
Private Const YIELD_EVENT_TOLERANCE As Double = 0.000001 ' МПа: численная доводка события без изменения силовой приёмки.
Private Const YIELD_EVENT_HALF_ERROR As Double = 0.005 ' Относительный допуск согласованности состояний материального перехода.
Private Const YIELD_EVENT_RADIUS As Double = 1# ' Исходящая CDP-проба ограничена предыдущим механическим шагом; точка события — четвертью.
Private Const PRINCIPAL_EVENT_RADIUS As Double = 0.25 ' Радиус локальной доводки в долях предыдущего механического приращения.
Private Const SUBSPACE_ITERATIONS As Long = 8 ' Прогноз расходует общий бюджет шага, оставляя итерацию полной системе.
Private Const FORCE_TRUST_ITERATIONS As Long = 12 ' Короткий резерв фиксированной нагрузки не расходует весь бюджет на затухающее уменьшение невязки.
Private Const HYBRID_DIFFERENCE_STEP As Double = 0.000001 ' Относительный шаг производной полной системы в подготовленных координатах.
Private Const HYBRID_STRAIN_SCALE As Double = 0.00001 ' Единичное перемещение численной координаты ограничено этой компонентой деформации.
Private Const HYBRID_AUXILIARY_SCALE As Double = 0.01 ' Масштаб множителей связей и lambda, без изменения их уравнений.
Private Const MATERIAL_RECOVERY_RESERVE As Long = 4 ' Часть общего бюджета для перехода после наблюдённого разностного пересечения.

' Кольцевой буфер читающих силовых уравнений. Строка управления собирается заново.
Private Type TForceTangent
    Field() As Double
    External() As Double
    Residual() As Double
    Resultants() As Double
    Matrix() As Double
    SpectralMask As Long
End Type
Private mForceCache(1 To 48) As TForceTangent
Private mForceResidualCache(1 To 48) As TForceTangent ' Кэш невязок хранится отдельно, чтобы не вытеснять касательные.
Private mForceRevision As Long, mForceCount As Long, mForceNext As Long
Private mForceResidualCount As Long, mForceResidualNext As Long
Private mTestForceHits As Long, mTestForceReads As Long

Private Type TYieldStation
    point As Long
    side As Long
    principalIndex As Long ' 0 — поверхность CDP; 1..3 — главные напряжения прогноза ASD от старшего к младшему.
    FromValue As Double
    ToValue As Double
End Type

Private Type TPeakSpectralEvent
    station As TYieldStation
    fraction As Double
    lowerFraction As Double
    upperFraction As Double
End Type

Private Type TSolveEffort
    iterations As Long
    Evaluations As Long
    gradientBuilds As Long
    localGradientBuilds As Long
    SteelBranchBuilds As Long
    SteelFieldTangents As Long
    materialFailures As Long
    LastFailedPoint As Long
    LastFailedSide As Long
    HybridSteps As Long
    HybridMatrices As Long
    HybridEvaluations As Long
End Type


Private mUseAssembledShearFace As Boolean
Private mPrincipalFaceRevision As Long, mPrincipalFacePoint As Long, mPrincipalFaceSide As Long, mPrincipalFacePrincipal As Long
Private mPrincipalFaceIterations As Long, mPrincipalFaceLambda As Double, mPrincipalFaceRadius As Double, mPrincipalFaceTolerance As Double
Private mPrincipalFaceAbsolute As Double, mPrincipalFaceRelative As Double, mPrincipalFaceDetails As String, mPrincipalFaceEffort As TSolveEffort
Private mPrincipalFaceBase() As Double, mPrincipalFaceDirection() As Double, mPrincipalFaceLastNorm As Double, mPrincipalFacePivot As Double
Private mPrincipalFaceFailure As ESolverFailureCode, mPrincipalFaceMaterialPoint As Long
Private mPrincipalFaceSeed() As Double, mPrincipalFaceAssembled As Boolean

Private mSection As CCoupledElasticState
Private mFieldMetric As CCoupledSpatialMetric
Private mResponse As ICoupledPointResponse
Private mPlusResponse As ICoupledPointResponse, mMinusResponse As ICoupledPointResponse
Private mUseSpatialHistory As Boolean
Private mLastFailedSide As Long ' 0 — центральная точка, +1 и -1 — продольные точки.
Private mSystem As CCoupledLinearSystem
Private mSteelCorrector As CCoupledSteelCorrection
Private mFieldSubspace As CCoupledFieldSubspace
Private mSubspaceChecked As Boolean, mSubspaceRecoveryActive As Boolean
Private mMeta As CResultMeta
Private mAccepted() As Double, mCandidate() As Double, mTrialResultants() As Double
Private mPointStrain(1 To COMPONENT_COUNT) As Double
Private mUseAcceptedPrincipalSeeds As Boolean ' Устанавливается только у решателя повторной попытки ASD.
Private mStress(1 To COMPONENT_COUNT) As Double
Private mTangent(1 To COMPONENT_COUNT, 1 To COMPONENT_COUNT) As Double
Private mPlusTangent(1 To COMPONENT_COUNT, 1 To COMPONENT_COUNT) As Double
Private mMinusTangent(1 To COMPONENT_COUNT, 1 To COMPONENT_COUNT) As Double
Private mGradientTangent(1 To COMPONENT_COUNT, 1 To COMPONENT_COUNT) As Double
Private mSpatialGradient(1 To COMPONENT_COUNT) As Double
Private mSlopeTangent(1 To COMPONENT_COUNT, 1 To COMPONENT_COUNT) As Double
Private mPlusStrain(1 To COMPONENT_COUNT) As Double, mMinusStrain(1 To COMPONENT_COUNT) As Double
Private mPlusStress(1 To COMPONENT_COUNT) As Double, mMinusStress(1 To COMPONENT_COUNT) As Double
Private mMatrix() As Double, mExternal() As Double, mResidual() As Double
Private mDirectProofMatrix As Boolean ' Матрица собрана непосредственно в принятом силовом поле.
Private mCandidateReady As Boolean
Private mYieldRecoveryTried As Boolean, mSameControlRecoveryTried As Boolean
Private mRecoveredControlReady As Boolean
Private mFieldConstraint As ICoupledFieldConstraint
' Численный старт короткой поправки относится только к одной принятой ревизии и одному условию управления.
Private mFieldSeedActive As Boolean, mFieldSeedReady As Boolean
Private mFieldSeedRevision As Long, mFieldSeedConstraint As ICoupledFieldConstraint
Private mFieldSeed() As Double, mFieldSeedLambda As Double, mFieldSeedUse As Double, mFieldSeedInitialUse As Double
Private mScalarControl As ICoupledScalarConstraint ' Действующая нелинейная строка управления только в неизменном гибридном контексте.
Private mSameControlInitialFailure As String
Private mRecoveredProjection() As Double
Private mRecoveredControlUncertainty As Double
Private mConsistentControl As Boolean
Private mRefinedControlTangent As Boolean, mRefinedControlReason As String
Private mUseFullASDRecovery As Boolean
Private mControlActive As Boolean
Private mControlProjection() As Double, mTargetControl As Double
Private mSpatialArcRadius As Double, mSpatialArcMetric() As Double
Private mSpatialArcLoadWeight As Double, mSpatialArcBaseLambda As Double
Private mTensionEquation As CCoupledASDMeanTension
Private mSpatialTensionEquation(-1 To 1) As CCoupledASDMeanTension
Private mSpatialArcMetricReady As Boolean
Private mMinimaxBasis As CCoupledMinimaxBasis
Private mMinimaxAtCorner As Boolean
Private mAllowSufficientMinimax As Boolean
Private mMinimaxSpatialPlanes As Long
Private mArcLoadProjection As Double, mCurrentControlLambda As Double
Private mUseReducedCompressionCorrector As Boolean
Private mBuildCapacityGuide As Boolean, mReuseGuideTangent As Boolean, mReuseOrdinaryTurnTangent As Boolean
Private mWrongControlDirection As Boolean
Private mHasRejectedDirection As Boolean, mRejectedDirection() As Double
Private mAcceptedRevision As Long ' Ревизия всей принятой истории, включая восстановление и сброс.
Private mCommittedFields As Collection, mReplayReuseCount As Long
' Два неизменяемых снимка ускоряют только точный повтор совместимых префиксов трёх станций.
Private Const REPLAY_CHECKPOINT_MINIMUM As Long = 8
Private mReplayCheckpoint(1 To 2) As CCoupledASDHistoryCheckpoint
Private mReplayCheckpointLength(1 To 2) As Long
Private mTestSkipReplayCheckpoint As Boolean
Private mReplayCheckpointSlot As Long, mReplayCheckpointHits As Long, mReplayCheckpointFields As Long
Private mTransitionFrom() As Double, mTransitionTo() As Double, mTransitionRevision As Long
Private mHasTransitionSegment As Boolean, mPrincipalIncomingCandidate As Boolean
Private mPrincipalTransition As CCoupledPrincipalTransition
Private mPrincipalDesignVerified As Boolean
Private mPrincipalDesignField() As Double, mPrincipalDesignResultants() As Double
Private mPrincipalOutgoingCandidate As Boolean, mDepartureRevision As Long
Private mPrincipalDeparture As CCoupledPrincipalTransition
Private mPrincipalTransitionUsedAcceptedSeed As Boolean
Private mAllowLocalPrincipalSeedRecovery As Boolean
Private mPrincipalBaseLoad() As Double, mPrincipalLoadDirection() As Double
Private mMaterialEventDetails As String ' Ограниченная диагностика точных CDP-проб одного события.
Private mBaseLoad() As Double, mLoadDirection() As Double
Private mBaseEquations() As Double, mDirectionEquations() As Double
Private mTrialLambda As Double
Private mDegreeCount As Long, mPointCount As Long, mGaugeStart As Long
Private mRecoverPostPeakReactions As Boolean
Private mIterations As Long, mEvaluations As Long, mMaterialPoint As Long
Private mTestProfileMatrixSeconds As Double, mTestProfileResidualSeconds As Double
Private mTestProfileReplayAcceptedFieldsSeconds As Double, mTestProfileSolveCorrectionSeconds As Double
Private mTestProfileTrialLambdaUncertaintySeconds As Double
Private mTestProfileMatrices As Long, mTestProfileResiduals As Long, mTestProfileReplays As Long
Private mTestTangentReused As Long, mTestTangentFallbacks As Long

Private mMaterialFailures As Long, mLastFailedPoint As Long
Private mGradientBuilds As Long
Private mLocalGradientBuilds As Long
Private mSteelBranchBuilds As Long, mSteelFieldTangents As Long
Private mFieldPredictor As CCoupledFieldPredictor
Private mWallBudget As CCoupledWallBudget
Private mReferenceModulus As Double, mLastNorm As Double, mMinimumPivot As Double
Private mFailureCode As ESolverFailureCode
Private mHybridActive As Boolean, mHybridScalesReady As Boolean
Private mFixedForceEquations As Boolean ' Читающий доверительный контекст без дополнительной неизвестной lambda и управляющей строки.
Private mNearArcAbsoluteTolerance As Double, mNearArcRelativeTolerance As Double, mNearArcRecoveryUsed As Boolean
Private mEquationContext As Long
Private mHybridOriginRevision As Long, mHybridSeed() As Double, mHybridScales() As Double
Private mHybridSteps As Long, mHybridMatrices As Long, mHybridEvaluations As Long
Private mReducedFieldDetails As String
Private mEnvelope As CCoupledEnvelopeEquations, mEnvelopeHalfConfirmed As Boolean, mEnvelopeDetails As String
Private mEnvelopeControl As Boolean, mEnvelopeTarget As Double
Private mEnvelopePairRevision As Long, mEnvelopePairReady As Boolean
Private mEnvelopeBefore As Double, mEnvelopeAfter As Double, mEnvelopePreviousField() As Double
Private mEnvelopePath() As Double, mEnvelopePathCount As Long, mEnvelopePathReady As Boolean

' Подключает сечение и независимую центральную историю. Две отдельные
' боковые истории включают секущий продольный градиент напряжений.
' Модуль в МПа нужен для масштабирования уравнений перемещений.
Friend Sub Initialize(ByVal section As CCoupledElasticState, ByVal response As ICoupledPointResponse, _
        ByVal referenceModulus As Double, Optional ByVal plusSide As ICoupledPointResponse = Nothing, _
        Optional ByVal minusSide As ICoupledPointResponse = Nothing)
    If section Is Nothing Or response Is Nothing Or referenceModulus <= 0# Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Для равновесия требуется подготовленное сечение, материал и положительный модуль."
    If (plusSide Is Nothing) Xor (minusSide Is Nothing) Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Для секущего градиента требуются обе продольные истории."
    If Not plusSide Is Nothing Then
        If (plusSide Is minusSide) Or (plusSide Is response) Or (minusSide Is response) Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Для секущего градиента требуются три независимые материальные истории."
    End If
    mDegreeCount = section.DegreeCount
    mPointCount = section.pointCount
    mUseAssembledShearFace = False
    If mDegreeCount <= GAUGE_COUNT Or mPointCount < 1 Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Геометрические операторы связанного сечения не подготовлены."
    mGaugeStart = mDegreeCount - GAUGE_COUNT + 1
    mForceCount = 0: mForceNext = 0
    mForceResidualCount = 0: mForceResidualNext = 0
    mTestForceHits = 0: mTestForceReads = 0
    Set mSection = section: Set mFieldMetric = Nothing: Set mResponse = response: Set mTensionEquation = Nothing
    Erase mSpatialTensionEquation
    mAllowLocalPrincipalSeedRecovery = False
    mUseReducedCompressionCorrector = False
    mBuildCapacityGuide = False: mReuseGuideTangent = False: mReuseOrdinaryTurnTangent = False
    Set mEnvelope = Nothing
    Set mPlusResponse = plusSide: Set mMinusResponse = minusSide
    mUseSpatialHistory = Not (plusSide Is Nothing)
    Set mSystem = New CCoupledLinearSystem: Set mMeta = New CResultMeta
    Set mFieldSubspace = Nothing: mSubspaceChecked = False: mSubspaceRecoveryActive = False
    Set mSteelCorrector = Nothing
    If mUseSpatialHistory And section.ConcretePointCount < mPointCount Then
        If TypeOf response Is CCoupledReinforcedResponse And TypeOf plusSide Is CCoupledReinforcedResponse And _
                TypeOf minusSide Is CCoupledReinforcedResponse Then
            Dim center As CCoupledReinforcedResponse, positive As CCoupledReinforcedResponse, negative As CCoupledReinforcedResponse
            Set center = response: Set positive = plusSide: Set negative = minusSide
            Set mSteelCorrector = New CCoupledSteelCorrection
            mSteelCorrector.Initialize section, center, positive, negative, SPATIAL_HALF_STEP
        End If
    End If
    mReferenceModulus = referenceModulus
    Set mWallBudget = Nothing: Set mFieldPredictor = Nothing
    mNearArcAbsoluteTolerance = 0#: mNearArcRelativeTolerance = 0#: mNearArcRecoveryUsed = False
    mHybridScalesReady = False: Erase mHybridScales
    mJointScalesReady = False: Erase mJointScales
    mJointMaterialRowCount = 0: mJointMaterialKinematicsReady = False
    Erase mJointMaterialRows: Erase mJointMaterialKinematics
    mSpatialArcRadius = 0#: mSpatialArcMetricReady = False: Erase mSpatialArcMetric
    Set mMinimaxBasis = Nothing
    mCompletionReady = False
    mReplayReuseCount = 0
    Erase mReplayCheckpoint: Erase mReplayCheckpointLength
    mTestSkipReplayCheckpoint = False
    mReplayCheckpointSlot = 1: mReplayCheckpointHits = 0: mReplayCheckpointFields = 0
    ResetHistory
End Sub

' Начинает независимую траекторию. Принятое поле и история других LC здесь не используются.
Friend Sub ResetHistory()
    DiscardFieldSeed
    Set mScalarControl = Nothing
    mFixedForceEquations = False: mHybridActive = False
    mResponse.ClearHistory
    Set mCommittedFields = New Collection
    If mUseSpatialHistory Then
        mPlusResponse.ClearHistory
        mMinusResponse.ClearHistory
    End If
    ReDim mAccepted(1 To mDegreeCount)
    mAcceptedRevision = mAcceptedRevision + 1
    mEnvelopePairReady = False: mEnvelopeControl = False: Erase mEnvelopePreviousField
    mEnvelopePathCount = 0: mEnvelopePathReady = True: Erase mEnvelopePath
    mRefinedControlTangent = False: mRefinedControlReason = vbNullString
    mCandidateReady = False: mCompletionReady = False
    mHasRejectedDirection = False: Erase mRejectedDirection
    mHasTransitionSegment = False: Set mPrincipalTransition = Nothing: mPrincipalIncomingCandidate = False
    Set mPrincipalDeparture = Nothing: mPrincipalOutgoingCandidate = False: mPrincipalDesignVerified = False
    mMeta.Clear
End Sub

' Ищет пробное равновесие от принятого поля или заданного прогноза. Моменты относятся
' к численному началу сечения; силы в Н, моменты в Н·мм.
' Само решение не публикует материальную историю.
Friend Function TryStep(ByVal force As Double, ByVal mx As Double, ByVal my As Double, _
        ByVal torque As Double, ByVal Qx As Double, ByVal Qy As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maxIterations As Long, _
        Optional ByRef initialField As Variant, Optional ByVal retainDirectProof As Boolean = False, _
        Optional ByRef fallbackField As Variant) As Boolean
    Dim load(1 To COMPONENT_COUNT) As Double
    load(1) = force: load(2) = mx: load(3) = my
    load(4) = torque: load(5) = Qx: load(6) = Qy
    mControlActive = False
    mConsistentControl = False
    mArcLoadProjection = 0#
    mSection.LoadEquations force, mx, my, torque, Qx, Qy, mExternal
    TryStep = SolveStep(load, 0#, absoluteTolerance, relativeTolerance, maxIterations, _
        initialField:=initialField, retainDirectProof:=retainDirectProof)
    If Not TryStep Then TryStep = TrySubspaceForceRecovery(load, absoluteTolerance, relativeTolerance, maxIterations, _
        initialField:=initialField, retainDirectProof:=retainDirectProof)
    If Not TryStep And Not IsMissing(fallbackField) Then TryStep = TryAlternativeForceField(load, fallbackField, _
        absoluteTolerance, relativeTolerance, maxIterations, retainDirectProof)
    If Not TryStep Then TryStep = TryForceTrustRecovery(load, absoluteTolerance, relativeTolerance, maxIterations, _
        initialField:=initialField, retainDirectProof:=retainDirectProof)
End Function

' Проверяет сохранённое поле от текущей принятой истории без построения касательной.
' Все материальные точки проходят пробу, а силовые уравнения и связи проверяются штатным допуском.
Friend Function TryCheckForceField(ByRef load() As Double, ByRef field() As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double) As Boolean
    If mHybridActive Or absoluteTolerance <= 0# Or relativeTolerance <= 0# Then Exit Function
    If LBound(load) <> 1 Or UBound(load) <> COMPONENT_COUNT Then Exit Function
    If LBound(field) <> 1 Or UBound(field) <> mDegreeCount Then Exit Function
    ResetSolveState
    mControlActive = False: mConsistentControl = False: mArcLoadProjection = 0#
    mSection.LoadEquations load(1), load(2), load(3), load(4), load(5), load(6), mExternal
    If Not Evaluate(field, False) Then Exit Function
    Dim tolerance As Double: tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    If EquilibriumNorm(load, field) > tolerance Or Not GaugesVerified(tolerance) Then Exit Function
    mCandidate = field
    PublishCandidate 0#
    TryCheckForceField = True
End Function

' Собирает готовое равновесие ASD и его касательную за один проход по трём материальным станциям.
' Пробные поля не принимаются в историю. При недоступной касательной остаётся прежняя проверка.
Friend Function TryRecordedPhaseResponse(ByRef offset() As Double, ByRef direction() As Double, ByRef phase() As Double, _
        ByVal coordinate As Double, ByVal spacing As Double, ByVal factor As Double, ByRef field() As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByRef uncertainty As Double, _
        ByRef actual() As Double) As Boolean
    If mHybridActive Or Not mUseSpatialHistory Or Not HasPrincipalBoundaries Then Exit Function
    If spacing <= 0# Or factor < 0# Then Exit Function
    ResetSolveState
    ConfigureControlledLoad offset, direction
    mControlActive = True: mConsistentControl = False: mArcLoadProjection = 0#: mSpatialArcRadius = 0#
    mControlProjection = phase: mTargetControl = coordinate: Set mFieldConstraint = Nothing
    Dim load(1 To COMPONENT_COUNT) As Double
    SetControlledLoad factor, load
    If Not Evaluate(field, True) Then Exit Function
    Dim tolerance As Double: tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    If Abs(ControlResidual(field)) > GeomMin(absoluteTolerance, 0.1 * spacing * mReferenceModulus) Then Exit Function
    If EquilibriumNorm(load, field) > tolerance Or Not GaugesVerified(tolerance) Then Exit Function
    If GoverningMaterialUse(False) > 1# Then Exit Function
    mCandidate = field: mTrialLambda = factor
    If Not TryEstimateFromTrialEquations(absoluteTolerance, 0#, uncertainty, componentwise:=True) Then Exit Function
    If uncertainty <= 0# Or WallTimeExpired Then Exit Function
    actual = mTrialResultants
    TryRecordedPhaseResponse = True
End Function

' Проверяет другое условие фазы в том же равновесном поле. Приёмку истории и шаг решателя не выполняет.
Friend Function TryRecordedPeakPhaseBound(ByRef offset() As Double, ByRef direction() As Double, ByRef prior() As Double, _
        ByRef field() As Double, ByVal factor As Double, ByVal absolute As Double, ByVal relative As Double, _
        ByVal allowance As Double, ByRef uncertainty As Double) As Boolean
    Const MIN_ALIGNMENT As Double = 0.000001
    Const MIN_WEIGHT_RATIO As Double = 0.000001
    If mHybridActive Or Not mUseSpatialHistory Or Not HasPrincipalBoundaries Or WallTimeExpired Then Exit Function
    If factor <= 0# Or absolute <= 0# Or allowance <= 0# Then Exit Function
    Dim physical As Long, fieldCount As Long, rows As Long, i As Long, j As Long, pass As Long
    Dim width As Double, incoming() As Double, jacobian() As Double, basis() As Double, bands() As Double
    Dim heading() As Double, orientation As Double, alignment As Double, metricIncoming() As Double
    Dim weights() As Double, dual() As Double, normal() As Double, motion() As Double, largest As Double
    Dim candidateError As Double, fits As Boolean, revision As Long, phase As New CCoupledPeakDualPhase
    physical = mGaugeStart - 1: fieldCount = physical - GAUGE_COUNT: rows = physical + COMPONENT_COUNT
    width = SpatialFieldDistance(prior, field): revision = mAcceptedRevision
    If fieldCount <= 0 Or width <= 0# Then Exit Function
    If Not PrepareRecordedPeakJacobian(offset, direction, field, factor, width, absolute, relative, jacobian, bands, basis) Then Exit Function
    If Not phase.TryTangent(jacobian, physical, fieldCount, heading, orientation) Then Exit Function
    ReDim incoming(1 To mDegreeCount), weights(1 To rows)
    For i = 1 To physical: incoming(i) = field(i) - prior(i): Next i
    Call ArcPhysicalSquare(incoming, metricIncoming, True)
    For j = 1 To fieldCount
        For i = 1 To physical: alignment = alignment + heading(j) * basis(i, j) * metricIncoming(i): Next i
    Next j
    If Abs(alignment) < MIN_ALIGNMENT * width ^ 2 Then Exit Function
    If alignment < 0# Then
        For j = 1 To fieldCount: heading(j) = -heading(j): Next j
        orientation = -orientation
    End If
    For i = 1 To rows: weights(i) = 1#: Next i
    For pass = 1 To 3
        If WallTimeExpired Then Exit For
        If Not phase.TryNormal(jacobian, bands, weights, heading, orientation, mWallBudget, dual, normal) Then Exit For
        ReDim motion(1 To mDegreeCount)
        For j = 1 To fieldCount
            For i = 1 To physical: motion(i) = motion(i) + normal(j) * basis(i, j): Next i
        Next j
        fits = CheckRecordedPeakPhase(offset, direction, field, factor, incoming, motion, width, absolute, relative, allowance, candidateError)
        If mAcceptedRevision <> revision Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Проверка фазовой плоскости изменила принятую историю материала."
        DiscardStep
        If fits Then
            uncertainty = candidateError: TryRecordedPeakPhaseBound = True
            Exit Function
        End If
        largest = 0#
        For i = 1 To rows: largest = GeomMax(largest, Abs(dual(i))): Next i
        If largest <= 0# Then Exit For
        For i = 1 To rows: weights(i) = Sqr(GeomMax(MIN_WEIGHT_RATIO, Abs(dual(i)) / largest)): Next i
    Next pass
End Function

' Собирает слабые строки и шесть силовых проекций в тех же координатах без изменения предыстории.
Private Function PrepareRecordedPeakJacobian(ByRef offset() As Double, ByRef direction() As Double, ByRef field() As Double, _
        ByVal factor As Double, ByVal width As Double, ByVal absolute As Double, ByVal relative As Double, _
        ByRef jacobian() As Double, ByRef bands() As Double, ByRef basis() As Double) As Boolean
    Dim physical As Long, variables As Long, rows As Long, i As Long, j As Long, k As Long, tolerance As Double
    Dim load(1 To COMPONENT_COUNT) As Double, direct(1 To COMPONENT_COUNT) As Double
    Dim matrix() As Double, reduced() As Double, fieldScales() As Double, resultants() As Double, kin As New CCoupledMinimaxBasis
    physical = mGaugeStart - 1: variables = physical + 1: rows = physical + COMPONENT_COUNT
    DiscardStep
    ReDim mControlProjection(1 To mDegreeCount), fieldScales(1 To mDegreeCount)
    ConfigureControlledLoad offset, direction
    mControlActive = False: mArcLoadProjection = 0#: mSpatialArcRadius = 0#: Set mFieldConstraint = Nothing
    SetControlledLoad factor, load
    If Not Evaluate(field, True, recordTrial:=False, consistentBranch:=True, refinedBranch:=True, forceEquationsOnly:=True) Then Exit Function
    tolerance = EquilibriumTolerance(absolute, relative)
    If EquilibriumNorm(load, field) > tolerance Or Not GaugesVerified(tolerance) Then Exit Function
    mTrialLambda = factor
    If Not ReadTerminalResultantResiduals(direct, resultants) Then Exit Function
    BuildControlledMatrix matrix, mDegreeCount + 1, field
    For i = 1 To mDegreeCount: fieldScales(i) = 1#: Next i
    PrepareSpatialArcMetric
    If Not kin.Prepare(physical, GAUGE_COUNT, matrix, mSpatialArcMetric, fieldScales) Then Exit Function
    kin.Reduce matrix, width, reduced
    kin.CopyFieldLoadProjection width, basis
    ReDim jacobian(1 To rows, 1 To variables), bands(1 To rows)
    For i = 1 To physical
        bands(i) = GeomMax(absolute, Abs(mResidual(i)))
        For j = 1 To variables
            jacobian(i, j) = reduced(j, i)
            For k = 1 To COMPONENT_COUNT
                jacobian(physical + k, j) = jacobian(physical + k, j) + resultants(i, k) * reduced(j, i)
            Next k
        Next j
    Next i
    For k = 1 To COMPONENT_COUNT: bands(physical + k) = GeomMax(absolute, Abs(direct(k))): Next k
    PrepareRecordedPeakJacobian = True
End Function

' Пригодность фазовой оценки проверяется исходными уравнениями без единой корректирующей итерации.
Private Function CheckRecordedPeakPhase(ByRef offset() As Double, ByRef direction() As Double, ByRef field() As Double, _
        ByVal factor As Double, ByRef incoming() As Double, ByRef motion() As Double, ByVal width As Double, _
        ByVal absolute As Double, ByVal relative As Double, ByVal allowance As Double, ByRef candidateError As Double) As Boolean
    Dim length As Double, coordinate As Double, phaseWidth As Double, reached As Double, i As Long
    Dim projection() As Double, prediction() As Double
    length = Sqr(ArcPhysicalSquare(motion, projection, True))
    If length <= 0# Then Exit Function
    For i = 1 To mGaugeStart - 1
        projection(i) = projection(i) / length
        coordinate = coordinate + projection(i) * field(i)
        phaseWidth = phaseWidth + projection(i) * incoming(i)
    Next i
    If Abs(phaseWidth) < 0.000001 * width Then Exit Function
    prediction = field
    If Not TryGuidedEquilibrium(offset, direction, projection, coordinate, factor, reached, prediction, Abs(phaseWidth), _
            absolute, relative, 0, checkSeed:=True, refinedControl:=True) Then Exit Function
    If reached <> factor Then Exit Function
    For i = 1 To mDegreeCount
        If mCandidate(i) <> field(i) Then Exit Function
    Next i
    If CandidateEquilibriumUse(absolute, relative) > 1# Or GoverningMaterialUse(False) > 1# Then Exit Function
    If Not TrialLambdaUncertainty(absolute, 0#, candidateError, componentwise:=True, projectedAllowance:=allowance) Then Exit Function
    CheckRecordedPeakPhase = (candidateError > 0# And candidateError <= allowance)
End Function

' Уточняет опору при том же lambda, фазе и предыстории; основная ветвь не меняется.
Friend Function TryRefineRecordedPhaseSupport(ByRef origin() As Double, ByVal factor As Double, _
        ByVal width As Double, ByVal absolute As Double, ByVal relative As Double, _
        ByRef estimate As Double) As Boolean
    If mHybridActive Or Not mControlActive Or width <= 0# Or factor <= 0# Then Exit Function
    If Not PrepareHybridScales() Then Exit Function
    Dim solution() As Double, field() As Double, reached As Double, i As Long
    Dim number As Long, source As String, description As String
    ReDim mHybridSeed(1 To mDegreeCount + 1)
    For i = 1 To mDegreeCount: mHybridSeed(i) = origin(i): Next i
    mHybridSeed(mDegreeCount + 1) = factor: mHybridOriginRevision = mAcceptedRevision
    mHybridAbsoluteTolerance = absolute: mHybridRelativeTolerance = relative
    On Error GoTo Failed
    ActivateHybridContext
    If TryShearChordCorrection(solution, 6, 0.5 * width, goal:=0.003, fixedLoad:=True) Then
        ReadEquationField solution, field, reached
        If reached = factor Then
            If VerifyDropEquilibrium(field, factor, width, absolute, relative, estimate) Then
                TryRefineRecordedPhaseSupport = Not WallTimeExpired
            End If
        End If
    End If
    mHybridActive = False
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    mHybridActive = False
    Err.Raise number, source, description
End Function

' Повторяет неудачную силовую пробу с независимым прогнозом только за оставшиеся итерации.
' Прогноз меняет начальное поле; нагрузка, принятая история и критерии равновесия сохраняются.
Private Function TryAlternativeForceField(ByRef load() As Double, ByRef prediction As Variant, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maxIterations As Long, _
        ByVal retainDirectProof As Boolean) As Boolean
    If mCandidateReady Or mMeta.InternalStatus <> rsNumericalFailure Then Exit Function
    If mMeta.ResultCode <> rcNumericalFailure And mMeta.ResultCode <> rcSingularTangent Then Exit Function
    Dim remaining As Long: remaining = maxIterations - mIterations
    If remaining < 1 Then Exit Function
    Dim beforeRetry As TSolveEffort, original As CResultMeta
    ReadSolveEffort beforeRetry: Set original = mMeta.clone
    TryAlternativeForceField = SolveStep(load, 0#, absoluteTolerance, relativeTolerance, remaining, _
        initialField:=prediction, retainDirectProof:=retainDirectProof)
    If Not TryAlternativeForceField Then TryAlternativeForceField = TrySubspaceForceRecovery(load, _
        absoluteTolerance, relativeTolerance, remaining, initialField:=prediction, retainDirectProof:=retainDirectProof)
    AddSolveEffort beforeRetry
    Dim details As String
    If TryAlternativeForceField Then details = "подтверждён межузловой прогноз" Else details = "межузловой прогноз не принят"
    mMeta.diagnosticDetails = DiagnosticSummary() & "; " & details & " | Исходная силовая проба: " & original.diagnosticDetails
End Function

' Повторяет неудачную силовую пробу существующим QR-алгоритмом доверительной области.
' Все шесть нагрузок, материал и его принятая история неизменны; резерв входит в общий бюджет и не принимает материал.
Private Function TryForceTrustRecovery(ByRef load() As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal maxIterations As Long, Optional ByRef initialField As Variant, _
        Optional ByVal retainDirectProof As Boolean = False) As Boolean
    If mControlActive Or mCandidateReady Or mHybridActive Or Not SupportsHybridRecovery Then Exit Function
    If mMeta.InternalStatus <> rsNumericalFailure Then Exit Function
    If mMeta.ResultCode <> rcNumericalFailure And mMeta.ResultCode <> rcSingularTangent Then Exit Function
    Dim remaining As Long: remaining = GeomMin(FORCE_TRUST_ITERATIONS, maxIterations - mIterations)
    If remaining < 1 Then Exit Function
    Dim seed() As Double
    If IsMissing(initialField) Then seed = mAccepted Else seed = initialField
    If LBound(seed) <> 1 Or UBound(seed) <> mDegreeCount Then Exit Function
    If Not PrepareHybridScales() Then Exit Function
    Dim original As CResultMeta: Set original = mMeta.clone
    Dim effort As TSolveEffort: ReadSolveEffort effort
    Dim oldResidual() As Double, oldMatrix() As Double, oldForces() As Double
    oldResidual = mResidual: oldMatrix = mMatrix: oldForces = mTrialResultants
    Dim oldNorm As Double, oldPivot As Double, oldCode As ESolverFailureCode, oldPoint As Long
    oldNorm = mLastNorm: oldPivot = mMinimumPivot: oldCode = mFailureCode
    oldPoint = mMaterialPoint
    Dim hybrid As New CCoupledHybridSolver, equations As ICoupledEquationSystem, acceptance As ICoupledEquationAcceptance
    Dim coordinates() As Double, solution() As Double, field() As Double, factor As Double, i As Long, solved As Boolean
    Dim number As Long, origin As String, reason As String, details As String
    On Error GoTo Failed
    Set mNearArcHybrid = Nothing
    ReDim mBaseLoad(1 To COMPONENT_COUNT): ReDim mLoadDirection(1 To COMPONENT_COUNT)
    For i = 1 To COMPONENT_COUNT: mBaseLoad(i) = load(i): Next i
    mHybridSeed = seed: mHybridOriginRevision = mAcceptedRevision
    mHybridAbsoluteTolerance = absoluteTolerance: mHybridRelativeTolerance = relativeTolerance
    mFixedForceEquations = True: ActivateHybridContext
    Set equations = Me: Set acceptance = Me
    ReDim coordinates(1 To mDegreeCount)
    solved = hybrid.TrySolveLeastSquaresTrust(equations, coordinates, (2 * mDegreeCount + 2) * (remaining + 1), _
        remaining, EquilibriumTolerance(absoluteTolerance, relativeTolerance), solution, relativeDifferenceStep:=0#, acceptance:=acceptance)
    If solved And hybrid.HasBestPoint Then
        ReadEquationField solution, field, factor
        If Evaluate(field, retainDirectProof) Then
            If EquilibriumNorm(load, field) <= EquilibriumTolerance(absoluteTolerance, relativeTolerance) And _
                    GaugesVerified(EquilibriumTolerance(absoluteTolerance, relativeTolerance)) Then
                mCandidate = field: PublishCandidate 0#
                mDirectProofMatrix = retainDirectProof
                TryForceTrustRecovery = True
            End If
        End If
    End If
Finished:
    On Error GoTo 0
    mIterations = effort.iterations + hybrid.steps: mHybridSteps = effort.HybridSteps + hybrid.steps
    mHybridMatrices = effort.HybridMatrices + hybrid.JacobianCalls
    mHybridEvaluations = effort.HybridEvaluations + hybrid.FunctionCalls
    details = "; силовой доверительный резерв: поправок " & CStr(hybrid.steps) & "; код " & CStr(hybrid.StopCode) & _
        "; лучшая невязка, МПа: " & CStr(hybrid.BestResidual)
    mFixedForceEquations = False: mHybridActive = False
    If Not TryForceTrustRecovery Then
        Set mMeta = original
        mResidual = oldResidual: mMatrix = oldMatrix: mTrialResultants = oldForces
        mLastNorm = oldNorm: mMinimumPivot = oldPivot: mFailureCode = oldCode: mMaterialPoint = oldPoint
        mCandidateReady = False
    End If
    If TryForceTrustRecovery Then
        mMeta.diagnosticDetails = DiagnosticSummary() & details & " | Исходная силовая проба: " & original.diagnosticDetails
    Else
        mMeta.diagnosticDetails = original.diagnosticDetails & details
    End If
    If number <> 0 Then Err.Raise number, origin, reason
    Exit Function
Failed:
    number = Err.number: origin = Err.source: reason = Err.description
    Resume Finished
End Function

' Сообщает, доступна ли согласованная касательная для пространственной истории материалов.
Friend Property Get UsesSpatialHistory() As Boolean
    UsesSpatialHistory = mUseSpatialHistory
End Property

' Возвращает число механических координат поля перед множителями связей.
Friend Property Get PhysicalDegreeCount() As Long
    PhysicalDegreeCount = mGaugeStart - 1
End Property

' Решает равновесие при управлении одной линейной мерой деформации.
' Множитель нагрузки определяется вместе с полем и возвращается только
' для сошедшейся пробы. Материал остаётся в принятом ранее состоянии.
' После смены пространственной меры можно разрешить малую поправку CDP;
' полный разностный резерв включается явно после исчерпания деления шага.
' Оба резерва не применяются к псевдодуге и не меняют допуск принятия.
' conditionHybridRecovery включает нормирование столбцов явно выбранного резерва; касательная обновляется штатной гибридной схемой.
' allowRefinedRestart разрешает повтор исходного прогноза для подтверждённой исходящей материальной меры.
' allowGuideRecovery проверяет вычисляемый прогноз до полного разностного резерва; владелец учитывает guideProbes в общем бюджете.
Friend Function TryDeformationStep(ByRef baseLoad() As Double, ByRef direction() As Double, _
        ByRef controlProjection() As Double, ByVal targetControl As Double, ByVal initialLambda As Double, _
        ByRef trialLambda As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal maxIterations As Long, Optional ByVal recoverYieldControl As Boolean = False, _
        Optional ByVal consistentControl As Boolean = False, Optional ByVal recoverSameControl As Boolean = False, _
        Optional ByRef initialField As Variant, Optional ByVal loadProjection As Double = 0#, _
        Optional ByVal allowSmallCorrection As Boolean = False, Optional ByVal allowHybridRecovery As Boolean = False, _
        Optional ByVal conditionHybridRecovery As Boolean = False, Optional ByVal referenceLambda As Double = 0#, _
        Optional ByVal allowRefinedRestart As Boolean = False, Optional ByVal allowGuideRecovery As Boolean = False, _
        Optional ByVal guideReferenceLambda As Double = 0#, Optional ByRef guideProbes As Long = 0, _
        Optional ByRef guideReturnSucceeded As Boolean = False, Optional ByVal recoveryAbsoluteTolerance As Double = 0#, _
        Optional ByVal recoveryRelativeTolerance As Double = 0#, _
        Optional ByVal spatialArcRadius As Double = 0#, Optional ByVal assembledPowell As Boolean = False, Optional ByVal fieldConstraint As ICoupledFieldConstraint = Nothing, _
        Optional ByVal spatialArcLoadWeight As Double = 0#, Optional ByVal spatialArcBaseLambda As Double = 0#) As Boolean
    On Error GoTo Failed
    mSpatialArcRadius = 0#
    If Not IsFiniteDouble(spatialArcLoadWeight) Or spatialArcLoadWeight < 0# Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Масштаб изменения нагрузки на дуге должен быть конечным и неотрицательным."
    If spatialArcLoadWeight > 0# Then
        If spatialArcRadius <= 0# Or Not IsFiniteDouble(spatialArcBaseLambda) Or spatialArcBaseLambda <= 0# Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Для совместной дуги задайте положительные радиус и принятый множитель."
    End If
    mSpatialArcLoadWeight = spatialArcLoadWeight: mSpatialArcBaseLambda = spatialArcBaseLambda
    mNearArcAbsoluteTolerance = 0#: mNearArcRelativeTolerance = 0#: mNearArcRecoveryUsed = False
    If recoveryAbsoluteTolerance <> recoveryAbsoluteTolerance Or recoveryRelativeTolerance <> recoveryRelativeTolerance Or _
            recoveryAbsoluteTolerance < 0# Or recoveryRelativeTolerance < 0# Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Дополнительный допуск пространственной пробы должен быть определённым и неотрицательным."
    If recoveryAbsoluteTolerance > 0# Or recoveryRelativeTolerance > 0# Then
        If recoveryAbsoluteTolerance < absoluteTolerance Or recoveryRelativeTolerance < relativeTolerance Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Дополнительная приёмка не может ужесточать исходный допуск."
        If Not mUseSpatialHistory Or Not HasPrincipalBoundaries Or loadProjection <> 0# Or recoverYieldControl Or _
                recoverSameControl Or allowGuideRecovery Or allowRefinedRestart Or referenceLambda <> 0# Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Дополнительная приёмка предназначена только для прямой пространственной меры ASD."
        mNearArcAbsoluteTolerance = recoveryAbsoluteTolerance: mNearArcRelativeTolerance = recoveryRelativeTolerance
    End If
    guideProbes = 0: guideReturnSucceeded = False
    If LBound(baseLoad) <> 1 Or UBound(baseLoad) <> COMPONENT_COUNT Or _
            LBound(direction) <> 1 Or UBound(direction) <> COMPONENT_COUNT Or _
            LBound(controlProjection) <> 1 Or UBound(controlProjection) <> mDegreeCount Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Размер траектории или меры управляемой деформации не совпадает с решателем."
    Dim i As Long, hasDirection As Boolean, hasControl As Boolean
    For i = 1 To COMPONENT_COUNT
        If direction(i) <> 0# Then hasDirection = True
    Next i
    For i = 1 To mGaugeStart - 1
        If controlProjection(i) <> 0# Then hasControl = True
    Next i
    If Not hasDirection Or Not hasControl Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Для управления деформацией задайте ненулевую нагрузку и меру деформации."
    If loadProjection <> 0# And (recoverYieldControl Or recoverSameControl) Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Псевдодуга не использует восстановление со сменой ветви."
    If Not IsFiniteDouble(spatialArcRadius) Or spatialArcRadius < 0# Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Радиус пространственного шага должен быть конечным и неотрицательным."
    If spatialArcRadius > 0# Then
        If Not mUseSpatialHistory Or IsMissing(initialField) Or loadProjection <> 0# Or _
                recoverYieldControl Or recoverSameControl Or allowGuideRecovery Or allowRefinedRestart Or _
                recoveryAbsoluteTolerance > 0# Or recoveryRelativeTolerance > 0# Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Дуговой шаг требует принятой пространственной истории и явного прогноза поля."
        PrepareSpatialArcMetric
        mSpatialArcRadius = spatialArcRadius
    End If
    ConfigureControlledLoad baseLoad, direction
    mArcLoadProjection = loadProjection
    mControlProjection = controlProjection: mTargetControl = targetControl
    mControlActive = True
    mConsistentControl = consistentControl And mUseSpatialHistory
    Dim load(1 To COMPONENT_COUNT) As Double
    If Not fieldConstraint Is Nothing Then
        If spatialArcRadius <> 0# Or loadProjection <> 0# Or recoverYieldControl Or recoverSameControl Or allowGuideRecovery Or allowRefinedRestart Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Для нелинейной координаты требуется один способ управления шагом."
    End If
    Set mFieldConstraint = fieldConstraint
    TryDeformationStep = SolveStep(load, initialLambda, absoluteTolerance, relativeTolerance, maxIterations, _
        recoverYieldControl, initialField:=initialField, recoverSameControl:=recoverSameControl, _
        allowSmallCorrection:=(allowSmallCorrection And mUseSpatialHistory And Not HasPrincipalBoundaries And loadProjection = 0#), _
        allowHybridRecovery:=allowHybridRecovery, conditionHybridRecovery:=conditionHybridRecovery, referenceLambda:=referenceLambda, _
        allowRefinedRestart:=allowRefinedRestart, allowGuideRecovery:=allowGuideRecovery, guideReferenceLambda:=guideReferenceLambda, _
        guideProbes:=guideProbes, guideReturnSucceeded:=guideReturnSucceeded, assembledPowell:=assembledPowell)
    If TryDeformationStep And Not mFieldConstraint Is Nothing Then RetainFieldConstraintLinearization
    Set mFieldConstraint = Nothing
    If TryDeformationStep And mSpatialArcRadius > 0# Then TryDeformationStep = RetainSpatialArcLinearization()
    If TryDeformationStep Then trialLambda = mTrialLambda Else mNearArcRecoveryUsed = False
    mSpatialArcRadius = 0#
    mNearArcAbsoluteTolerance = 0#: mNearArcRelativeTolerance = 0#
    Exit Function
Failed:
    Dim nearFailureNumber As Long, nearFailureSource As String, nearFailureDescription As String
    nearFailureNumber = Err.number: nearFailureSource = Err.source: nearFailureDescription = Err.description
    Set mFieldConstraint = Nothing
    mSpatialArcRadius = 0#
    mNearArcAbsoluteTolerance = 0#: mNearArcRelativeTolerance = 0#: mNearArcRecoveryUsed = False
    Err.Raise nearFailureNumber, nearFailureSource, nearFailureDescription
End Function

' Готовит неизменную и масштабируемую части одной траектории для линейной либо материальной меры.
Private Sub ConfigureControlledLoad(ByRef baseLoad() As Double, ByRef direction() As Double)
    mBaseLoad = baseLoad: mLoadDirection = direction
    mSection.LoadEquations baseLoad(1), baseLoad(2), baseLoad(3), baseLoad(4), baseLoad(5), baseLoad(6), mBaseEquations
    mSection.LoadEquations direction(1), direction(2), direction(3), direction(4), direction(5), direction(6), mDirectionEquations
    ReDim mExternal(1 To mDegreeCount)
End Sub

' Вычисляет направляющее равновесие большим шагом и возвращается к исходной линейной цели после численного отказа CDP.
' Исходная проба, направляющая и возврат делят maxIterations; обе дополнительные пробы сообщаются владельцу общего бюджета.
' Принятие материала не выполняется. Знаковые границы ASD, псевдодуга и замена исходной меры этим резервом не обрабатываются.
Friend Function TryRecoverDeformationByGuide(ByRef prediction As Variant, ByVal predictionLambda As Double, _
        ByVal acceptedLambda As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal maxIterations As Long, ByRef trialLambda As Double, ByRef extraProbes As Long) As Boolean
    extraProbes = 0
    If mCandidateReady Or mHybridActive Or Not mControlActive Or mArcLoadProjection <> 0# Then Exit Function
    If Not mUseSpatialHistory Or Not SupportsHybridRecovery Or mEnvelopeControl Then Exit Function
    If mMeta.InternalStatus <> rsNumericalFailure Then Exit Function
    If mMeta.ResultCode <> rcNumericalFailure And mMeta.ResultCode <> rcSingularTangent Then Exit Function
    If maxIterations - mIterations < 2 Or Not IsArray(prediction) Then Exit Function
    If LBound(prediction) <> 1 Or UBound(prediction) <> mDegreeCount Then Exit Function

    Dim originalProjection() As Double, originalTarget As Double, origin As Double, i As Long
    originalProjection = mControlProjection: originalTarget = mTargetControl
    For i = 1 To mGaugeStart - 1: origin = origin + originalProjection(i) * mAccepted(i): Next i
    If originalTarget = origin Then Exit Function
    Dim revision As Long: revision = mAcceptedRevision
    Dim initialEffort As TSolveEffort, guideEffort As TSolveEffort
    ReadSolveEffort initialEffort
    Dim originalMeta As CResultMeta: Set originalMeta = mMeta.clone
    Dim base() As Double, direction() As Double, external() As Double, residual() As Double, resultants() As Double, matrix() As Double
    base = mBaseLoad: direction = mLoadDirection
    external = mExternal: residual = mResidual: resultants = mTrialResultants: matrix = mMatrix
    Dim originalFactor As Double, norm As Double, pivot As Double, failureCode As ESolverFailureCode
    originalFactor = mCurrentControlLambda: norm = mLastNorm: pivot = mMinimumPivot: failureCode = mFailureCode
    Dim materialPoint As Long, lastPoint As Long, lastSide As Long
    materialPoint = mMaterialPoint: lastPoint = mLastFailedPoint: lastSide = mLastFailedSide
    Dim wasConsistent As Boolean, wasRefined As Boolean, refinedReason As String, wasWrong As Boolean
    wasConsistent = mConsistentControl: wasRefined = mRefinedControlTangent: refinedReason = mRefinedControlReason
    wasWrong = mWrongControlDirection
    Dim hadRejected As Boolean, rejected() As Double, triedYield As Boolean, triedSame As Boolean
    hadRejected = mHasRejectedDirection: If hadRejected Then rejected = mRejectedDirection
    triedYield = mYieldRecoveryTried: triedSame = mSameControlRecoveryTried

    Dim seed As Variant, field() As Double, actual() As Double, guideTarget As Double, guideFactor As Double, factor As Double, returnedFactor As Double
    Dim solved As Boolean, label As String, phaseDetails As String, guideIterations As Long, returnIterations As Long, guideBudget As Long
    Dim errorNumber As Long, errorSource As String, errorText As String
    On Error GoTo InterruptedGuide
    seed = mAccepted
    For i = 1 To mGaugeStart - 1: seed(i) = mAccepted(i) + 2# * (prediction(i) - mAccepted(i)): Next i
    guideTarget = origin + 2# * (originalTarget - origin) ' Удвоение задаёт численную направляющую точку, а не новый физический предел.
    factor = acceptedLambda + 2# * (predictionLambda - acceptedLambda)
    guideBudget = (maxIterations - initialEffort.iterations) \ 2 ' Не более половины остатка отводится непринятой направляющей точке; оставшиеся поправки сохраняются для возврата.
    label = "направляющее равновесие": extraProbes = 1
    solved = TryDeformationStep(base, direction, originalProjection, guideTarget, factor, guideFactor, _
        absoluteTolerance, relativeTolerance, guideBudget, consistentControl:=True, initialField:=seed, _
        allowSmallCorrection:=True, allowHybridRecovery:=True, conditionHybridRecovery:=True, referenceLambda:=acceptedLambda, allowRefinedRestart:=True)
    If Not solved Then GoTo RejectGuide
    If mRecoveredControlReady Or guideFactor <= 0# Then label = "неподходящее направляющее равновесие": GoTo RejectGuide
    If mAcceptedRevision <> revision Then Err.Raise 5, "CCoupledNewtonSolver", "Направляющая проба изменила принятую историю."
    If maxIterations - initialEffort.iterations - mIterations < 1 Then label = "недостаточно итераций для возврата": GoTo RejectGuide
    copyTrial field, actual
    ReadSolveEffort guideEffort: guideIterations = guideEffort.iterations
    DiscardStep
    seed = mAccepted
    For i = 1 To mGaugeStart - 1: seed(i) = mAccepted(i) + 0.5 * (field(i) - mAccepted(i)): Next i
    factor = acceptedLambda + 0.5 * (guideFactor - acceptedLambda) ' Интерполяция вычисленного корня сохраняет исходную цель линейной меры и множители связей.
    label = "возврат к исходной цели": extraProbes = 2
    solved = TryDeformationStep(base, direction, originalProjection, originalTarget, factor, returnedFactor, _
        absoluteTolerance, relativeTolerance, maxIterations - initialEffort.iterations - guideEffort.iterations, _
        consistentControl:=True, initialField:=seed, allowSmallCorrection:=True, allowHybridRecovery:=True, _
        conditionHybridRecovery:=True, referenceLambda:=acceptedLambda, allowRefinedRestart:=True)
    If Not solved Then GoTo RejectGuide
    If mRecoveredControlReady Or returnedFactor <= 0# Then label = "возврат не подтвердил исходную положительную траекторию": GoTo RejectGuide
    If mAcceptedRevision <> revision Then Err.Raise 5, "CCoupledNewtonSolver", "Возврат к исходной цели изменил принятую историю."
    phaseDetails = mMeta.diagnosticDetails
    trialLambda = returnedFactor
    TryRecoverDeformationByGuide = True
    GoTo CountGuide

RejectGuide:
    phaseDetails = mMeta.diagnosticDetails
    DiscardStep
    mControlProjection = originalProjection: mTargetControl = originalTarget: mArcLoadProjection = 0#
    mCurrentControlLambda = originalFactor
    mExternal = external: mResidual = residual: mTrialResultants = resultants: mMatrix = matrix
    mConsistentControl = wasConsistent: mRefinedControlTangent = wasRefined: mRefinedControlReason = refinedReason
    mWrongControlDirection = wasWrong: mHasRejectedDirection = hadRejected
    If hadRejected Then mRejectedDirection = rejected Else Erase mRejectedDirection
    mYieldRecoveryTried = triedYield: mSameControlRecoveryTried = triedSame
    mRecoveredControlReady = False: mRecoveredControlUncertainty = 0#: Erase mRecoveredProjection
    If solved Or mMeta.InternalStatus = rsNumericalFailure Then
        Set mMeta = originalMeta
        mLastNorm = norm: mMinimumPivot = pivot: mFailureCode = failureCode
        mMaterialPoint = materialPoint: mLastFailedPoint = lastPoint: mLastFailedSide = lastSide
    End If
CountGuide:
    If extraProbes = 1 Then
        guideIterations = mIterations
    ElseIf extraProbes = 2 Then
        returnIterations = mIterations
        AddSolveEffort guideEffort
    End If
    If extraProbes > 0 Then AddSolveEffort initialEffort
    mYieldRecoveryTried = triedYield Or mYieldRecoveryTried
    mSameControlRecoveryTried = triedSame Or mSameControlRecoveryTried
    mMeta.diagnosticDetails = DiagnosticSummary() & "; направляющих проб и возвратов: " & CStr(extraProbes) & _
        "; итерации исходной / направляющей / возврата: " & CStr(initialEffort.iterations) & " / " & _
        CStr(guideIterations) & " / " & CStr(returnIterations) & "; общий лимит: " & CStr(maxIterations) & _
        "; последняя проба: " & label & " | Исходный отказ: " & originalMeta.diagnosticDetails
    If Len(phaseDetails) > 0 Then mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | Проверка: " & phaseDetails
    If errorNumber <> 0 Then
        On Error GoTo 0
        Err.Raise errorNumber, errorSource, errorText
    End If
    Exit Function
InterruptedGuide:
    errorNumber = Err.number: errorSource = Err.source: errorText = Err.description
    Resume RejectGuide
End Function

' Проверяет короткую псевдодугу после измеренного расхождения касательной.
' Обе пробы используют принятую историю. Публикуется только проба при исходной мере.
Friend Function TryRecoverDeformationByArc(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal acceptedLambda As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal maxIterations As Long, ByRef trialLambda As Double, ByRef extraProbes As Long) As Boolean
    extraProbes = 0
    If mCandidateReady Or Not mControlActive Or Not mUseSpatialHistory Or mConsistentControl Then Exit Function
    If mYieldRecoveryTried Or mSameControlRecoveryTried Or Not mWrongControlDirection Then Exit Function
    If mMeta.InternalStatus <> rsNumericalFailure Or mMeta.ResultCode <> rcNumericalFailure Then Exit Function
    If maxIterations - mIterations <= 1 Then Exit Function

    Dim projection() As Double, predicted() As Double
    Dim target As Double, loadProjection As Double, loadMetric As Double, radius As Double, factor As Double
    If Not PrepareArcMeasure(fields, trace, acceptedLambda, projection, predicted, target, _
            loadProjection, loadMetric, radius, factor) Then Exit Function

    Dim originalMeta As CResultMeta, originalProjection() As Double, originalTarget As Double
    Dim base() As Double, direction() As Double, external() As Double, residual() As Double
    Dim originalResultants() As Double, resultants() As Double, matrix() As Double, field() As Double
    Dim originalFactor As Double, norm As Double, pivot As Double, failureCode As ESolverFailureCode
    Dim materialPoint As Long, lastPoint As Long, lastSide As Long
    Set originalMeta = mMeta.clone
    originalProjection = mControlProjection: originalTarget = mTargetControl
    base = mBaseLoad: direction = mLoadDirection
    external = mExternal: residual = mResidual: originalResultants = mTrialResultants: matrix = mMatrix
    originalFactor = mCurrentControlLambda
    norm = mLastNorm: pivot = mMinimumPivot: failureCode = mFailureCode
    materialPoint = mMaterialPoint: lastPoint = mLastFailedPoint: lastSide = mLastFailedSide

    Dim initialIterations As Long, initialEvaluations As Long, materialFailures As Long
    Dim gradientBuilds As Long, localGradientBuilds As Long, guideIterations As Long, guideEvaluations As Long
    initialIterations = mIterations: initialEvaluations = mEvaluations: materialFailures = mMaterialFailures
    gradientBuilds = mGradientBuilds: localGradientBuilds = mLocalGradientBuilds
    Dim seed As Variant, guideFactor As Double, solved As Boolean, label As String, phaseDetails As String
    Dim errorNumber As Long, errorSource As String, errorText As String
    label = "псевдодуга"
    seed = predicted
    On Error GoTo InterruptedArc
    extraProbes = 1
    solved = TryDeformationStep(base, direction, projection, target, factor, guideFactor, _
        absoluteTolerance, relativeTolerance, maxIterations - initialIterations, initialField:=seed, loadProjection:=loadProjection)
    If Not solved Then GoTo RejectArc
    copyTrial field, resultants
    If Not ArcFieldIsLocal(projection, loadProjection, loadMetric, radius, field, acceptedLambda, guideFactor) Then
        label = label & " вне локальной окрестности"
        GoTo RejectArc
    End If
    If maxIterations - initialIterations - mIterations < 1 Then
        label = label & " исчерпала остаток итераций"
        GoTo RejectArc
    End If

    guideIterations = mIterations: guideEvaluations = mEvaluations
    materialFailures = materialFailures + mMaterialFailures
    gradientBuilds = gradientBuilds + mGradientBuilds: localGradientBuilds = localGradientBuilds + mLocalGradientBuilds
    DiscardStep ' Боковые и центральная истории остаются в одном исходном принятом поле.
    seed = field: label = "повтор при исходной мере"
    extraProbes = 2
    solved = TryDeformationStep(base, direction, originalProjection, originalTarget, guideFactor, factor, _
        absoluteTolerance, relativeTolerance, maxIterations - initialIterations - guideIterations, initialField:=seed)
    If Not solved Then GoTo RejectArc
    copyTrial field, resultants
    If Not ArcFieldIsLocal(projection, loadProjection, loadMetric, radius, field, acceptedLambda, factor) Then
        label = label & " вне локальной окрестности"
        GoTo RejectArc
    End If
    phaseDetails = mMeta.diagnosticDetails
    trialLambda = factor
    TryRecoverDeformationByArc = True
    GoTo CountArc

RejectArc:
    phaseDetails = mMeta.diagnosticDetails
    DiscardStep
    mControlProjection = originalProjection: mTargetControl = originalTarget: mArcLoadProjection = 0#
    mCurrentControlLambda = originalFactor
    mExternal = external: mResidual = residual: mTrialResultants = originalResultants: mMatrix = matrix
    If solved Or mMeta.InternalStatus = rsNumericalFailure Then
        Set mMeta = originalMeta
        mLastNorm = norm: mMinimumPivot = pivot: mFailureCode = failureCode
        mMaterialPoint = materialPoint: mLastFailedPoint = lastPoint: mLastFailedSide = lastSide
    End If
CountArc:
    mWrongControlDirection = False
    Dim arcIterations As Long, fixedIterations As Long
    If extraProbes = 1 Then
        arcIterations = mIterations
    Else
        arcIterations = guideIterations: fixedIterations = mIterations
    End If
    mIterations = initialIterations + guideIterations + mIterations
    mEvaluations = initialEvaluations + guideEvaluations + mEvaluations
    mMaterialFailures = materialFailures + mMaterialFailures
    mGradientBuilds = gradientBuilds + mGradientBuilds
    mLocalGradientBuilds = localGradientBuilds + mLocalGradientBuilds
    mMeta.diagnosticDetails = DiagnosticSummary() & "; проверено вспомогательных проб: " & CStr(extraProbes) & _
        "; итерации исходной пробы / дуги / повтора: " & CStr(initialIterations) & " / " & _
        CStr(arcIterations) & " / " & CStr(fixedIterations) & "; общий лимит: " & CStr(maxIterations) & _
        "; последняя проба: " & label & " | Исходный отказ: " & originalMeta.diagnosticDetails
    If Len(phaseDetails) > 0 Then mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | Проверка: " & phaseDetails
    If errorNumber <> 0 Then
        On Error GoTo 0
        Err.Raise errorNumber, errorSource, errorText
    End If
    Exit Function
InterruptedArc:
    errorNumber = Err.number: errorSource = Err.source: errorText = Err.description
    Resume RejectArc
End Function

' Строит нормаль к принятой секущей. Масштаб нагрузки берётся по медиане трёх
' секущих на полной постоянной нагрузке. Неполную или расходящуюся историю не использует.
Private Function PrepareArcMeasure(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal acceptedLambda As Double, ByRef projection() As Double, _
        ByRef predicted() As Double, ByRef target As Double, ByRef loadProjection As Double, _
        ByRef loadMetric As Double, ByRef radius As Double, ByRef predictedLambda As Double) As Boolean
    If fields Is Nothing Or trace Is Nothing Then Exit Function
    If fields.count < 4 Or trace.count <> fields.count Then Exit Function
    Dim factor(1 To 4) As Double, fraction As Double, i As Long, index As Long
    For i = 1 To 4
        trace.ReadPoint fields.count - 4 + i, fraction, factor(i)
        If fraction <> 1# Or factor(i) <= 0# Then Exit Function
        If i > 1 Then
            If factor(i) <= factor(i - 1) Then Exit Function
        End If
    Next i
    If factor(4) <> acceptedLambda Then Exit Function

    Dim old() As Double, field() As Double, movement() As Double, physicalSquare As Double
    Dim slopes(1 To 3) As Double, lambdaMove As Double, fixedMove As Double, fixedDistance As Double
    ReDim movement(1 To mDegreeCount)
    field = fields.item(fields.count)
    If LBound(field) <> 1 Or UBound(field) <> mDegreeCount Then Exit Function
    For i = 1 To mDegreeCount
        If field(i) <> mAccepted(i) Then Exit Function
    Next i
    For index = 1 To 3
        old = fields.item(fields.count - 4 + index): field = fields.item(fields.count - 3 + index)
        If LBound(old) <> 1 Or UBound(old) <> mDegreeCount Then Exit Function
        If LBound(field) <> 1 Or UBound(field) <> mDegreeCount Then Exit Function
        For i = 1 To mGaugeStart - 1: movement(i) = field(i) - old(i): Next i
        lambdaMove = factor(index + 1) - factor(index)
        physicalSquare = ArcPhysicalSquare(movement, projection, index = 3)
        If physicalSquare <= 0# Then Exit Function
        slopes(index) = Sqr(physicalSquare) / lambdaMove
    Next index
    Dim median As Double, secant As Double, ratio As Double
    median = GeomMax(GeomMin(slopes(1), slopes(2)), GeomMin(GeomMax(slopes(1), slopes(2)), slopes(3)))
    loadMetric = median * median
    secant = Sqr(physicalSquare + loadMetric * lambdaMove ^ 2)
    If secant <= 0# Then Exit Function
    fixedDistance = mTargetControl
    For i = 1 To mGaugeStart - 1
        fixedMove = fixedMove + mControlProjection(i) * movement(i)
        fixedDistance = fixedDistance - mControlProjection(i) * mAccepted(i)
    Next i
    If fixedMove <= 0# Or fixedDistance <= 0# Then Exit Function
    ratio = 0.5 * GeomMin(1#, fixedDistance / fixedMove)
    radius = ratio * secant
    If radius <= 0# Then Exit Function
    loadProjection = loadMetric * lambdaMove / secant
    target = loadProjection * acceptedLambda + radius
    predictedLambda = acceptedLambda + ratio * lambdaMove
    predicted = mAccepted
    For i = 1 To mGaugeStart - 1
        projection(i) = projection(i) / secant
        target = target + projection(i) * mAccepted(i)
        predicted(i) = predicted(i) + ratio * movement(i)
    Next i
    PrepareArcMeasure = True
End Function

' Геометрическая метрика одна для всех проб и принятых историй данного сечения.
Private Function ArcPhysicalSquare(ByRef movement() As Double, ByRef projection() As Double, _
        Optional ByVal project As Boolean = False) As Double
    If mFieldMetric Is Nothing Then
        Dim prepared As New CCoupledSpatialMetric
        prepared.Initialize mSection, SPATIAL_HALF_STEP, mGaugeStart - 1
        Set mFieldMetric = prepared
    End If
    ArcPhysicalSquare = mFieldMetric.Square(movement, projection, project)
End Function

' Готовит тензорную метрику того же поля, что используется для проверки пространственного смещения.
Private Sub PrepareSpatialArcMetric()
    If mSpatialArcMetricReady Then Exit Sub
    Dim basis() As Double, column() As Double, square As Double
    Dim dofs As Long: dofs = mGaugeStart - 1
    ReDim mSpatialArcMetric(1 To dofs, 1 To dofs), basis(1 To mDegreeCount)
    Dim i As Long, j As Long
    For i = 1 To dofs
        basis(i) = 1#
        square = ArcPhysicalSquare(basis, column, True)
        For j = 1 To dofs: mSpatialArcMetric(i, j) = column(j): Next j
        basis(i) = 0#
    Next i
    mSpatialArcMetricReady = True
End Sub

' Возвращает квадрат длины и при необходимости производную нормированной невязки (d^T G d - r^2) / (2r).
Private Function SpatialArcSquare(ByRef field() As Double, ByRef row() As Double, Optional ByVal project As Boolean = False) As Double
    Dim dofs As Long: dofs = mGaugeStart - 1
    Dim movement() As Double, i As Long, j As Long, value As Double
    ReDim movement(1 To dofs)
    If project Then ReDim row(1 To mDegreeCount)
    For i = 1 To dofs: movement(i) = field(i) - mAccepted(i): Next i
    For i = 1 To dofs
        value = 0#
        For j = 1 To dofs: value = value + mSpatialArcMetric(j, i) * movement(j): Next j
        SpatialArcSquare = SpatialArcSquare + movement(i) * value
        If project Then row(i) = value / mSpatialArcRadius
    Next i
    SpatialArcSquare = SpatialArcSquare + (mSpatialArcLoadWeight * (mCurrentControlLambda - mSpatialArcBaseLambda)) ^ 2
End Function

' После пробы сохраняет касательную и ту же невязку в уже найденной точке для оценки неопределённости lambda.
Private Function RetainSpatialArcLinearization() As Boolean
    Dim square As Double, i As Long
    square = SpatialArcSquare(mCandidate, mControlProjection, True)
    If square <= 0# Or Abs(Sqr(GeomMax(0#, square)) - mSpatialArcRadius) > 0.01 * mSpatialArcRadius Then
        DiscardStep
        RecordFailure sfcNumericalFailure, "Сошедшееся поле не подтвердило требуемую длину дугового шага."
        Exit Function
    End If
    mArcLoadProjection = mSpatialArcLoadWeight ^ 2 * (mCurrentControlLambda - mSpatialArcBaseLambda) / mSpatialArcRadius
    mTargetControl = (mSpatialArcRadius * mSpatialArcRadius - square) / (2# * mSpatialArcRadius) + _
        mArcLoadProjection * mCurrentControlLambda
    For i = 1 To mGaugeStart - 1: mTargetControl = mTargetControl + mControlProjection(i) * mCandidate(i): Next i
    RetainSpatialArcLinearization = True
End Function


' Сохраняет касательную и фактическую невязку в равновесной точке для оценки неопределённости множителя нагрузки.
Private Sub RetainFieldConstraintLinearization()
    Dim value As Double, i As Long
    value = mFieldConstraint.Residual(mCandidate)
    mFieldConstraint.CopyGradient mCandidate, mControlProjection
    mTargetControl = -value
    For i = 1 To mGaugeStart - 1: mTargetControl = mTargetControl + mControlProjection(i) * mCandidate(i): Next i
End Sub

' Проверяет положительный ход в малой окрестности принятого поля.
' Равновесие, исходная мера и связи уже проверены штатным решателем.
Private Function ArcFieldIsLocal(ByRef projection() As Double, ByVal loadProjection As Double, _
        ByVal loadMetric As Double, ByVal radius As Double, ByRef field() As Double, ByVal acceptedLambda As Double, _
        ByVal factor As Double) As Boolean
    If factor <= 0# Then Exit Function
    Dim movement() As Double, unused() As Double, i As Long, progress As Double, distanceSquare As Double
    ReDim movement(1 To mDegreeCount)
    progress = loadProjection * (factor - acceptedLambda)
    For i = 1 To mGaugeStart - 1
        movement(i) = field(i) - mAccepted(i)
        progress = progress + projection(i) * movement(i)
    Next i
    If progress <= 0# Then Exit Function
    distanceSquare = ArcPhysicalSquare(movement, unused) + loadMetric * (factor - acceptedLambda) ^ 2
    ArcFieldIsLocal = (distanceSquare <= 9# * radius ^ 2)
End Function

' Возвращает новую линейную меру только для подтверждённой пробы восстановления.
Friend Function CopyRecoveredControl(ByRef projection() As Double, Optional ByRef uncertainty As Double) As Boolean
    uncertainty = 0#
    If Not mCandidateReady Or Not mRecoveredControlReady Then Exit Function
    projection = mRecoveredProjection
    uncertainty = mRecoveredControlUncertainty
    CopyRecoveredControl = True
End Function

' Передаёт требование к касательной только для подтверждённой новой меры материального восстановления.
Friend Property Get RecoveredControlRequiresBranchTangent() As Boolean
    If mCandidateReady And mRecoveredControlReady Then RecoveredControlRequiresBranchTangent = mConsistentControl
End Property

' Сообщает о наличии знаковых границ у пространственного бетонного материала.
Friend Property Get HasPrincipalBoundaries() As Boolean
    If Not mUseSpatialHistory Or Not TypeOf mResponse Is CCoupledReinforcedResponse Then Exit Property
    Dim response As CCoupledReinforcedResponse: Set response = mResponse
    HasPrincipalBoundaries = response.HasPrincipalBoundaries
End Property

' Сообщает, что после действительной смены ветви собиралось аварийное направление.
Friend Property Get YieldRecoveryTried() As Boolean
    YieldRecoveryTried = mYieldRecoveryTried
End Property

' Сообщает о проверке перехода для повтора в той же мере. Эта проверка
' расходует отдельный бюджет, даже если пересечение не найдено.
Friend Property Get SameControlRecoveryTried() As Boolean
    SameControlRecoveryTried = mSameControlRecoveryTried
End Property

' Выбирает уверенно меняющуюся меру по двум последовательным равновесиям.
' Кривизны и закручивание уже приведены к габариту сечения. Средние
' инженерные сдвиги позволяют управлять продолжением при чистом Q.
Friend Function SelectDeformationControl(ByRef previous() As Double, ByRef current() As Double, _
        ByRef projection() As Double, ByRef currentControl As Double, ByRef controlIncrement As Double, _
        ByRef controlName As String) As Boolean
    Dim shearX() As Double, shearY() As Double, i As Long, candidate As Long, chosen As Long
    Dim changes(1 To COMPONENT_COUNT) As Double, signValue As Double, best As Double
    mSection.MeanShearProjections shearX, shearY
    For i = 1 To 4: changes(i) = current(i) - previous(i): Next i
    For i = 1 To mGaugeStart - 1
        changes(5) = changes(5) + shearX(i) * (current(i) - previous(i))
        changes(6) = changes(6) + shearY(i) * (current(i) - previous(i))
    Next i
    For candidate = 1 To COMPONENT_COUNT
        If Abs(changes(candidate)) > best Then
            chosen = candidate: best = Abs(changes(candidate))
        End If
    Next candidate
    If chosen = 0 Then Exit Function
    signValue = Sgn(changes(chosen))
    controlIncrement = best
    If chosen <= 4 Then
        ReDim projection(1 To mDegreeCount)
        projection(chosen) = signValue
    ElseIf chosen = 5 Then
        projection = shearX
    Else
        projection = shearY
    End If
    currentControl = 0#
    For i = 1 To mGaugeStart - 1
        If chosen > 4 Then projection(i) = signValue * projection(i)
        currentControl = currentControl + current(i) * projection(i)
    Next i
    Select Case chosen
        Case 1: controlName = "продольная деформация"
        Case 2: controlName = "кривизна изгиба вокруг X"
        Case 3: controlName = "кривизна изгиба вокруг Y"
        Case 4: controlName = "закручивание"
        Case 5: controlName = "средний инженерный сдвиг xz"
        Case 6: controlName = "средний инженерный сдвиг yz"
    End Select
    SelectDeformationControl = True
End Function

' Выбирает средний инженерный сдвиг, сопряжённый направлению изменяемой поперечной силы.
' Проекция не зависит от размера силы; отсутствие изменения сдвига сохраняет общий выбор меры.
Friend Function SelectTransverseDeformationControl(ByRef previous() As Double, ByRef current() As Double, _
        ByRef loadDirection() As Double, ByRef projection() As Double, ByRef currentControl As Double, _
        ByRef controlIncrement As Double, ByRef controlName As String) As Boolean
    If LBound(loadDirection) <> 1 Or UBound(loadDirection) <> COMPONENT_COUNT Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Для выбора сдвиговой меры передайте шесть компонент направления нагрузки."
    Dim forceScale As Double, alongX As Double, alongY As Double, length As Double
    forceScale = GeomMax(Abs(loadDirection(5)), Abs(loadDirection(6)))
    If forceScale = 0# Then Exit Function
    alongX = loadDirection(5) / forceScale: alongY = loadDirection(6) / forceScale
    length = Sqr(alongX * alongX + alongY * alongY)
    alongX = alongX / length: alongY = alongY / length
    Dim shearX() As Double, shearY() As Double, i As Long, change As Double, signValue As Double
    mSection.MeanShearProjections shearX, shearY
    ReDim projection(1 To mDegreeCount)
    For i = 1 To mGaugeStart - 1
        projection(i) = alongX * shearX(i) + alongY * shearY(i)
        change = change + projection(i) * (current(i) - previous(i))
    Next i
    If change = 0# Then Exit Function
    signValue = Sgn(change): currentControl = 0#: controlIncrement = Abs(change)
    For i = 1 To mGaugeStart - 1
        projection(i) = signValue * projection(i)
        currentControl = currentControl + projection(i) * current(i)
    Next i
    controlName = "средний инженерный сдвиг по направлению изменяемой поперечной силы"
    SelectTransverseDeformationControl = True
End Function

' Строит меру вдоль заданного направления в средней тензорной метрике трёх материальных станций.
' Масштаб направления не влияет на проекцию; множители связей исключаются из метрики и ориентации.
Friend Function SelectSpatialDirectionControl(ByRef previous() As Double, ByRef current() As Double, _
        ByRef movement() As Double, ByRef projection() As Double, ByRef currentControl As Double, _
        ByRef controlIncrement As Double) As Boolean
    Dim i As Long, fieldScale As Double
    For i = 1 To mGaugeStart - 1: fieldScale = GeomMax(fieldScale, Abs(movement(i))): Next i
    If fieldScale = 0# Then Exit Function
    Dim normalized() As Double, square As Double, length As Double, change As Double
    ReDim normalized(1 To mDegreeCount)
    For i = 1 To mGaugeStart - 1: normalized(i) = movement(i) / fieldScale: Next i
    square = ArcPhysicalSquare(normalized, projection, True)
    If square <= 0# Then Exit Function
    length = Sqr(square)
    For i = 1 To mGaugeStart - 1
        projection(i) = projection(i) / length
        change = change + projection(i) * (current(i) - previous(i))
    Next i
    If change = 0# Then Exit Function
    currentControl = 0#: controlIncrement = Abs(change)
    For i = 1 To mGaugeStart - 1
        projection(i) = Sgn(change) * projection(i)
        currentControl = currentControl + projection(i) * current(i)
    Next i
    SelectSpatialDirectionControl = True
End Function

' Проверяет ход нового приращения вдоль предыдущей пространственной секущей в тензорной метрике трёх станций.
' Это численная ориентация продолжения, не критерий разрушения; служебные множители связей не участвуют.
Friend Function SpatialIncrementAdvances(ByRef previous() As Double, ByRef accepted() As Double, _
        ByRef trial() As Double, ByRef signedAdvance As Double, ByRef referenceIncrement As Double) As Boolean
    signedAdvance = 0#: referenceIncrement = 0#
    Dim movement() As Double, projection() As Double, coordinate As Double, i As Long
    ReDim movement(1 To mDegreeCount)
    For i = 1 To mGaugeStart - 1: movement(i) = accepted(i) - previous(i): Next i
    If Not SelectSpatialDirectionControl(previous, accepted, movement, projection, coordinate, referenceIncrement) Then Exit Function
    For i = 1 To mGaugeStart - 1
        signedAdvance = signedAdvance + projection(i) * (trial(i) - accepted(i))
    Next i
    SpatialIncrementAdvances = (signedAdvance > 0#)
End Function

' Сохраняет только фактически отклонённую равновесную пробу для последующего выбора материального события.
Friend Sub PreserveRejectedSpatialTrial(ByRef previous() As Double)
    RequireCandidate
    Dim advance As Double, reference As Double
    If SpatialIncrementAdvances(previous, mAccepted, mCandidate, advance, reference) Then Exit Sub
    If HasPrincipalTransitionSegment Then Exit Sub ' Восстановленное равновесие может вернуться к прежнему знаку; фактическое промежуточное пересечение Ньютона сохраняется.
    mTransitionFrom = mAccepted: mTransitionTo = mCandidate
    mTransitionRevision = mAcceptedRevision: mHasTransitionSegment = True
End Sub

' Сообщает об отклонённой пробе той же истории, после которой разрешён выбор материального события.
Friend Property Get HasPrincipalTransitionSegment() As Boolean
    HasPrincipalTransitionSegment = mHasTransitionSegment And mTransitionRevision = mAcceptedRevision And mUseSpatialHistory
    If HasPrincipalTransitionSegment Then HasPrincipalTransitionSegment = (TypeOf mResponse Is CCoupledReinforcedResponse And _
        TypeOf mPlusResponse Is CCoupledReinforcedResponse And TypeOf mMinusResponse Is CCoupledReinforcedResponse)
End Property

' Отбирает материальное событие до расходования новой пробы продолжения; сама граница ещё требует полного решения равновесия.
Friend Function CanPreparePrincipalTransition(ByRef previous() As Double, ByVal currentLambda As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double) As Boolean
    If Not HasPrincipalTransitionSegment Then Exit Function
    Dim station As TYieldStation
    CanPreparePrincipalTransition = SelectPrincipalTransitionStation(previous, station, _
        PrincipalCandidateTolerance(currentLambda, absoluteTolerance, relativeTolerance))
End Function

' Выбирает меру по последней заблокированной поправке только из того же принятого состояния.
' Направление служит параметризацией следующей пробы, а не принятым полем или признаком разрушения.
Friend Function SelectRejectedDeformationControl(ByRef previous() As Double, ByRef current() As Double, _
        ByRef projection() As Double, ByRef currentControl As Double, ByRef controlIncrement As Double, _
        ByRef controlName As String) As Boolean
    If Not mUseSpatialHistory Or Not mControlActive Or mCandidateReady Or Not mHasRejectedDirection Then Exit Function
    If mMeta.InternalStatus <> rsNumericalFailure Then Exit Function
    Dim i As Long
    For i = 1 To mDegreeCount: If current(i) <> mAccepted(i) Then Exit Function
    Next i
    If Not SelectSpatialDirectionControl(previous, current, mRejectedDirection, projection, currentControl, controlIncrement) Then Exit Function
    controlName = "пространственная мера по отвергнутой поправке"
    SelectRejectedDeformationControl = True
End Function

' После численного отказа уточнённого силового шага ищет ограниченный прогноз.
' Успех разрешает только полное повторное решение с исходной нагрузкой и бюджетом.
Private Function TrySubspaceForceRecovery(ByRef load() As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maxIterations As Long, _
        Optional ByRef initialField As Variant, Optional ByVal retainDirectProof As Boolean = False) As Boolean
    If mControlActive Or Not mUseSpatialHistory Or mSubspaceRecoveryActive Or mCandidateReady Then Exit Function
    If Not mSection.HasRefinedField Then Exit Function ' Прогноз ограничивает дополнительные пространственные моды уточнённого поля.
    If mMeta.InternalStatus <> rsNumericalFailure Then Exit Function
    If mMeta.ResultCode <> rcNumericalFailure And mMeta.ResultCode <> rcSingularTangent Then Exit Function
    Dim remaining As Long: remaining = maxIterations - mIterations
    If remaining < 2 Then Exit Function
    If Not mSubspaceChecked Then
        Dim prepared As New CCoupledFieldSubspace
        If prepared.Prepare(mSection) Then Set mFieldSubspace = prepared
        mSubspaceChecked = True
    End If
    If mFieldSubspace Is Nothing Then Exit Function

    Dim original As CResultMeta, beforeRetry As TSolveEffort
    Set original = mMeta.clone
    Dim external() As Double, residual() As Double, matrix() As Double, resultants() As Double
    Dim originalNorm As Double, originalPivot As Double
    Dim originalCode As ESolverFailureCode, originalPoint As Long, originalLastPoint As Long, originalSide As Long
    external = mExternal: residual = mResidual: matrix = mMatrix: resultants = mTrialResultants
    originalNorm = mLastNorm: originalPivot = mMinimumPivot
    originalCode = mFailureCode: originalPoint = mMaterialPoint
    originalLastPoint = mLastFailedPoint: originalSide = mLastFailedSide
    Dim seed() As Double, predicted() As Double, initial As Variant
    If IsMissing(initialField) Then seed = mAccepted Else seed = initialField
    Dim auxiliaryIterations As Long, details As String, predictedReady As Boolean, predictionCharged As Boolean
    Dim failureNumber As Long, failureSource As String, failureDescription As String
    On Error GoTo RecoveryFailed
    mSubspaceRecoveryActive = True
    predictedReady = BuildSubspaceForcePrediction(seed, load, absoluteTolerance, relativeTolerance, _
        GeomMin(SUBSPACE_ITERATIONS, remaining - 1), predicted, auxiliaryIterations, details)
    mIterations = mIterations + auxiliaryIterations: predictionCharged = True
    If predictedReady Then
        ReadSolveEffort beforeRetry
        initial = predicted
        TrySubspaceForceRecovery = SolveStep(load, 0#, absoluteTolerance, relativeTolerance, _
            maxIterations - mIterations, initialField:=initial, retainDirectProof:=retainDirectProof)
        AddSolveEffort beforeRetry
        If TrySubspaceForceRecovery Then
            mMeta.diagnosticDetails = DiagnosticSummary() & "; подтверждён квадратичный прогноз; " & details & _
                " | Исходная численная проба: " & original.diagnosticDetails
            GoTo Finished
        End If
        If mMeta.InternalStatus <> rsNumericalFailure Then
            mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | После квадратичного прогноза; " & details
            GoTo Finished
        End If
        details = details & "; полная система не подтвердила прогноз"
    End If

RestoreFailure:
    mCandidateReady = False: Set mMeta = original
    mExternal = external: mResidual = residual: mMatrix = matrix: mTrialResultants = resultants
    mLastNorm = originalNorm: mMinimumPivot = originalPivot
    mFailureCode = originalCode: mMaterialPoint = originalPoint
    If mLastFailedPoint = 0 Then mLastFailedPoint = originalLastPoint: mLastFailedSide = originalSide
    mMeta.diagnosticDetails = DiagnosticSummary() & "; квадратичный прогноз не принят; " & details & _
        " | Исходная численная проба: " & original.diagnosticDetails
Finished:
    mSubspaceRecoveryActive = False
    Exit Function

RecoveryFailed:
    failureNumber = Err.number: failureSource = Err.source: failureDescription = Err.description
    If failureNumber = 6 Or failureNumber = 11 Then
        If Not predictionCharged Then mIterations = mIterations + auxiliaryIterations
        details = "не удалось вычислить конечный квадратичный прогноз: " & failureDescription
        GoTo RestoreFailure
    End If
    mSubspaceRecoveryActive = False
    Err.Raise failureNumber, failureSource, failureDescription
End Function

' Решает вспомогательные уравнения P-transpose r(Pv) при заданных шести усилиях.
' История материальных станций только читается; прогноз не публикует равновесие.
Private Function BuildSubspaceForcePrediction(ByRef seed() As Double, ByRef load() As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maxIterations As Long, _
        ByRef predicted() As Double, ByRef iterations As Long, ByRef details As String) As Boolean
    Erase predicted: iterations = 0
    Dim coordinates() As Double, current() As Double, reduced() As Double, smallMatrix() As Double
    Dim correction() As Double
    If Not mFieldSubspace.TryCoordinates(seed, coordinates) Then
        details = "не подготовлены координаты прогноза": Exit Function
    End If
    Dim count As Long, i As Long
    count = mFieldSubspace.count
    Dim norm As Double, trialNorm As Double, tolerance As Double
    Dim fraction As Double, accepted As Boolean, trialCoordinates() As Double, candidate() As Double
    Dim system As New CCoupledLinearSystem
    Do
        mFieldSubspace.Expand coordinates, current
        If Not Evaluate(current, True, True, recordTrial:=False) Then
            details = "не получен материальный отклик прогноза": Exit Function
        End If
        norm = SubspaceForceResidualNorm(load, reduced)
        tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
        details = "итераций прогноза: " & CStr(iterations) & "; ограниченная невязка, МПа: " & CStr(norm)
        If norm <= tolerance Then
            predicted = current
            BuildSubspaceForcePrediction = True: Exit Function
        End If
        If iterations >= maxIterations Then
            details = details & "; достигнут бюджет прогноза": Exit Function
        End If
        mFieldSubspace.PullMatrix mMatrix, smallMatrix
        correction = reduced
        For i = 1 To count
            correction(i) = -reduced(i)
        Next i
        If Not system.Solve(smallMatrix, correction, count) Then
            details = details & "; вырождена касательная прогноза": Exit Function
        End If
        ReDim trialCoordinates(1 To count)
        fraction = 1#: accepted = False
        Do While fraction >= STEEL_MIN_FRACTION
            For i = 1 To count: trialCoordinates(i) = coordinates(i) + fraction * correction(i): Next i
            mFieldSubspace.Expand trialCoordinates, candidate
            If Evaluate(candidate, False, recordTrial:=False) Then
                trialNorm = SubspaceForceResidualNorm(load, reduced)
                If trialNorm < norm Then
                    coordinates = trialCoordinates
                    accepted = True: Exit Do
                End If
            End If
            fraction = fraction * 0.5
        Loop
        iterations = iterations + 1 ' Неудачное направление тоже расходует общий бюджет шага.
        If Not accepted Then
            details = details & "; демпфирование не уменьшило ограниченную невязку": Exit Function
        End If
    Loop
End Function

' Объединяет ограниченные слабые уравнения, связи и независимые интегралы шести усилий.
Private Function SubspaceForceResidualNorm(ByRef load() As Double, ByRef reduced() As Double) As Double
    mFieldSubspace.PullVector mResidual, reduced
    SubspaceForceResidualNorm = GeomMax(mFieldSubspace.ResidualNorm(reduced, mReferenceModulus), _
        mSection.ResultantResidualNorm(mTrialResultants, load))
End Function

' Сохраняет затраты исходной пробы и прогноза перед полным повторным решением.
Private Sub ReadSolveEffort(ByRef effort As TSolveEffort)
    effort.iterations = mIterations: effort.Evaluations = mEvaluations
    effort.gradientBuilds = mGradientBuilds: effort.localGradientBuilds = mLocalGradientBuilds
    effort.SteelBranchBuilds = mSteelBranchBuilds: effort.SteelFieldTangents = mSteelFieldTangents
    effort.materialFailures = mMaterialFailures
    effort.LastFailedPoint = mLastFailedPoint: effort.LastFailedSide = mLastFailedSide
    effort.HybridSteps = mHybridSteps: effort.HybridMatrices = mHybridMatrices: effort.HybridEvaluations = mHybridEvaluations
End Sub

' Добавляет предыдущие затраты после повторного решения; счётчики не скрывают вспомогательную работу.
Private Sub AddSolveEffort(ByRef effort As TSolveEffort)
    mIterations = mIterations + effort.iterations: mEvaluations = mEvaluations + effort.Evaluations
    mGradientBuilds = mGradientBuilds + effort.gradientBuilds
    mLocalGradientBuilds = mLocalGradientBuilds + effort.localGradientBuilds
    mSteelBranchBuilds = mSteelBranchBuilds + effort.SteelBranchBuilds
    mSteelFieldTangents = mSteelFieldTangents + effort.SteelFieldTangents
    mHybridSteps = mHybridSteps + effort.HybridSteps: mHybridMatrices = mHybridMatrices + effort.HybridMatrices
    mHybridEvaluations = mHybridEvaluations + effort.HybridEvaluations
    mMaterialFailures = mMaterialFailures + effort.materialFailures
    If mLastFailedPoint = 0 And effort.materialFailures > 0 Then
        mLastFailedPoint = effort.LastFailedPoint: mLastFailedSide = effort.LastFailedSide
    End If
End Sub

' Очищает только пробные данные и затраты одного решения, сохраняя принятую материальную историю.
Private Sub ResetSolveState()
    Set mScalarControl = Nothing
    mFixedForceEquations = False
    mDirectProofMatrix = False: mMeta.Clear: mCandidateReady = False
    mYieldRecoveryTried = False: mSameControlRecoveryTried = False: mWrongControlDirection = False
    mSameControlInitialFailure = vbNullString
    mRecoveredControlReady = False: mRecoveredControlUncertainty = 0#: Erase mRecoveredProjection
    mHasRejectedDirection = False: Erase mRejectedDirection
    mHasTransitionSegment = False: mPrincipalIncomingCandidate = False: mPrincipalDesignVerified = False
    mPrincipalOutgoingCandidate = False: Set mPrincipalDeparture = Nothing
    mIterations = 0: mEvaluations = 0: mMaterialPoint = 0: mGradientBuilds = 0
    mMinimaxSpatialPlanes = 0
    mLocalGradientBuilds = 0: mSteelBranchBuilds = 0: mSteelFieldTangents = 0
    mMaterialFailures = 0: mLastFailedPoint = 0: mLastFailedSide = 0
    mLastNorm = 0#: mMinimumPivot = 0#
    mHybridSteps = 0: mHybridMatrices = 0: mHybridEvaluations = 0
    mReducedFieldDetails = vbNullString
    mMaterialEventDetails = vbNullString
    mEnvelopeHalfConfirmed = False: mEnvelopeDetails = vbNullString
    mEnvelopeControl = False
    mRefinedControlTangent = False: mRefinedControlReason = vbNullString
End Sub

' Решает одну силовую или деформационно управляемую пробу с общей
' невязкой, ограничителями поправок и фиксацией материальных состояний.
Private Function SolveStep(ByRef load() As Double, ByVal initialLambda As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maxIterations As Long, _
        Optional ByVal recoverYieldControl As Boolean = False, Optional ByRef initialField As Variant, _
        Optional ByVal retainDirectProof As Boolean = False, Optional ByVal recoverSameControl As Boolean = False, _
        Optional ByVal allowSmallCorrection As Boolean = False, Optional ByVal allowHybridRecovery As Boolean = False, _
        Optional ByVal conditionHybridRecovery As Boolean = False, Optional ByVal referenceLambda As Double = 0#, _
        Optional ByVal allowRefinedRestart As Boolean = False, Optional ByVal allowGuideRecovery As Boolean = False, _
        Optional ByVal guideReferenceLambda As Double = 0#, Optional ByRef guideProbes As Long = 0, _
        Optional ByRef guideReturnSucceeded As Boolean = False, Optional ByVal assembledPowell As Boolean = False) As Boolean
    guideProbes = 0: guideReturnSucceeded = False
    ResetSolveState
    If mFieldSeedActive And Not mFieldConstraint Is Nothing And mUseSpatialHistory And HasPrincipalBoundaries Then
        mRefinedControlTangent = True ' При смене знака главного напряжения прогноз может оказаться на другой ветви отклика.
        mRefinedControlReason = "; уточнённая касательная короткого полевого прогноза"
    End If
    If absoluteTolerance <= 0# Or relativeTolerance <= 0# Or maxIterations < 1 Then
        RecordFailure sfcInvalidConfiguration, "Для связанного равновесия задайте положительные допуски и лимит итераций."
        Exit Function
    End If
    On Error GoTo EvaluationFailed
    Dim current() As Double, correction() As Double, norm As Double, tolerance As Double
    Dim candidateNorm As Double, candidateTolerance As Double, fraction As Double, i As Long, accepted As Boolean
    Dim bestTrialNorm As Double, hasValidTrial As Boolean
    Dim governingRow As Long, baseEquation As Double, trialEquation As Double, trialFraction As Double
    Dim useGradientTangent As Boolean, built As Boolean, refinedStartUsed As Boolean, startedRefined As Boolean
    startedRefined = mRefinedControlTangent
    Dim useSteelCorrection As Boolean, useConcreteFieldTangent As Boolean, minimumFraction As Double
    useSteelCorrection = Not mControlActive And Not (mSteelCorrector Is Nothing)
    Dim screenDamping As Boolean, evaluateFullTrial As Boolean
    screenDamping = mControlActive And HasPrincipalBoundaries
    Dim currentLambda As Double, candidateLambda As Double
    currentLambda = initialLambda: candidateLambda = initialLambda
    If mControlActive Then SetControlledLoad currentLambda, load
    tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    If IsMissing(initialField) Then
        current = mAccepted
    Else
        current = initialField ' Прогноз меняет только первое поле итераций, материалы читают принятую историю.
        If LBound(current) <> 1 Or UBound(current) <> mDegreeCount Then
            RecordFailure sfcInvalidInput, "Размер начального поля не совпадает с решателем."
            Exit Function
        End If
    End If
    If IsMissing(initialField) And Not mFieldPredictor Is Nothing Then
        Dim warmField() As Double, warmLambda As Double, hasWarm As Boolean
        If mControlActive Then
            hasWarm = mFieldPredictor.TryControl(mControlProjection, mTargetControl, mArcLoadProjection, current, warmField, warmLambda)
            If hasWarm Then
                currentLambda = warmLambda: candidateLambda = warmLambda
                SetControlledLoad currentLambda, load
                tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
            End If
        Else
            hasWarm = mFieldPredictor.TryForce(load, current, warmField)
        End If
        If hasWarm Then current = warmField ' Меняется только штатное начальное приближение; явные прогнозы переходов и материальные состояния сохраняются.
    End If
    Dim reuseTangentNext As Boolean, usedRetainedTangent As Boolean
    Dim retainedTangent() As Double
    Dim controlPrediction As Variant
    If mControlActive Then controlPrediction = current ' Первоначальный прогноз сохраняется отдельно от неудачных поправок того же шага.
    Do
        If reuseTangentNext Then
            reuseTangentNext = False: usedRetainedTangent = True
            RequireWallTime
            ' Принятая демпфированная проба уже собрала это поле и нагрузку от той же истории.
            built = True: mMatrix = retainedTangent: mTestTangentReused = mTestTangentReused + 1
            GoTo TangentReady
        End If
RecomputeTangent:
        usedRetainedTangent = False
        If mControlActive Then SetControlledLoad currentLambda, load
        built = Evaluate(current, True, useGradientTangent, Not (mConsistentControl Or mRefinedControlTangent), _
            mConsistentControl, mRefinedControlTangent)
TangentReady:
        If Not built And (mConsistentControl Or mRefinedControlTangent) And mFailureCode = sfcNumericalFailure Then
            built = Evaluate(current, True, useGradientTangent, recordTrial:=False) ' Например, при вырождении односторонних разностей в другой точке.
        End If
        If Not built Then
            Dim assemblyFailure As ESolverFailureCode, tangentPoint As Long
            assemblyFailure = mFailureCode: tangentPoint = mMaterialPoint
            If assemblyFailure = sfcNumericalFailure Or assemblyFailure = sfcSingularTangent Then
                If Evaluate(current, False) Then ' В точном равновесии поправка и её касательная не нужны.
                    If EquilibriumNorm(load, current) <= tolerance And GaugesVerified(tolerance) Then
                        mCandidate = current
                        PublishCandidate currentLambda
                        SolveStep = True
                        Exit Function
                    End If
                    mMaterialPoint = tangentPoint ' Сохраняем точку отказа касательной после проверки невязки.
                Else
                    assemblyFailure = mFailureCode
                End If
            End If
            RecordFailure assemblyFailure, "Не удалось получить материальный отклик для равновесия связанного сечения."
            Exit Function
        End If
        norm = EquilibriumNorm(load, current)
        If mConsistentControl And norm > tolerance And norm <= SMALL_STRAIN_MAX_NORM * tolerance Then
            If TryWarpGaugeEquilibrium(current, load, tolerance) Then norm = mLastNorm
        End If
        If mFieldSeedActive Then RememberFieldSeed current, currentLambda, norm, tolerance
        If norm <= tolerance Then
            If mConsistentControl Or mRefinedControlTangent Then
                If Not Evaluate(current, False) Then
                    RecordFailure mFailureCode, "Не удалось записать пробу подтверждённого равновесия."
                    Exit Function
                End If
                If EquilibriumNorm(load, current) > tolerance Then
                    RecordFailure sfcNumericalFailure, "Невязка изменилась при повторе принятой пробы."
                    Exit Function
                End If
            End If
            If Not GaugesVerified(tolerance) Then
                RecordFailure sfcNumericalFailure, "Уравновешенное поле нарушает условия однозначности перемещений."
                Exit Function
            End If
            mCandidate = current
            mDirectProofMatrix = retainDirectProof And Not mControlActive
            PublishCandidate currentLambda
            SolveStep = True
            Exit Function
        End If
        If mIterations >= maxIterations Then Exit Do
        If Not SolveCorrection(current, correction) Then
            If usedRetainedTangent And mIterations + 1 < maxIterations Then
                mTestTangentFallbacks = mTestTangentFallbacks + 1: mIterations = mIterations + 1
                GoTo RecomputeTangent ' Неудачная повторная касательная не подменяет свежую матрицу или численный отказ.
            End If
            mMinimumPivot = mSystem.MinimumPivot
            If Not mUseSpatialHistory And Not useGradientTangent And mSection.HasAxialGradient(current) Then
                useGradientTangent = True
                GoTo RecomputeTangent
            End If
            RecordFailure mSystem.failureCode, "Касательная связанного сечения вырождена или не решается с заданной точностью."
            Exit Function
        End If
        mMinimumPivot = mSystem.MinimumPivot
        If useSteelCorrection Then RefineSteelCorrection current, correction, useConcreteFieldTangent
        If mControlActive And (useGradientTangent Or mUseSpatialHistory) Then
            governingRow = LargestEquilibriumResidualRow()
            baseEquation = mResidual(governingRow)
        End If
        ReDim mCandidate(1 To mDegreeCount)
        fraction = 1#: accepted = False: hasValidTrial = False
        candidateTolerance = tolerance
        minimumFraction = MIN_FRACTION
        If mSteelBranchBuilds > 0 Then minimumFraction = STEEL_MIN_FRACTION
        Do While fraction >= minimumFraction
            For i = 1 To mDegreeCount
                mCandidate(i) = current(i) + fraction * correction(i)
            Next i
            If mControlActive Then
                candidateLambda = currentLambda + fraction * correction(mDegreeCount + 1)
                SetControlledLoad candidateLambda, load
            End If
            evaluateFullTrial = True
            If screenDamping And fraction * 0.5 >= minimumFraction Then
                ' Граничные точки имеют нулевой вес. По силовым уравнениям можно отклонить
                ' промежуточную поправку без записи материала. Подходящая и последняя пробы
                ' проходят полную сборку: восстановление направления читает последнюю пробу.
                If Evaluate(mCandidate, False, recordTrial:=False, forceEquationsOnly:=True) Then
                    candidateTolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
                    candidateNorm = EquilibriumNorm(load, mCandidate)
                    evaluateFullTrial = (candidateNorm <= candidateTolerance Or candidateNorm < norm * (1# - MIN_PROGRESS * fraction))
                    If evaluateFullTrial And mUseSpatialHistory Then
                        built = CompleteMaterialTrial(mCandidate)
                        GoTo DampingEvaluated
                    End If
                End If
            End If
            If evaluateFullTrial Then built = Evaluate(mCandidate, False) Else built = True
DampingEvaluated:
            If built Then
                If mControlActive Then candidateTolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
                candidateNorm = EquilibriumNorm(load, mCandidate)
                If Not hasValidTrial Or candidateNorm < bestTrialNorm Then bestTrialNorm = candidateNorm
                hasValidTrial = True
                If governingRow > 0 Then
                    trialEquation = mResidual(governingRow)
                    trialFraction = fraction
                End If
                accepted = (candidateNorm <= candidateTolerance Or candidateNorm < norm * (1# - MIN_PROGRESS * fraction))
            ElseIf mFailureCode <> sfcNumericalFailure And mFailureCode <> sfcSingularTangent Then
                RecordFailure mFailureCode, "Материальная проба не может быть повторена с меньшей поправкой."
                Exit Function
            End If
            If accepted Then Exit Do
            fraction = fraction * 0.5
        Loop
        If Not accepted Then
            If usedRetainedTangent And mIterations + 1 < maxIterations Then
                mTestTangentFallbacks = mTestTangentFallbacks + 1: mIterations = mIterations + 1
                GoTo RecomputeTangent ' После неудачного демпфирования сначала повторяется обычный Ньютон в том же поле.
            End If
            If useSteelCorrection And mSteelBranchBuilds > 0 And Not useConcreteFieldTangent And _
                    mSteelFieldTangents < MAX_STEEL_FIELD_TANGENTS Then
                useConcreteFieldTangent = True ' Та же точка и та же принятая история, другой бетонный градиент.
                GoTo RecomputeTangent
            End If
            If Not mControlActive And mUseSpatialHistory And Not mRefinedControlTangent And _
                    SupportsHybridRecovery And mIterations + 1 < maxIterations Then
                mRefinedControlTangent = True: mRefinedControlReason = " после отказа силового направления"
                mIterations = mIterations + 1 ' Отклонённое направление расходует общий бюджет перед уточнением той же пробы.
                GoTo RecomputeTangent
            End If
            If Not mUseSpatialHistory And Not useGradientTangent And mSection.HasAxialGradient(current) Then
                useGradientTangent = True
                GoTo RecomputeTangent
            End If
            If mControlActive And (mConsistentControl Or allowSmallCorrection) And norm <= SMALL_STRAIN_MAX_NORM * tolerance Then
                Dim rejectedNorm As Double, rejectedCode As ESolverFailureCode
                Dim rejectedPoint As Long, rejectedLastPoint As Long, rejectedSide As Long, rejectedFailures As Long
                Dim rejectedLoad(1 To COMPONENT_COUNT) As Double, rejectedExternal() As Double
                Dim rejectedResidual() As Double, rejectedResultants() As Double, rejectedMatrix() As Double
                rejectedNorm = mLastNorm: rejectedCode = mFailureCode
                rejectedPoint = mMaterialPoint: rejectedLastPoint = mLastFailedPoint: rejectedSide = mLastFailedSide
                rejectedFailures = mMaterialFailures
                rejectedExternal = mExternal: rejectedResidual = mResidual: rejectedResultants = mTrialResultants
                rejectedMatrix = mMatrix
                For i = 1 To COMPONENT_COUNT: rejectedLoad(i) = load(i): Next i
                If TrySmallStrainEquilibrium(current, currentLambda, load, norm, tolerance, _
                        absoluteTolerance, relativeTolerance, candidateLambda) Then
                    mIterations = mIterations + 1
                    PublishCandidate candidateLambda
                    mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; поправка с ограниченным приращением деформации"
                    SolveStep = True
                    Exit Function
                End If
                mLastNorm = rejectedNorm: mFailureCode = rejectedCode
                mMaterialPoint = rejectedPoint: mLastFailedPoint = rejectedLastPoint: mLastFailedSide = rejectedSide
                mMaterialFailures = rejectedFailures
                mExternal = rejectedExternal: mResidual = rejectedResidual: mTrialResultants = rejectedResultants
                mMatrix = rejectedMatrix
                For i = 1 To COMPONENT_COUNT: load(i) = rejectedLoad(i): Next i
            End If
            RecordFailure sfcNumericalFailure, "Уменьшение поправки не снизило невязку связанного сечения."
            Dim details As String, Mismatch As String
            details = mMeta.diagnosticDetails
            If hasValidTrial Then
                details = details & "; невязка перед демпфированием, МПа: " & CStr(norm) & _
                    "; лучшая невязка проб, МПа: " & CStr(bestTrialNorm)
                If governingRow > 0 Then
                    Mismatch = DirectionMismatchDetails(governingRow, baseEquation, _
                        (trialEquation - baseEquation) / trialFraction, correction)
                    details = details & Mismatch
                End If
            Else
                details = details & "; ни одна уменьшенная поправка не дала материального отклика"
            End If
            mMeta.diagnosticDetails = details
            If hasValidTrial And mControlActive And mUseSpatialHistory Then ' Максимум невязки может перейти в другую строку при верном знаке исходной.
                ReDim mRejectedDirection(1 To mDegreeCount)
                For i = 1 To mGaugeStart - 1: mRejectedDirection(i) = correction(i): Next i
                mHasRejectedDirection = True
                mTransitionFrom = current: mTransitionTo = current
                For i = 1 To mGaugeStart - 1: mTransitionTo(i) = current(i) + correction(i): Next i
                mTransitionRevision = mAcceptedRevision: mHasTransitionSegment = True
            End If
            If Len(Mismatch) > 0 And mUseSpatialHistory Then
                If Not mConsistentControl And Not mRefinedControlTangent And SupportsHybridRecovery And mIterations + 1 < maxIterations Then
                    mRefinedControlTangent = True: mRefinedControlReason = Mismatch
                    mIterations = mIterations + 1 ' Отклонённая поправка расходует общий бюджет перед уточнением матрицы той же пробы.
                    GoTo RecomputeTangent
                End If
            End If
            If allowRefinedRestart And mControlActive And mUseSpatialHistory And Not mConsistentControl And mArcLoadProjection = 0# And _
                    Not startedRefined And Not refinedStartUsed And SupportsHybridRecovery And mIterations + 1 < maxIterations Then
                refinedStartUsed = True
                RestartRefinedControlPrediction controlPrediction, initialLambda, details, current, currentLambda
                GoTo RecomputeTangent
            End If
            If Len(Mismatch) > 0 And mUseSpatialHistory Then
                mWrongControlDirection = True
                If recoverYieldControl Then
                    Dim recoveryIterationLimit As Long
                    If HasPrincipalBoundaries Then recoveryIterationLimit = maxIterations
                    SolveStep = RecoverYieldStep(current, currentLambda, correction, trialFraction, tolerance, _
                        absoluteTolerance, relativeTolerance, recoveryIterationLimit)
                ElseIf recoverSameControl And mControlActive And mConsistentControl And Not mSameControlRecoveryTried Then
                    If mIterations + 1 < maxIterations Then
                        mSameControlRecoveryTried = True
                        mSameControlInitialFailure = details
                        If TrySameControlSeed(current, currentLambda, correction, trialFraction, tolerance, _
                                absoluteTolerance, relativeTolerance, maxIterations - 1) Then
                            mIterations = mIterations + 1 ' Заблокированное направление расходует одну итерацию этого шага.
                            SetControlledLoad currentLambda, load
                            tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
                            GoTo RecomputeTangent
                        End If
                        RecordFailure sfcNumericalFailure, "Уменьшение поправки не снизило невязку связанного сечения."
                    End If
                End If
            End If
            If Not SolveStep And allowGuideRecovery And IsArray(controlPrediction) Then
                SolveStep = TryRecoverDeformationByGuide(controlPrediction, initialLambda, guideReferenceLambda, _
                    absoluteTolerance, relativeTolerance, maxIterations, candidateLambda, guideProbes)
                guideReturnSucceeded = SolveStep
            End If
            If Not SolveStep And allowHybridRecovery Then SolveStep = TryHybridControlledField(current, currentLambda, load, _
                absoluteTolerance, relativeTolerance, maxIterations, conditionHybridRecovery, controlPrediction, initialLambda, referenceLambda, assembledPowell)
            Exit Function
        End If
        mIterations = mIterations + 1
        If candidateNorm <= candidateTolerance And GaugesVerified(candidateTolerance) Then
            PublishCandidate candidateLambda
            SolveStep = True
            Exit Function
        End If
        If mFieldSeedActive And mUseSpatialHistory And mControlActive And mIterations >= maxIterations And _
                candidateNorm > SMALL_STRAIN_MAX_NORM * candidateTolerance Then
            ' После последней разрешённой поправки готовая невязка достаточна для передачи прогноза резерву.
            RequireWallTime
            RememberFieldSeed mCandidate, candidateLambda, candidateNorm, candidateTolerance
            Exit Do
        End If
        reuseTangentNext = mControlActive And mUseSpatialHistory And HasPrincipalBoundaries And _
            Not usedRetainedTangent And fraction = 1# And candidateNorm <= 0.5 * norm And _
            Not useSteelCorrection And mIterations < maxIterations
        If reuseTangentNext Then retainedTangent = mMatrix ' Только одна дополнительная поправка; следующая обязательно пересобирает матрицу.
        useConcreteFieldTangent = False
        current = mCandidate
        currentLambda = candidateLambda
        tolerance = candidateTolerance
    Loop
    RecordFailure sfcNumericalFailure, "Достигнут лимит итераций связанного равновесия."
    Exit Function

EvaluationFailed:
    Dim number As Long, source As String, description As String
    number = Err.number: source = Err.source: description = Err.description
    If number = 18 Or number = vbObjectError + 1874 Then Err.Raise number, source, description ' Стандартная отмена Excel передаётся внешнему владельцу.
    If number = 6 Or number = 11 Then
        RecordFailure sfcNumericalFailure, "Не удалось вычислить конечную поправку поля. " & description
    Else
        RecordFailure sfcInternalError, "Ошибка сборки связанного равновесия. " & description
    End If
End Function

' Повторяет первоначальный прогноз той же управляемой CDP-пробы после отказа поиска доли.
' История, проекция и цель сохраняются; отклонённая поправка расходует одну итерацию общего бюджета.
' Материальные скобки той же принятой ревизии сохраняются; критерии силового и кинематического равновесия не меняются.
Private Sub RestartRefinedControlPrediction(ByRef prediction As Variant, ByVal initialLambda As Double, _
        ByVal failureDetails As String, ByRef current() As Double, ByRef currentLambda As Double)
    current = prediction: currentLambda = initialLambda
    mIterations = mIterations + 1
    mRefinedControlTangent = True
    mRefinedControlReason = "; повтор исходного прогноза после отказа поиска доли | Исходная проба: " & failureDetails
    mMeta.Clear: mFailureCode = sfcNone: mCandidateReady = False: mWrongControlDirection = False
End Sub

' Проверяет явно запрошенный гибридный резерв после численного отказа демпфирования пространственного CDP.
' Каждая dogleg-поправка расходует остаток maxIterations; все разностные чтения входят в mEvaluations.
' Для спектральных границ ASD и псевдодуги сохраняются их собственные правила продолжения.
' При conditionRecovery численные координаты нормируются по столбцам полной матрицы; её обновления выполняет общая гибридная схема.
' Гибридная норма проверяется на полном силовом допуске; публикация поля отдельно проверяет все усилия, связи и однозначность при фактически найденном lambda.
Private Function TryHybridControlledField(ByRef current() As Double, ByVal initialLambda As Double, ByRef load() As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maxIterations As Long, _
        Optional ByVal conditionRecovery As Boolean = False, Optional ByRef prediction As Variant, Optional ByVal predictionLambda As Double = 0#, _
        Optional ByVal referenceLambda As Double = 0#, Optional ByVal assembledPowell As Boolean = False) As Boolean
    Set mNearArcHybrid = Nothing: mNearArcIterationOffset = 0: mNearArcStrictSteps = 0
    If Not mControlActive Or mArcLoadProjection <> 0# Or Not SupportsHybridRecovery Then Exit Function
    If mCandidateReady Or mHybridActive Or mMeta.InternalStatus <> rsNumericalFailure Then Exit Function
    If mMeta.ResultCode <> rcNumericalFailure And mMeta.ResultCode <> rcSingularTangent Then Exit Function
    Dim remaining As Long: remaining = maxIterations - mIterations
    If remaining < 2 Then Exit Function ' Отклонённая поправка Ньютона и хотя бы одна новая поправка делят общий лимит.
    Dim original As CResultMeta: Set original = mMeta.clone
    Dim external() As Double, residual() As Double, matrix() As Double, resultants() As Double
    Dim originalNorm As Double, originalLambda As Double, originalCode As ESolverFailureCode, originalPoint As Long
    external = mExternal: residual = mResidual: matrix = mMatrix: resultants = mTrialResultants
    originalNorm = mLastNorm: originalLambda = mCurrentControlLambda: originalCode = mFailureCode: originalPoint = mMaterialPoint
    Dim originalLoad(1 To COMPONENT_COUNT) As Double, i As Long
    For i = 1 To COMPONENT_COUNT: originalLoad(i) = load(i): Next i
    On Error GoTo Failed
    If Not PrepareHybridScales() Then GoTo RestoreFailure
    mIterations = mIterations + 1: remaining = remaining - 1 ' Учитывается уже вычисленная, но отвергнутая поправка Ньютона.
    Dim size As Long: size = mDegreeCount + 1
    ReDim mHybridSeed(1 To size)
    Dim startField() As Double, startLambda As Double, trustOrigin As String
    startField = current: startLambda = initialLambda: trustOrigin = "последняя проба Ньютона"
    If HasASDGradientControl() And Not mEnvelopeControl And Not IsMissing(prediction) Then
        If IsArray(prediction) And predictionLambda > 0# Then
            If LBound(prediction) = 1 And UBound(prediction) = mDegreeCount Then
                startField = prediction: startLambda = predictionLambda: trustOrigin = "исходный прогноз поля"
            End If
        End If
    End If
    For i = 1 To mDegreeCount: mHybridSeed(i) = startField(i): Next i
    mHybridSeed(size) = startLambda: mHybridOriginRevision = mAcceptedRevision
    original.diagnosticDetails = original.diagnosticDetails & " | Начальное поле доверительного резерва: " & trustOrigin
    Dim coordinates() As Double, solution() As Double, field() As Double
    ReDim coordinates(1 To size): ReDim field(1 To mDegreeCount)
    Dim hybrid As New CCoupledHybridSolver, equations As ICoupledEquationSystem
    Set equations = Me
    Dim functionLimit As Long: functionLimit = CLng(CDbl(remaining + 1) * (2# * size + 1#) + remaining)
    Dim reserved As Long, ordinarySteps As Long, ordinaryCalls As Long
    If referenceLambda > 0# And remaining >= 4 And Not HasASDGradientControl() Then
        If TypeOf mResponse Is CCoupledReinforcedResponse And TypeOf mPlusResponse Is CCoupledReinforcedResponse And _
                TypeOf mMinusResponse Is CCoupledReinforcedResponse Then reserved = GeomMin(MATERIAL_RECOVERY_RESERVE, remaining \ 2)
    End If
    ordinarySteps = remaining - reserved: ordinaryCalls = functionLimit - reserved * (2 * size + 2)
    ActivateHybridContext
    Dim hybridTolerance As Double: hybridTolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    Dim Converged As Boolean
    Dim observer As ICoupledDifferenceObserver
    If reserved > 0 Then Set observer = Me
    If assembledPowell And HasASDGradientControl() And conditionRecovery Then
        ' Поворот у пика разрешается собранной касательной текущего ASD; масштаб столбцов определяется этой матрицей.
        Converged = hybrid.TrySolve(equations, coordinates, ordinaryCalls, ordinarySteps, hybridTolerance, _
            0.0000000001, 100#, solution, relativeDifferenceStep:=0#, automaticScaling:=True)
    ElseIf HasASDGradientControl() Then
        mHybridAbsoluteTolerance = absoluteTolerance: mHybridRelativeTolerance = relativeTolerance
        If mNearArcAbsoluteTolerance > 0# Or mNearArcRelativeTolerance > 0# Then
            Set mNearArcHybrid = hybrid: mNearArcIterationOffset = mIterations
            mNearArcStrictSteps = maxIterations \ 2 ' Первая половина общего бюджета сохраняет строгую приёмку; физические допуски не меняются.
        End If
        Dim acceptance As ICoupledEquationAcceptance: Set acceptance = Me
        Dim firstHybridSteps As Long, firstHybridCalls As Long, firstHybridMatrices As Long
        Converged = hybrid.TrySolveLeastSquaresTrust(equations, coordinates, ordinaryCalls, ordinarySteps, _
            hybridTolerance, solution, relativeDifferenceStep:=0#, initialRadius:=0.2, acceptance:=acceptance, restartOnRejectedAcceptance:=True)
        If Not Converged And hybrid.StopCode = 6 And ordinarySteps - hybrid.steps >= 2 And ordinaryCalls - hybrid.FunctionCalls >= 2 Then
            firstHybridSteps = hybrid.steps: firstHybridCalls = hybrid.FunctionCalls: firstHybridMatrices = hybrid.JacobianCalls
            If Not mNearArcHybrid Is Nothing Then mNearArcIterationOffset = mIterations + firstHybridSteps
            original.diagnosticDetails = original.diagnosticDetails & " | Повтор исходного прогноза с радиусом 1 после неполной силовой приёмки; первый радиус 0.2; поправок " & _
                CStr(firstHybridSteps) & "; чтений функции " & CStr(firstHybridCalls)
            If mAcceptedRevision <> mHybridOriginRevision Then Err.Raise 5, "CCoupledNewtonSolver", "Принятая история изменилась перед повтором доверительного решения."
            ReDim coordinates(1 To size) ' Нулевые нормированные координаты возвращают тот же исходный прогноз; найденное частичное поле не используется как новый старт.
            Converged = hybrid.TrySolveLeastSquaresTrust(equations, coordinates, ordinaryCalls - firstHybridCalls, ordinarySteps - firstHybridSteps, _
                hybridTolerance, solution, relativeDifferenceStep:=0#, initialRadius:=1#, acceptance:=acceptance)
        End If ' Управляющее уравнение сохраняется в полной системе; его фактическая невязка проверяется при публикации поля.
    Else
    Converged = hybrid.TrySolve(equations, coordinates, ordinaryCalls, ordinarySteps, hybridTolerance, _
        0.00000000001, 0.2, solution, relativeDifferenceStep:=HYBRID_DIFFERENCE_STEP, _
        automaticScaling:=conditionRecovery, freshJacobian:=False, captureDifferenceBracket:=(reserved > 0), _
        differenceObserver:=observer, completeNewtonLineSearch:=(reserved > 0))
    End If
    Set mNearArcHybrid = Nothing: mNearArcIterationOffset = 0: mNearArcStrictSteps = 0
    mHybridActive = False
    mIterations = mIterations + firstHybridSteps + hybrid.steps
    mHybridSteps = mHybridSteps + firstHybridSteps + hybrid.steps: mHybridMatrices = mHybridMatrices + firstHybridMatrices + hybrid.JacobianCalls
    mHybridEvaluations = mHybridEvaluations + firstHybridCalls + hybrid.FunctionCalls
    original.diagnosticDetails = original.diagnosticDetails & " | Гибридный резерв: код остановки " & CStr(hybrid.StopCode) & _
        "; принятых поправок " & CStr(hybrid.acceptedSteps) & "; лучшая невязка " & CStr(hybrid.BestResidual)
    If Len(hybrid.ArithmeticDiagnostic) > 0 Then original.diagnosticDetails = original.diagnosticDetails & " | " & hybrid.ArithmeticDiagnostic
    If mFailureCode <> sfcNone And mFailureCode <> sfcNumericalFailure And mFailureCode <> sfcSingularTangent Then
        RecordFailure mFailureCode, "Материальная проба глобальной касательной не может быть исправлена уменьшением поправки."
        Exit Function
    End If
    If Not hybrid.HasBestPoint Then GoTo RestoreFailure
    For i = 1 To mDegreeCount: field(i) = mHybridSeed(i) + mHybridScales(i) * solution(i): Next i
    Dim Lambda As Double: Lambda = mHybridSeed(size) + mHybridScales(size) * solution(size)
    If mAcceptedRevision <> mHybridOriginRevision Then Err.Raise 5, "CCoupledNewtonSolver", "Принятая история изменилась во время гибридного решения."
    SetControlledLoad Lambda, load
    If Not Evaluate(field, False) Then
        If mFailureCode <> sfcNumericalFailure And mFailureCode <> sfcSingularTangent Then
            RecordFailure mFailureCode, "Не удалось записать материальную пробу итогового гибридного поля."
            Exit Function
        End If
        GoTo RestoreFailure
    End If
    Dim tolerance As Double: tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    Dim unresolved As Boolean
    If referenceLambda > 0# Then unresolved = (Lambda <= referenceLambda + 8# * relativeTolerance * (1# + Abs(referenceLambda)))
    Dim testGateNorm As Double: testGateNorm = EquilibriumNorm(load, field)
    TestRememberHybridGate hybrid, field, load, Lambda, hybridTolerance, tolerance, testGateNorm
    If testGateNorm > tolerance Or Not GaugesVerified(tolerance) Or unresolved Then
        If TryPublishNearArcCandidate(field, Lambda, load, unresolved, testGateNorm, original.diagnosticDetails) Then
            TryHybridControlledField = True
            Exit Function
        End If
        If unresolved Then original.diagnosticDetails = original.diagnosticDetails & "; пробный множитель не даёт различимого приращения от принятого lambda: " & CStr(referenceLambda)
        If referenceLambda > 0# And Not IsMissing(prediction) Then
            If Not IsEmpty(prediction) Then
                Dim materialDetails As String
                If TryDifferenceMaterialField(hybrid, prediction, predictionLambda, load, absoluteTolerance, relativeTolerance, _
                        maxIterations, functionLimit - firstHybridCalls - hybrid.FunctionCalls - 1, referenceLambda, materialDetails) Then
                    mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | Исходная численная проба: " & original.diagnosticDetails
                    TryHybridControlledField = True
                    Exit Function
                End If
                If Len(materialDetails) > 0 Then original.diagnosticDetails = original.diagnosticDetails & " | " & materialDetails
                If mFailureCode <> sfcNone And mFailureCode <> sfcNumericalFailure And mFailureCode <> sfcSingularTangent Then
                    RecordFailure mFailureCode, "Материальная проба разностного перехода не дала допустимого отклика."
                    Exit Function
                End If
            End If
        End If
        GoTo RestoreFailure
    End If
    mCandidate = field: PublishCandidate Lambda
    mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; равновесие подтверждено после гибридного резерва" & _
        " | Исходная численная проба: " & original.diagnosticDetails
    TryHybridControlledField = True
    Exit Function
RestoreFailure:
    Set mNearArcHybrid = Nothing: mNearArcIterationOffset = 0: mNearArcStrictSteps = 0
    mHybridActive = False: mCandidateReady = False: Set mMeta = original
    mExternal = external: mResidual = residual: mMatrix = matrix: mTrialResultants = resultants
    mLastNorm = originalNorm: mCurrentControlLambda = originalLambda: mFailureCode = originalCode: mMaterialPoint = originalPoint
    For i = 1 To COMPONENT_COUNT: load(i) = originalLoad(i): Next i
    If mHybridEvaluations > 0 Then mMeta.diagnosticDetails = DiagnosticSummary() & _
        "; гибридный резерв не подтвердил равновесие | Исходная численная проба: " & original.diagnosticDetails
    Exit Function
Failed:
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    errorNumber = Err.number: errorSource = Err.source: errorDescription = Err.description
    Set mNearArcHybrid = Nothing: mNearArcIterationOffset = 0: mNearArcStrictSteps = 0
    mHybridActive = False
    If errorNumber = 6 Or errorNumber = 11 Then Resume RestoreFailure
    Err.Raise errorNumber, errorSource, errorDescription
End Function

' Использует фактически вычисленное разностное пересечение и исходный прогноз только в оставшемся бюджете того же шага.
' История не принимается; новый контроль публикуется после полной силовой проверки и оценки точности lambda.
Private Function TryDifferenceMaterialField(ByVal observed As CCoupledHybridSolver, ByRef prediction As Variant, _
        ByVal predictionLambda As Double, ByRef load() As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal maxIterations As Long, ByVal functionBudget As Long, ByVal referenceLambda As Double, ByRef details As String) As Boolean
    details = vbNullString
    If Not (TypeOf mResponse Is CCoupledReinforcedResponse And TypeOf mPlusResponse Is CCoupledReinforcedResponse And _
            TypeOf mMinusResponse Is CCoupledReinforcedResponse) Then Exit Function
    Dim remaining As Long: remaining = maxIterations - mIterations
    Dim size As Long: size = mDegreeCount + 1
    details = "Материальный резерв: осталось поправок " & CStr(remaining) & "; чтений " & CStr(functionBudget)
    If remaining < 2 Or functionBudget < 2 * size + 4 Then Exit Function
    Dim before() As Double, after() As Double, score As Double, column As Long, i As Long
    If Not observed.CopyDifferenceBracket(before, after, score, column) Then
        details = details & "; подтверждённого разностного пересечения нет"
        Exit Function
    End If
    Dim first() As Double, last() As Double, seed() As Double
    ReDim first(1 To mDegreeCount): ReDim last(1 To mDegreeCount)
    seed = prediction
    If LBound(seed) <> 1 Or UBound(seed) <> mDegreeCount Then Err.Raise 5, "CCoupledNewtonSolver", "Размер прогноза материального перехода не совпадает с полем."
    For i = 1 To mDegreeCount
        first(i) = mHybridSeed(i) + mHybridScales(i) * before(i)
        last(i) = mHybridSeed(i) + mHybridScales(i) * after(i)
    Next i
    Dim station As TYieldStation
    If Not FirstYieldCrossing(first, last, station) Then Exit Function
    Dim target As Double
    If Not PredictedMaterialLevel(station, seed, target) Then Exit Function
    details = "Разностный переход: точка " & CStr(station.point) & "; станция " & CStr(station.side) & "; столбец " & CStr(column) & _
        "; уровень, МПа: " & CStr(target) & "; осталось поправок: " & CStr(remaining)
    Dim originalProjection() As Double, originalTarget As Double, originalConsistent As Boolean
    originalProjection = mControlProjection: originalTarget = mTargetControl: originalConsistent = mConsistentControl
    Dim errorNumber As Long, errorSource As String, errorText As String
    On Error GoTo Failed
    ReDim mHybridSeed(1 To size)
    For i = 1 To mDegreeCount: mHybridSeed(i) = seed(i): Next i
    mHybridSeed(size) = predictionLambda: mHybridOriginRevision = mAcceptedRevision
    ActivateHybridContext
    Dim scalar As ICoupledScalarConstraint: Set scalar = CreateMaterialConstraint(station.point, station.side, station.principalIndex, target)
    If scalar Is Nothing Then GoTo Restore
    Dim zero() As Double, gradient() As Double, value As Double, largest As Double
    ReDim zero(1 To size)
    If Not scalar.TryEvaluate(zero, True, value, gradient) Then GoTo Restore
    For i = 1 To mGaugeStart - 1: largest = GeomMax(largest, Abs(gradient(i))): Next i
    If largest = 0# Then GoTo Restore
    Dim projected As New CCoupledConstraintEquations, equations As ICoupledEquationSystem
    projected.Initialize Me, scalar, zero, YIELD_ROOT_TOLERANCE, 16
    Set equations = projected
    Dim solver As New CCoupledHybridSolver, solution() As Double, mapped() As Double, solved As Boolean
    solved = solver.TrySolve(equations, zero, functionBudget - 2, remaining, absoluteTolerance, 0.00000000001, 0.2, solution, _
        relativeDifferenceStep:=HYBRID_DIFFERENCE_STEP, automaticScaling:=True, freshJacobian:=True)
    mIterations = mIterations + solver.steps
    mHybridSteps = mHybridSteps + solver.steps: mHybridMatrices = mHybridMatrices + solver.JacobianCalls
    mHybridEvaluations = mHybridEvaluations + solver.FunctionCalls
    details = details & "; использовано поправок: " & CStr(solver.steps) & "; чтений: " & CStr(solver.FunctionCalls) & _
        "; лучшая невязка, МПа: " & CStr(solver.BestResidual)
    If Not solver.HasBestPoint Then GoTo Restore
    If Not projected.TryMap(solution, mapped) Then GoTo Restore
    If Not scalar.TryEvaluate(mapped, True, value, gradient) Then GoTo Restore
    Dim field() As Double, projection() As Double, Lambda As Double, coordinate As Double
    ReDim field(1 To mDegreeCount): ReDim projection(1 To mDegreeCount)
    For i = 1 To mDegreeCount: field(i) = mHybridSeed(i) + mHybridScales(i) * mapped(i): Next i
    Lambda = mHybridSeed(size) + mHybridScales(size) * mapped(size)
    For i = 1 To mGaugeStart - 1
        projection(i) = gradient(i) / (mHybridScales(i) * mReferenceModulus)
        coordinate = coordinate + projection(i) * field(i)
    Next i
    mHybridActive = False: mControlProjection = projection: mTargetControl = coordinate
    mConsistentControl = (station.principalIndex = 0)
    SetControlledLoad Lambda, load
    If Not Evaluate(field, False) Then GoTo Restore
    Dim tolerance As Double: tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    If EquilibriumNorm(load, field) > tolerance Or Not GaugesVerified(tolerance) Then GoTo Restore
    mCandidate = field: PublishCandidate Lambda
    Dim uncertainty As Double
    If Not TrialLambdaUncertainty(absoluteTolerance, relativeTolerance, uncertainty) Then GoTo Restore
    If referenceLambda > 0# Then
        If Lambda <= referenceLambda + 8# * relativeTolerance * (1# + Abs(referenceLambda)) + uncertainty Then GoTo Restore
    End If
    mRecoveredProjection = projection: mRecoveredControlReady = True: mRecoveredControlUncertainty = uncertainty
    mYieldRecoveryTried = True
    mMeta.diagnosticDetails = DiagnosticSummary() & "; равновесие восстановлено по разностному материальному переходу; точка: " & _
        CStr(station.point) & "; станция: " & CStr(station.side) & "; материальная координата, МПа: " & CStr(target)
    TryDifferenceMaterialField = True
    Exit Function
Restore:
    mHybridActive = False: mCandidateReady = False: mRecoveredControlReady = False: mRecoveredControlUncertainty = 0#
    mControlProjection = originalProjection: mTargetControl = originalTarget: mConsistentControl = originalConsistent
    On Error GoTo 0
    If errorNumber <> 0 Then Err.Raise errorNumber, errorSource, errorText
    Exit Function
Failed:
    errorNumber = Err.number: errorSource = Err.source: errorText = Err.description
    Resume Restore
End Function

' Подтверждает материалом разностную пробу в действующем контексте; обычные уравнения и принятая история остаются неизменными.
Private Function ICoupledDifferenceObserver_AcceptBracket(ByRef before() As Double, ByRef after() As Double) As Boolean
    If Not mHybridActive Or mAcceptedRevision <> mHybridOriginRevision Then Exit Function
    If Not (TypeOf mResponse Is CCoupledReinforcedResponse And TypeOf mPlusResponse Is CCoupledReinforcedResponse And _
            TypeOf mMinusResponse Is CCoupledReinforcedResponse) Then Exit Function
    Dim first() As Double, last() As Double, i As Long
    ReDim first(1 To mDegreeCount): ReDim last(1 To mDegreeCount)
    For i = 1 To mDegreeCount
        first(i) = mHybridSeed(i) + mHybridScales(i) * before(i)
        last(i) = mHybridSeed(i) + mHybridScales(i) * after(i)
    Next i
    Dim station As TYieldStation, point As Long, side As Long
    For point = 1 To mSection.ConcretePointCount
        For side = -1 To 1
            If ReadYieldCrossing(point, side, first, last, station) Then
                ICoupledDifferenceObserver_AcceptBracket = True
                Exit Function
            End If
        Next side
    Next point
End Function

' Переносит размер исходного прогноза на выбранную координату по максимальному нагружению действительных бетонных точек.
' Это численная мера шага; она не меняет диаграммы, направление силовой траектории или критерии предельного состояния.
Private Function PredictedMaterialLevel(ByRef selected As TYieldStation, ByRef prediction() As Double, ByRef target As Double) As Boolean
    Dim strain(1 To COMPONENT_COUNT) As Double, unused(1 To COMPONENT_COUNT) As Double, before As Double, after As Double
    YieldStrain selected.point, selected.side, mAccepted, strain
    If Not ReadTransitionValue(selected, strain, before, unused, False) Then Exit Function
    YieldStrain selected.point, selected.side, prediction, strain
    If Not ReadTransitionValue(selected, strain, after, unused, False) Then Exit Function
    Dim direction As Double: direction = Sgn(after - before)
    If direction = 0# Then Exit Function
    Dim largest As Double, loading As Double, probe As TYieldStation, point As Long, side As Long, acceptedValue As Double
    acceptedValue = before
    For point = 1 To mSection.ConcretePointCount
        For side = -1 To 1
            probe.point = point: probe.side = side: probe.principalIndex = selected.principalIndex
            YieldStrain point, side, mAccepted, strain
            If Not ReadTransitionValue(probe, strain, before, unused, False) Then Exit Function
            YieldStrain point, side, prediction, strain
            If Not ReadTransitionValue(probe, strain, after, unused, False) Then Exit Function
            loading = direction * (after - before)
            If loading > largest Then largest = loading
        Next side
    Next point
    If largest <= 0# Then Exit Function
    target = acceptedValue + direction * largest
    PredictedMaterialLevel = True
End Function

' Разрешает полный разностный резерв пространственной истории; материальные разрывы остаются в проверяемой системе.
' Псевдодуга и действующая мера дополнительно проверяются в самой управляемой пробе.
Friend Property Get SupportsHybridRecovery() As Boolean
    If Not mUseSpatialHistory Then Exit Property
    SupportsHybridRecovery = True
End Property



' Готовит неизменные масштабы геометрических координат только при первом запросе резерва.
' Повторная Initialize сбрасывает подготовку; нагрузка и материальная история в масштабы не входят.
Private Function PrepareHybridScales() As Boolean
    If mHybridScalesReady Then PrepareHybridScales = True: Exit Function
    ReDim mHybridScales(1 To mDegreeCount + 1)
    Dim unit() As Double: ReDim unit(1 To mDegreeCount)
    Dim strain(1 To COMPONENT_COUNT) As Double, slope(1 To COMPONENT_COUNT) As Double
    Dim degree As Long, point As Long, component As Long, largest As Double
    For degree = 1 To mGaugeStart - 1
        unit(degree) = 1#: largest = 0#
        For point = 1 To mPointCount
            mSection.PointStrain point, unit, strain: mSection.AxialGradientAtPoint point, unit, slope
            For component = 1 To COMPONENT_COUNT
                largest = GeomMax(largest, Abs(strain(component)) + SPATIAL_HALF_STEP * Abs(slope(component)))
            Next component
        Next point
        If largest = 0# Then Exit Function
        mHybridScales(degree) = HYBRID_STRAIN_SCALE / largest: unit(degree) = 0#
    Next degree
    For degree = mGaugeStart To mDegreeCount + 1: mHybridScales(degree) = HYBRID_AUXILIARY_SCALE: Next degree
    mHybridScalesReady = True: PrepareHybridScales = True
End Function

' Читающий интерфейс полной управляемой системы в подготовленных координатах.
' Пробы не записывают материал; итоговый кандидат проходит отдельную штатную проверку перед публикацией.
Private Function ICoupledEquationSystem_TryEvaluate(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    If mJointPlaneActive Then
        ICoupledEquationSystem_TryEvaluate = ReadJointArcEquations(coordinates, withJacobian, residual, jacobian)
    Else
        ICoupledEquationSystem_TryEvaluate = ReadEquationSystem(coordinates, withJacobian, residual, jacobian, False)
    End If
End Function

' Строит читающую касательную на той же материальной ветви с уменьшенным локальным возмущением.
' Уточнение меняет только производную; невязка, история и условия силовой приёмки сохраняются.
Friend Function TryReadBranchLinearization(ByRef coordinates() As Double, ByRef residual() As Double, _
        ByRef jacobian() As Double) As Boolean
    TryReadBranchLinearization = ReadEquationSystem(coordinates, True, residual, jacobian, True)
End Function

' В пространственной управляемой системе материальные вклады заканчиваются перед строками связей.
' Читает эти строки и столбцы из того же линейного оператора и с той же нормировкой.
Friend Function TryReadHybridGaugeBlocks(ByRef coordinates() As Double, ByVal physical As Long, ByVal gauges As Long, _
        ByRef coupling() As Double, ByRef constraints() As Double, ByRef rhs() As Double) As Boolean
    If EquationContext = 0 Or mFixedForceEquations Or Not mUseSpatialHistory Then Exit Function
    If physical <> mGaugeStart - 1 Or gauges <> mDegreeCount - physical Then Exit Function
    If WallTimeExpired Then Exit Function
    Dim field() As Double, residual() As Double, linearized() As Double
    Dim load(1 To COMPONENT_COUNT) As Double, factor As Double, i As Long, j As Long, row As Long
    ReadEquationField coordinates, field, factor
    SetControlledLoad factor, load
    mSection.StartEquations field, mExternal, residual, linearized, True
    ReDim coupling(1 To gauges, 1 To physical), constraints(1 To gauges, 1 To physical), rhs(1 To gauges)
    For j = 1 To gauges
        row = physical + j: rhs(j) = -(residual(row) * mReferenceModulus)
        For i = 1 To physical
            coupling(j, i) = linearized(row, i) * mHybridScales(row)
            constraints(j, i) = linearized(i, row) * mHybridScales(i)
            constraints(j, i) = constraints(j, i) * mReferenceModulus
        Next i
    Next j
    TryReadHybridGaugeBlocks = True
End Function

' Возвращает производную по множителю в строках равновесия и аффинного управления.
Friend Function TryReadHybridAffineLoadColumn(ByRef mechanical() As Double, ByRef control As Double) As Boolean
    If EquationContext = 0 Or mFixedForceEquations Or mSpatialArcRadius > 0# Or Not mScalarControl Is Nothing Then Exit Function
    If WallTimeExpired Then Exit Function
    Dim physical As Long, degree As Long, loadScale As Double
    physical = mGaugeStart - 1: loadScale = mHybridScales(mDegreeCount + 1)
    ReDim mechanical(1 To physical)
    For degree = 1 To physical: mechanical(degree) = -mDirectionEquations(degree) * loadScale: Next degree
    control = (mArcLoadProjection * mReferenceModulus) * loadScale
    TryReadHybridAffineLoadColumn = True
End Function

' Собирает нормированные уравнения одного неизменного контекста; уточнённая ветвь применяется только к запрошенной касательной.
Private Function ReadEquationSystem(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double, ByVal refinedBranch As Boolean, Optional ByVal centeredProbe As Boolean = False, _
        Optional ByVal steelOrientation As Long = 0) As Boolean
    If Not mHybridActive Or mAcceptedRevision <> mHybridOriginRevision Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Нет действующего неизменённого контекста гибридной пробы."
    Dim size As Long: size = mDegreeCount + 1
    If mFixedForceEquations Then size = mDegreeCount
    If LBound(coordinates) <> 1 Or UBound(coordinates) <> size Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Размер гибридной координаты не совпадает с системой равновесия."
    Dim field() As Double, load(1 To COMPONENT_COUNT) As Double, Lambda As Double, i As Long, j As Long
    ReDim field(1 To mDegreeCount): ReDim residual(1 To size)
    For i = 1 To mDegreeCount: field(i) = mHybridSeed(i) + mHybridScales(i) * coordinates(i): Next i
    If Not mFixedForceEquations Then
        Lambda = mHybridSeed(size) + mHybridScales(size) * coordinates(size)
        SetControlledLoad Lambda, load
    End If
    If Not Evaluate(field, withJacobian, recordTrial:=False, consistentBranch:=refinedBranch, refinedBranch:=refinedBranch, _
            forceEquationsOnly:=HasPrincipalBoundaries, centeredProbe:=centeredProbe) Then Exit Function ' Нулевой вес не входит в уравнения; управляющая граница читается отдельно, а публикация проверяет все точки.
    For i = 1 To mDegreeCount
        residual(i) = mResidual(i)
        If i >= mGaugeStart Then residual(i) = residual(i) * mReferenceModulus
    Next i
    If Not mFixedForceEquations Then residual(size) = ControlResidual(field)
    Dim scalarValue As Double, scalarGradient() As Double
    If Not mScalarControl Is Nothing Then
        If WallTimeExpired Then Exit Function
        If Not mScalarControl.TryEvaluate(coordinates, withJacobian, scalarValue, scalarGradient) Then Exit Function
        residual(size) = scalarValue
    End If
    If withJacobian Then
        If steelOrientation <> 0 And Not mSteelCorrector Is Nothing Then
            If mSteelCorrector.OrientYieldTangent(field, steelOrientation, mMatrix) Then mMinimaxAtCorner = True
        End If
        If mFixedForceEquations Then
            jacobian = mMatrix
        Else
            BuildControlledMatrix jacobian, size, field
        End If
        ' Первый индекс массива непрерывен. Масштаб множителя связи применяется вторым множителем.
        For i = 1 To size
            For j = 1 To size: jacobian(j, i) = jacobian(j, i) * mHybridScales(j): Next j
        Next i
        For i = mGaugeStart To mDegreeCount
            For j = 1 To size: jacobian(j, i) = jacobian(j, i) * mReferenceModulus: Next j
        Next i
        If Not mScalarControl Is Nothing Then
            For j = 1 To size: jacobian(j, size) = scalarGradient(j): Next j
        End If
    End If
    If mCacheMaterialTrial And Not withJacobian And Not mFixedForceEquations Then
        If HasPrincipalBoundaries And mUseSpatialHistory And mFieldConstraint Is Nothing And mScalarControl Is Nothing Then
            mCompletionField = field: mCompletionLambda = Lambda
            mCompletionRevision = mAcceptedRevision: mCompletionContext = mEquationContext
            mCompletionReady = True
        End If
    End If
    ReadEquationSystem = True
End Function

' Открывает новую личность читающих уравнений; счётчик не сбрасывается при повторной подготовке того же объекта решателя.
Private Sub ActivateHybridContext()
    If mEquationContext = 2147483647 Then Err.Raise 6, "CCoupledNewtonSolver", "Исчерпан счётчик контекстов читающих уравнений."
    mEquationContext = mEquationContext + 1: mHybridActive = True
End Sub

' Возвращает личность только действующего неизменённого контекста нормированных уравнений.
Friend Property Get EquationContext() As Long
    If mHybridActive And mAcceptedRevision = mHybridOriginRevision Then EquationContext = mEquationContext
End Property

' Проверяет контекст и историю без округлённых ключей или повторного использования изменяемого состояния.
Friend Function MatchesEquationContext(ByVal context As Long, ByVal revision As Long) As Boolean
    MatchesEquationContext = (context > 0 And EquationContext = context And mAcceptedRevision = revision)
End Function

' Отображает действующие нормированные координаты в физическое поле; закрытая или чужая история запрещена.
Friend Sub ReadEquationField(ByRef coordinates() As Double, ByRef field() As Double, ByRef factor As Double)
    If EquationContext = 0 Then Err.Raise 5, "CCoupledNewtonSolver", "Нет действующего контекста отображения поля."
    Dim size As Long: size = mDegreeCount + 1
    If mFixedForceEquations Then size = mDegreeCount
    If LBound(coordinates) <> 1 Or UBound(coordinates) <> size Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Размер нормированной координаты не совпадает с решателем."
    ReDim field(1 To mDegreeCount)
    Dim i As Long
    For i = 1 To mDegreeCount: field(i) = mHybridSeed(i) + mHybridScales(i) * coordinates(i): Next i
    factor = 0#
    If Not mFixedForceEquations Then _
        factor = mHybridSeed(mDegreeCount + 1) + mHybridScales(mDegreeCount + 1) * coordinates(mDegreeCount + 1)
End Sub

' Передаёт масштаб одной нормированной координаты только из действующего неизменённого контекста.
' Он используется при преобразовании производной физической управляющей величины в строку общей матрицы.
Friend Function EquationCoordinateScale(ByVal degree As Long) As Double
    If EquationContext = 0 Then Err.Raise 5, "CCoupledNewtonSolver", "Нет действующего контекста масштаба координаты."
    If degree < 1 Or degree > mDegreeCount + 1 Then Err.Raise 5, "CCoupledNewtonSolver", "Индекс масштаба координаты вне системы равновесия."
    EquationCoordinateScale = mHybridScales(degree)
End Function

' Подготавливает геометрические веса численной координаты только для трёх CDP-историй одного сечения.
Private Function PrepareEnvelopeCoordinate() As Boolean
    If Not mUseSpatialHistory Then Exit Function
    If mSection.ConcretePointCount < 1 Then Exit Function
    If Not mEnvelope Is Nothing Then PrepareEnvelopeCoordinate = True: Exit Function
    If Not (TypeOf mResponse Is CCoupledReinforcedResponse And TypeOf mMinusResponse Is CCoupledReinforcedResponse And _
            TypeOf mPlusResponse Is CCoupledReinforcedResponse) Then Exit Function
    Dim central As CCoupledReinforcedResponse, negative As CCoupledReinforcedResponse, positive As CCoupledReinforcedResponse
    Set central = mResponse: Set negative = mMinusResponse: Set positive = mPlusResponse
    If central.EnvelopeReferenceStress <= 0# Then Exit Function
    If central.EnvelopeReferenceStress <> negative.EnvelopeReferenceStress Or central.EnvelopeReferenceStress <> positive.EnvelopeReferenceStress Then Exit Function
    Set mEnvelope = New CCoupledEnvelopeEquations
    mEnvelope.Initialize Nothing, mSection, central, negative, positive, SPATIAL_HALF_STEP, mReferenceModulus / central.EnvelopeReferenceStress ' Геометрический кэш не хранит обратную ссылку на решатель.
    PrepareEnvelopeCoordinate = True
End Function

' Читает живую принятую координату либо координату целиком проверенного кандидата без повторного материального расчёта.
Friend Function TryReadEnvelopeCoordinate(ByVal accepted As Boolean, ByRef value As Double) As Boolean
    If Not accepted Then RequireCandidate
    If Not PrepareEnvelopeCoordinate() Then Exit Function
    TryReadEnvelopeCoordinate = mEnvelope.TryBufferedCoordinate(accepted, value)
End Function

' Возвращает две последовательные принятые H и независимое предыдущее поле той же ревизии, включая восстановленную историю.
' Пара не вычисляется из старого поля при новой истории: она снимается из буферов перед каждым принятием.
Friend Function TryAcceptedEnvelopeSegment(ByRef previous() As Double, ByRef before As Double, ByRef after As Double) As Boolean
    If Not mEnvelopePairReady Or mEnvelopePairRevision <> mAcceptedRevision Then Exit Function
    previous = mEnvelopePreviousField: before = mEnvelopeBefore: after = mEnvelopeAfter
    TryAcceptedEnvelopeSegment = True
End Function

' Читает H принятой позиции текущего полного пути без повторного возврата материала.
' Вызывающий сохраняет порядок всех принятых полей; сброс и воспроизведение пути полностью заменяют этот численный журнал.
Friend Function TryReadAcceptedEnvelopeAt(ByVal index As Long, ByVal expectedCount As Long, ByRef value As Double) As Boolean
    If Not mEnvelopePathReady Or Not mEnvelopePairReady Or mEnvelopePairRevision <> mAcceptedRevision Then Exit Function
    If expectedCount <> mEnvelopePathCount Or index < 1 Or index > mEnvelopePathCount Then Exit Function
    value = mEnvelopePath(index): TryReadAcceptedEnvelopeAt = True
End Function

' Читает H заданного поля от текущей принятой истории без изменения пробных буферов; вызывающий отвечает за выбор этой истории.
Friend Function TryEnvelopeCoordinateAt(ByRef field() As Double, ByRef value As Double) As Boolean
    If Not PrepareEnvelopeCoordinate() Then Exit Function
    TryEnvelopeCoordinateAt = mEnvelope.TryCoordinate(field, value)
End Function

' Снимает точную пару до обмена материальных буферов. Неудача отключает только прогноз H, не меняя принимаемое равновесие.
Private Sub PrepareAcceptedEnvelopeSegment()
    mEnvelopePathCount = mEnvelopePathCount + 1
    mEnvelopePairReady = False
    If Not PrepareEnvelopeCoordinate() Then mEnvelopePathReady = False: Exit Sub
    If Not mEnvelope.TryBufferedCoordinate(True, mEnvelopeBefore) Then mEnvelopePathReady = False: Exit Sub
    If Not mEnvelope.TryBufferedCoordinate(False, mEnvelopeAfter) Then mEnvelopePathReady = False: Exit Sub
    mEnvelopePreviousField = mAccepted: mEnvelopePairRevision = mAcceptedRevision + 1
    mEnvelopePairReady = True
    If mEnvelopePathReady Then
        If mEnvelopePathCount = 1 Then
            ReDim mEnvelopePath(1 To 32)
        ElseIf mEnvelopePathCount > UBound(mEnvelopePath) Then
            ReDim Preserve mEnvelopePath(1 To 2 * UBound(mEnvelopePath)) ' Рост буфера не копирует весь путь при каждом принятии.
        End If
        mEnvelopePath(mEnvelopePathCount) = mEnvelopeAfter
    End If
End Sub

' Даёт исходный уровень H и его разрешение при фактической принятой нагрузке; материала и истории не меняет.
Friend Function TryEnvelopeControlState(ByRef baseLoad() As Double, ByRef direction() As Double, ByVal Lambda As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByRef value As Double, ByRef resolution As Double) As Boolean
    If mCandidateReady Or mHybridActive Then Err.Raise 5, "CCoupledNewtonSolver", "Перед чтением материального управления завершите предыдущую пробу."
    If Not PrepareEnvelopeCoordinate() Then Exit Function
    ConfigureControlledLoad baseLoad, direction
    Dim load(1 To COMPONENT_COUNT) As Double
    SetControlledLoad Lambda, load
    If Not mEnvelope.TryBufferedCoordinate(True, value) Then Exit Function
    resolution = EquilibriumTolerance(absoluteTolerance, relativeTolerance) / mEnvelope.RowScale
    TryEnvelopeControlState = True
End Function

' Сообщает только о проверенном повороте последнего действующего материального кандидата.
Friend Property Get EnvelopeTurnVerified() As Boolean
    EnvelopeTurnVerified = mCandidateReady And mEnvelopeHalfConfirmed
End Property

' Решает один уровень H методом Ньютона, затем доверительной поправкой с собственной и полной разностной касательными.
' При увеличенном шаге соседний уровень может дать новый прогноз; его решение не принимается в историю.
' Все способы, соседний уровень и итоговая проверка расходуют общий бюджет итераций и вызовов.
Private Function SolveEnvelopeTarget(ByRef seed() As Double, ByVal seedLambda As Double, ByVal target As Double, _
        ByVal tolerance As Double, ByVal remaining As Long, ByRef field() As Double, ByRef Lambda As Double, _
        Optional ByVal ownOnly As Boolean = False, Optional ByVal maximumFunctionCalls As Long = 0, Optional ByVal originLambda As Double = -1#) As Boolean
    If remaining < 1 Or Not PrepareHybridScales() Then Exit Function
    If originLambda < 0# Then Err.Raise 5, "CCoupledNewtonSolver", "Для H-прогноза требуется множитель принятого исходного состояния."
    Dim size As Long: size = mDegreeCount + 1
    Dim i As Long
    On Error GoTo Failed
    Dim wrapper As CCoupledEnvelopeEquations, equations As ICoupledEquationSystem
    Dim startCoordinates() As Double, solution() As Double, residual() As Double, matrix() As Double, maximum As Double
    ReDim startCoordinates(1 To size)
    Dim solver As CCoupledHybridSolver, solved As Boolean, pass As Long, budget As Long, usedSteps As Long
    Dim maximumCalls As Long, usedCalls As Long, calls As Long, ownMatrix As Boolean, method As String
    Dim growthSeedReady As Boolean, functionBudget As Long
    maximumCalls = CLng((2# * size + 1#) * (remaining + 1#) + remaining)
    If maximumFunctionCalls > 0 Then maximumCalls = GeomMin(maximumCalls, maximumFunctionCalls)
    If maximumCalls < 3 Then Exit Function
    PrepareEnvelopeNewtonSeed seed, seedLambda
    usedCalls = 1 ' Согласование начального множителя Ньютона вычисляет материал один раз в общем бюджете.
    For pass = 1 To 3
        If pass > 1 And ownOnly Then Exit For
        If pass = 2 Then
            growthSeedReady = TryEnvelopeNeighborPrediction(seed, seedLambda, target, tolerance, _
                remaining, maximumCalls, usedSteps, usedCalls, originLambda, startCoordinates)
            If Not growthSeedReady Then PrepareEnvelopeEquationSeed seed, seedLambda, originLambda, startCoordinates
        End If
        budget = remaining - usedSteps
        If budget < 1 Or maximumCalls - usedCalls < 2 Then Exit For
        ownMatrix = (pass <= 2)
        If pass < 3 And Not ownOnly Then budget = GeomMax(1, budget \ 2) ' Каждый резерв получает только часть оставшихся поправок.
        functionBudget = maximumCalls - usedCalls - 1
        If pass = 1 Then functionBudget = functionBudget - budget ' В Newton счётчик функции не включает отдельные чтения собственной касательной.
        If functionBudget < 1 Then Exit For
        Set wrapper = mEnvelope.AtTarget(Me, target, ownMatrix): Set equations = wrapper
        Set solver = New CCoupledHybridSolver
        If pass = 1 Then
            method = "собственная касательная Newton"
            solved = solver.TrySolve(equations, startCoordinates, functionBudget, budget, _
                tolerance, 0.00000000001, 0.2, solution, automaticScaling:=True, freshJacobian:=True, completeNewtonLineSearch:=True)
        ElseIf ownMatrix Then
            method = "доверительная область QR, собственная касательная"
            solved = solver.TrySolveLeastSquaresTrust(equations, startCoordinates, functionBudget, budget, _
                tolerance, solution, relativeDifferenceStep:=0#)
        Else
            method = "доверительная область QR, разностный резерв"
            solved = solver.TrySolveLeastSquaresTrust(equations, startCoordinates, functionBudget, budget, _
                tolerance, solution, relativeDifferenceStep:=HYBRID_DIFFERENCE_STEP)
        End If
        usedSteps = usedSteps + solver.steps: calls = solver.FunctionCalls
        If pass = 1 Then calls = calls + solver.JacobianCalls ' В доверительном методе эти физические чтения уже включены в FunctionCalls.
        usedCalls = usedCalls + calls
        mIterations = mIterations + solver.steps: mHybridSteps = mHybridSteps + solver.steps
        mHybridMatrices = mHybridMatrices + solver.JacobianCalls: mHybridEvaluations = mHybridEvaluations + calls
        If solver.HasBestPoint Then mLastNorm = solver.BestResidual
        mEnvelopeDetails = mEnvelopeDetails & "; цель H " & CStr(target) & " МПа, " & method & ", остановка " & CStr(solver.StopCode) & _
            ", невязка " & CStr(solver.BestResidual) & " МПа"
        If solved And solver.HasBestPoint Then
            usedCalls = usedCalls + 1: mHybridEvaluations = mHybridEvaluations + 1
            If equations.TryEvaluate(solution, False, residual, matrix) Then
                maximum = 0#
                For i = 1 To size: maximum = GeomMax(maximum, Abs(residual(i))): Next i
                If maximum <= tolerance Then
                    ReadEquationField solution, field, Lambda
                    Dim load(1 To COMPONENT_COUNT) As Double, forceNorm As Double
                    SetControlledLoad Lambda, load
                    forceNorm = mSection.ResultantResidualNorm(mTrialResultants, load)
                    If forceNorm > tolerance Then
                        mEnvelopeDetails = mEnvelopeDetails & "; силовые интегралы требуют уточнения: " & CStr(forceNorm) & " МПа"
                        solved = TryEnvelopeResultantCorrection(equations, solution, tolerance, remaining, maximumCalls, usedSteps, usedCalls)
                    End If
                    If solved Then
                        ReadEquationField solution, field, Lambda
                        SolveEnvelopeTarget = True
                        Exit For
                    End If
                End If
            End If
        End If
    Next pass
    mHybridActive = False
    Exit Function
Failed:
    Dim number As Long, source As String, reason As String
    number = Err.number: source = Err.source: reason = Err.description
    mHybridActive = False
    If number <> 6 And number <> 11 Then Err.Raise number, source, reason
End Function

' Открывает контекст начальной пробы Ньютона в прогнозном поле; нулевые поправки сохраняют исходный маршрут Newton.
' Силовое согласование множителя является только начальным приближением и входит в общий бюджет чтений.
Private Sub PrepareEnvelopeNewtonSeed(ByRef seed() As Double, ByVal Lambda As Double)
    ReDim mHybridSeed(1 To mDegreeCount + 1)
    Dim i As Long
    For i = 1 To mDegreeCount: mHybridSeed(i) = seed(i): Next i
    mHybridSeed(mDegreeCount + 1) = BalancedEnvelopeSeed(seed, Lambda)
    mHybridOriginRevision = mAcceptedRevision: ActivateHybridContext
End Sub

' Открывает читающий H-контекст от принятого поля и его множителя; прогноз задаёт начальную нормированную поправку.
' Преобразование координат сохраняет физический прогноз и не вычисляет материал.
Private Sub PrepareEnvelopeEquationSeed(ByRef prediction() As Double, ByVal Lambda As Double, _
        ByVal originLambda As Double, ByRef startCoordinates() As Double)
    ReDim mHybridSeed(1 To mDegreeCount + 1): ReDim startCoordinates(1 To mDegreeCount + 1)
    Dim i As Long
    For i = 1 To mDegreeCount
        mHybridSeed(i) = mAccepted(i)
        startCoordinates(i) = (prediction(i) - mAccepted(i)) / mHybridScales(i)
    Next i
    mHybridSeed(mDegreeCount + 1) = originLambda
    startCoordinates(mDegreeCount + 1) = (Lambda - originLambda) / mHybridScales(mDegreeCount + 1)
    mHybridOriginRevision = mAcceptedRevision: ActivateHybridContext
End Sub

' После отказа увеличенного H-шага повторяет последний принятый прирост только для получения начального приближения.
' Соседнее равновесие проверяется от той же истории, без AcceptStep; обратное приращение и превышение предела стали исключены.
' Расход дочернего решения и восстановления контекста вычитается из бюджетов исходной цели, включая неудачную попытку.
Private Function TryEnvelopeNeighborPrediction(ByRef seed() As Double, ByVal seedLambda As Double, ByVal target As Double, _
        ByVal tolerance As Double, ByVal remaining As Long, ByVal maximumCalls As Long, _
        ByRef usedSteps As Long, ByRef usedCalls As Long, ByVal originLambda As Double, ByRef startCoordinates() As Double) As Boolean
    If Not mEnvelopePairReady Or mEnvelopePairRevision <> mAcceptedRevision Then Exit Function
    Dim spacing As Double: spacing = mEnvelopeAfter - mEnvelopeBefore
    Dim requested As Double: requested = target - mEnvelopeAfter
    If spacing <= 2# * tolerance / mEnvelope.RowScale Or requested - spacing <= 2# * tolerance / mEnvelope.RowScale Then Exit Function
    Dim budget As Long: budget = GeomMin(GeomMax(1, remaining \ 2), remaining - usedSteps - 1)
    If budget < 1 Or maximumCalls - usedCalls < 6 Then Exit Function
    Dim prediction() As Double, neighbor() As Double, neighborLambda As Double, i As Long
    prediction = mAccepted
    For i = 1 To mGaugeStart - 1: prediction(i) = mAccepted(i) + (mAccepted(i) - mEnvelopePreviousField(i)): Next i
    Dim beforeSteps As Long, beforeCalls As Long, solved As Boolean
    beforeSteps = mIterations: beforeCalls = mHybridEvaluations
    mHybridActive = False
    solved = SolveEnvelopeTarget(prediction, seedLambda, mEnvelopeAfter + spacing, tolerance, budget, neighbor, neighborLambda, _
        ownOnly:=True, maximumFunctionCalls:=maximumCalls - usedCalls - 3, originLambda:=originLambda)
    If solved And neighborLambda > 0# Then
        mHybridEvaluations = mHybridEvaluations + 1
        solved = PrincipalSteelWithinLimits(neighbor)
        If solved Then
            Dim advance As Double, reference As Double
            solved = SpatialIncrementAdvances(mEnvelopePreviousField, mAccepted, neighbor, advance, reference)
        End If
    Else
        solved = False
    End If
    If solved Then
        PrepareEnvelopeEquationSeed neighbor, neighborLambda, originLambda, startCoordinates
        mEnvelopeDetails = mEnvelopeDetails & "; соседний уровень H использован только как начальное приближение исходной цели"
    Else
        PrepareEnvelopeEquationSeed seed, seedLambda, originLambda, startCoordinates
        mEnvelopeDetails = mEnvelopeDetails & "; соседнее начальное приближение H не подтверждено"
    End If
    usedSteps = usedSteps + mIterations - beforeSteps
    usedCalls = usedCalls + mHybridEvaluations - beforeCalls
    TryEnvelopeNeighborPrediction = solved
End Function

' Согласует только начальный множитель с фактической силовой невязкой прогнозного поля, не меняя само поле или историю.
' Ортогональная проекция на направление нагрузки минимизирует её квадратичную норму; это прогноз, не приёмка равновесия.
Private Function BalancedEnvelopeSeed(ByRef field() As Double, ByVal factor As Double) As Double
    BalancedEnvelopeSeed = factor
    Dim load(1 To COMPONENT_COUNT) As Double, directionScale As Double, numerator As Double, denominator As Double, i As Long
    SetControlledLoad factor, load
    mHybridEvaluations = mHybridEvaluations + 1
    If Not Evaluate(field, False, recordTrial:=False) Then Exit Function
    For i = 1 To mGaugeStart - 1: directionScale = GeomMax(directionScale, Abs(mDirectionEquations(i))): Next i
    If directionScale <= 0# Then Exit Function
    For i = 1 To mGaugeStart - 1
        numerator = numerator + (mDirectionEquations(i) / directionScale) * (mResidual(i) / directionScale)
        denominator = denominator + (mDirectionEquations(i) / directionScale) ^ 2
    Next i
    If factor + numerator / denominator > 0# Then BalancedEnvelopeSeed = factor + numerator / denominator
End Function

' Находит равновесие с ростом H. При обратной пространственной секущей требует отдельного половинного уровня от той же истории.
' Общий бюджет итераций делится между двумя размерами; итоговое поле заново заполняет все материальные буферы.
Friend Function TryEnvelopeStep(ByRef baseLoad() As Double, ByRef direction() As Double, ByRef previous() As Double, _
        ByVal acceptedLambda As Double, ByRef seed() As Double, ByVal seedLambda As Double, ByVal target As Double, _
        ByRef Lambda As Double, ByRef projection() As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal maxIterations As Long, ByRef probes As Long, Optional ByVal retainEnvelopeControl As Boolean = False) As Boolean
    probes = 0
    If mCandidateReady Or mHybridActive Then Err.Raise 5, "CCoupledNewtonSolver", "Не завершена предыдущая проба материального управления."
    If Not PrepareEnvelopeCoordinate() Then Exit Function
    If LBound(seed) <> 1 Or UBound(seed) <> mDegreeCount Or LBound(previous) <> 1 Or UBound(previous) <> mDegreeCount Or maxIterations < 1 Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Размер поля или бюджет материального управления не совпадает с решателем."
    If LBound(baseLoad) <> 1 Or UBound(baseLoad) <> COMPONENT_COUNT Or LBound(direction) <> 1 Or UBound(direction) <> COMPONENT_COUNT Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Материальное управление требует шести постоянных и шести масштабируемых усилий."
    ConfigureControlledLoad baseLoad, direction: ResetSolveState
    mControlActive = True: mConsistentControl = False: mArcLoadProjection = 0#: mTargetControl = 0#
    ReDim mControlProjection(1 To mDegreeCount)
    Dim load(1 To COMPONENT_COUNT) As Double, baseline As Double, tolerance As Double
    SetControlledLoad acceptedLambda, load
    tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    If Not mEnvelope.TryBufferedCoordinate(True, baseline) Then GoTo Unsuccessful
    If target - baseline <= 2# * tolerance / mEnvelope.RowScale Then GoTo Unsuccessful
    On Error GoTo Failed
    Dim full() As Double, half() As Double, midpoint() As Double, doubled() As Double, fullLambda As Double, halfLambda As Double
    probes = 1
    If Not SolveEnvelopeTarget(seed, seedLambda, target, tolerance, maxIterations, full, fullLambda, originLambda:=acceptedLambda) Then GoTo Unsuccessful
    If fullLambda <= 0# Then GoTo Unsuccessful
    Dim advance As Double, reference As Double, length As Double, tensorError As Double, lambdaError As Double, i As Long
    If Not SpatialIncrementAdvances(previous, mAccepted, full, advance, reference) Then
        midpoint = mAccepted
        For i = 1 To mDegreeCount: midpoint(i) = 0.5 * (mAccepted(i) + full(i)): Next i
        probes = 2
        If Not SolveEnvelopeTarget(midpoint, 0.5 * (acceptedLambda + fullLambda), 0.5 * (baseline + target), _
                tolerance, maxIterations - mIterations, half, halfLambda, originLambda:=acceptedLambda) Then GoTo Unsuccessful
        If halfLambda <= 0# Then GoTo Unsuccessful
        SetControlledLoad halfLambda, load
        If Not Evaluate(half, False) Then GoTo Unsuccessful
        If EquilibriumNorm(load, half) > EquilibriumTolerance(absoluteTolerance, relativeTolerance) Or Not GaugesVerified(tolerance) Then GoTo Unsuccessful
        If Not AllTrialSteelWithinLimits() Then GoTo Unsuccessful ' Меньший материальный шаг должен локализовать пересечение арматуры до принятия дальнего поля.
        length = SpatialFieldDistance(mAccepted, full)
        If length <= 0# Then GoTo Unsuccessful
        doubled = mAccepted
        For i = 1 To mGaugeStart - 1: doubled(i) = 2# * half(i) - mAccepted(i): Next i
        tensorError = SpatialFieldDistance(full, doubled) / length
        lambdaError = Abs(2# * halfLambda - acceptedLambda - fullLambda)
        If tensorError > YIELD_EVENT_HALF_ERROR Or lambdaError > GeomMax(YIELD_EVENT_HALF_ERROR * Abs(fullLambda - acceptedLambda), _
                8# * relativeTolerance * (1# + Abs(acceptedLambda))) Then GoTo Unsuccessful
        mEnvelopeHalfConfirmed = True
        mEnvelopeDetails = mEnvelopeDetails & "; поворот подтверждён половинным H; ошибка поля " & CStr(tensorError) & ", lambda " & CStr(lambdaError)
    End If
    Dim movement() As Double, coordinate As Double
    ReDim movement(1 To mDegreeCount)
    For i = 1 To mGaugeStart - 1: movement(i) = full(i) - mAccepted(i): Next i
    If Not SelectSpatialDirectionControl(mAccepted, full, movement, projection, coordinate, length) Then GoTo Unsuccessful
    SetControlledLoad fullLambda, load
    If Not PublishPrincipalCandidate(full, fullLambda, projection, EquilibriumTolerance(absoluteTolerance, relativeTolerance)) Then GoTo Unsuccessful
    Dim actualCoordinate As Double
    If Not mEnvelope.TryBufferedCoordinate(False, actualCoordinate) Then GoTo Unsuccessful
    If Abs(actualCoordinate - target) * mEnvelope.RowScale > tolerance Or actualCoordinate <= baseline Then GoTo Unsuccessful
    If retainEnvelopeControl Then
        Dim gradient() As Double
        If Not mEnvelope.TryCoordinateGradient(full, gradient) Then GoTo Unsuccessful
        mTargetControl = 0#
        For i = 1 To mDegreeCount
            mControlProjection(i) = 0#
            If i < mGaugeStart Then mControlProjection(i) = gradient(i) * mEnvelope.RowScale / mReferenceModulus
            mTargetControl = mTargetControl + mControlProjection(i) * full(i)
        Next i
        projection = mControlProjection: mEnvelopeTarget = target: mEnvelopeControl = True
    End If
    Lambda = fullLambda
    mMeta.diagnosticDetails = DiagnosticSummary() & " | Материальное продолжение" & mEnvelopeDetails
    TryEnvelopeStep = True
    Exit Function
Unsuccessful:
    mHybridActive = False: mCandidateReady = False: mEnvelopeHalfConfirmed = False
    RecordFailure sfcNumericalFailure, "Не подтверждено равновесие с ростом материальной координаты."
    mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | Материальное продолжение" & mEnvelopeDetails
    Exit Function
Failed:
    Dim number As Long, source As String, reason As String
    number = Err.number: source = Err.source: reason = Err.description
    mHybridActive = False: mCandidateReady = False: mEnvelopeHalfConfirmed = False
    If number <> 6 And number <> 11 Then Err.Raise number, source, reason
    Resume Unsuccessful
End Function

' Выбирает одну из трёх материальных станций без изменения её истории.
Private Function ReinforcedResponseAtStation(ByVal side As Long) As CCoupledReinforcedResponse
    Dim selected As ICoupledPointResponse
    Select Case side
        Case -1: Set selected = mMinusResponse
        Case 0: Set selected = mResponse
        Case 1: Set selected = mPlusResponse
        Case Else: Err.Raise 5, "CCoupledNewtonSolver", "Станция материальной координаты должна быть центральной, левой или правой."
    End Select
    If TypeOf selected Is CCoupledReinforcedResponse Then Set ReinforcedResponseAtStation = selected
End Function

' Читает необратимую координату принятого ASD-состояния для собственного секущего прогноза.
Friend Function TryReadAcceptedASDCompression(ByVal point As Long, ByVal side As Long, ByRef value As Double) As Boolean
    Dim response As CCoupledReinforcedResponse: Set response = ReinforcedResponseAtStation(side)
    If response Is Nothing Then Exit Function
    TryReadAcceptedASDCompression = response.TryReadAcceptedASDCompression(point, value)
End Function

' Выбирает определяющую точку сжатия из всех трёх станций по относительному использованию явного ограничения.
Friend Function TrySelectASDCompressionControl(ByRef point As Long, ByRef side As Long, ByRef value As Double, ByRef limit As Double, _
        Optional ByVal requireNonlinearCompression As Boolean = False) As Boolean
    point = 0: side = 0: value = 0#: limit = 0#
    If Not mUseSpatialHistory Then Exit Function
    Dim station As Long, candidate As Long, measure As Double, bound As Double, usage As Double
    Dim response As CCoupledReinforcedResponse
    For station = -1 To 1
        Set response = ReinforcedResponseAtStation(station)
        If response Is Nothing Then Exit Function
        If Not response.TrySelectASDCompressionPoint(candidate, measure, bound) Then Exit Function
        If point = 0 Or measure / bound > usage Then
            point = candidate: side = station: value = measure: limit = bound: usage = measure / bound
        End If
    Next station
    If point = 0 Then Exit Function
    If requireNonlinearCompression Then
        Set response = ReinforcedResponseAtStation(side)
        Dim concrete As CCoupledConcreteResponse: Set concrete = response.OutputConcrete
        If concrete Is Nothing Then Exit Function
        If Not concrete.HasAcceptedNonlinearASDCompression(point) Then Exit Function
    End If
    TrySelectASDCompressionControl = True
End Function

' Читает текущую координату сжатия и производную по шести локальным инженерным деформациям от принятой истории.
Friend Function TryReadASDCompressionDriveAtStation(ByVal point As Long, ByVal side As Long, ByRef strain() As Double, _
        ByRef value As Double, ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True) As Boolean
    Dim response As CCoupledReinforcedResponse: Set response = ReinforcedResponseAtStation(side)
    If response Is Nothing Then Exit Function
    TryReadASDCompressionDriveAtStation = response.TryReadASDCompressionDrive(point, strain, value, gradient, needGradient)
End Function

' Готовит текущую полную меру сжатия ASD в действующем контексте; цель задаётся деформацией, строка масштабируется модулем бетона.
Private Function CreateASDCompressionConstraint(ByVal point As Long, ByVal side As Long, ByVal target As Double, Optional ByVal tensionActivation As Boolean = False) As ICoupledScalarConstraint
    Dim response As CCoupledReinforcedResponse: Set response = ReinforcedResponseAtStation(side)
    If response Is Nothing Then Exit Function
    Dim constraint As New CCoupledMaterialConstraint
    constraint.InitializeCompressionDrive Me, mSection, response, point, side * SPATIAL_HALF_STEP, _
        mHybridSeed, mHybridScales, target, mReferenceModulus, tensionActivation
    Set CreateASDCompressionConstraint = constraint
End Function

' Готовит координату явно выбранной материальной границы; автоматический выбор события выполняется вызывающим алгоритмом.
Friend Function CreateMaterialConstraint(ByVal point As Long, ByVal side As Long, ByVal principal As Long, _
        ByVal target As Double) As ICoupledScalarConstraint
    If EquationContext = 0 Then Err.Raise 5, "CCoupledNewtonSolver", "Для материальной координаты не открыта читающая система уравнений."
    If Abs(side) > 1 Then Err.Raise 5, "CCoupledNewtonSolver", "Станция материальной координаты должна быть центральной, левой или правой."
    Dim selected As ICoupledPointResponse
    Select Case side
        Case -1: Set selected = mMinusResponse
        Case 0: Set selected = mResponse
        Case 1: Set selected = mPlusResponse
    End Select
    If Not (TypeOf selected Is CCoupledReinforcedResponse) Then Exit Function
    Dim response As CCoupledReinforcedResponse: Set response = selected
    Dim constraint As New CCoupledMaterialConstraint
    constraint.Initialize Me, mSection, response, point, side * SPATIAL_HALF_STEP, principal, mHybridSeed, mHybridScales, target
    Set CreateMaterialConstraint = constraint
End Function

' Проверяет поправку служебного множителя без записи материальной пробы.
' Поле передаётся штатной ветви принятия только после полной проверки равновесия.
Private Function TryWarpGaugeEquilibrium(ByRef field() As Double, ByRef load() As Double, _
        ByVal tolerance As Double) As Boolean
    If Not GaugesVerified(tolerance) Or Abs(ControlResidual(field)) > tolerance Then Exit Function
    If mSection.ResultantResidualNorm(mTrialResultants, load) > tolerance Then Exit Function
    Dim gauge As Long, change As Double
    If Not mSection.TryWarpGaugeCorrection(mResidual, tolerance, gauge, change) Then Exit Function

    Dim savedGauge As Double, savedNorm As Double, savedResidual() As Double, savedResultants() As Double
    Dim savedCode As ESolverFailureCode, savedPoint As Long, savedLastPoint As Long
    Dim savedSide As Long, savedFailures As Long
    Dim failureNumber As Long, failureSource As String, failureDescription As String
    savedGauge = field(gauge): savedNorm = mLastNorm
    savedResidual = mResidual: savedResultants = mTrialResultants
    savedCode = mFailureCode: savedPoint = mMaterialPoint: savedLastPoint = mLastFailedPoint
    savedSide = mLastFailedSide: savedFailures = mMaterialFailures
    On Error GoTo ProbeFailed
    field(gauge) = savedGauge + change
    If field(gauge) = savedGauge Then Exit Function ' Поправка меньше точности представления координаты.
    If Evaluate(field, False, recordTrial:=False) Then
        If EquilibriumNorm(load, field) <= tolerance And GaugesVerified(tolerance) Then
            TryWarpGaugeEquilibrium = True
            Exit Function
        End If
    End If

RestoreProbe:
    On Error GoTo 0
    field(gauge) = savedGauge
    mResidual = savedResidual: mTrialResultants = savedResultants: mLastNorm = savedNorm
    mFailureCode = savedCode: mMaterialPoint = savedPoint: mLastFailedPoint = savedLastPoint
    mLastFailedSide = savedSide: mMaterialFailures = savedFailures
    If failureNumber <> 0 Then Err.Raise failureNumber, failureSource, failureDescription
    Exit Function

ProbeFailed:
    If Err.number <> 6 And Err.number <> 11 Then
        failureNumber = Err.number: failureSource = Err.source: failureDescription = Err.description
    End If
    Resume RestoreProbe
End Function

' Находит наибольшую невязку уравнений равновесия в МПа без уравнений закрепления.
Private Function LargestEquilibriumResidualRow() As Long
    Dim i As Long, row As Long: row = 1
    For i = 2 To mGaugeStart - 1
        If Abs(mResidual(i)) > Abs(mResidual(row)) Then row = i
    Next i
    LargestEquilibriumResidualRow = row
End Function

' Сравнивает действие касательной расширенной системы с последней вычисленной
' пробой при той же принятой истории. Дополнительного материального расчёта нет.
Private Function DirectionMismatchDetails(ByVal row As Long, ByVal baseEquation As Double, _
        ByVal measured As Double, ByRef correction() As Double) As String
    If measured = 0# Or Sgn(measured) <> Sgn(baseEquation) Then Exit Function
    Dim i As Long, calculated As Double
    calculated = -mDirectionEquations(row) * correction(mDegreeCount + 1) ' Вклад изменения множителя нагрузки в невязку.
    For i = 1 To mDegreeCount
        calculated = calculated + mMatrix(i, row) * correction(i)
    Next i
    If Sgn(calculated) <> -Sgn(baseEquation) Then Exit Function
    DirectionMismatchDetails = "; уравнение " & CStr(row) & " (" & mSection.EquilibriumEquationDescription(row) & _
        "); действие касательной, МПа: " & CStr(calculated) & _
        "; фактическое изменение на единицу доли поправки, МПа: " & CStr(measured)
End Function


' Использует равновесие у перехода только как первое приближение той же
' пробы. Контроль и история исходные, промежуточное поле не принимается.
Private Function TrySameControlSeed(ByRef field() As Double, ByRef Lambda As Double, ByRef correction() As Double, _
        ByVal fraction As Double, ByVal tolerance As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal iterationLimit As Long) As Boolean
    Dim originalProjection() As Double, originalTarget As Double
    originalProjection = mControlProjection: originalTarget = mTargetControl
    If Not RecoverYieldStep(field, Lambda, correction, fraction, tolerance, absoluteTolerance, relativeTolerance, iterationLimit) Then Exit Function
    field = mCandidate: Lambda = mTrialLambda
    mControlProjection = originalProjection: mTargetControl = originalTarget
    DiscardStep
    mRecoveredControlReady = False: mRecoveredControlUncertainty = 0#: Erase mRecoveredProjection
    TrySameControlSeed = True
End Function

' Ищет соседнюю траекторию только после наблюдаемой смены ветви на
' отклонённой поправке. Принятые буферы материала остаются исходными.
Private Function RecoverYieldStep(ByRef field() As Double, ByVal Lambda As Double, ByRef correction() As Double, _
        ByVal fraction As Double, ByVal tolerance As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, Optional ByVal iterationLimit As Long = 0) As Boolean
    If Not (TypeOf mResponse Is CCoupledReinforcedResponse And TypeOf mPlusResponse Is CCoupledReinforcedResponse And _
            TypeOf mMinusResponse Is CCoupledReinforcedResponse) Then Exit Function
    Dim ends() As Double, i As Long
    ReDim ends(1 To mDegreeCount)
    For i = 1 To mDegreeCount: ends(i) = field(i) + fraction * correction(i): Next i
    Dim station As TYieldStation
    If Not FirstYieldCrossing(field, ends, station) Then Exit Function
    mYieldRecoveryTried = True

    Dim previousProjection() As Double, previousTarget As Double
    previousProjection = mControlProjection: previousTarget = mTargetControl
    Dim result() As Double, trialLambda As Double, newProjection() As Double
    Dim errorNumber As Long, errorSource As String, errorText As String
    On Error GoTo Failed
    mControlActive = False
    If TraceYieldCrossing(station, field, ends, Lambda, Lambda + fraction * correction(mDegreeCount + 1), _
            tolerance, absoluteTolerance, relativeTolerance, True, result, trialLambda, newProjection, iterationLimit) Then
        Dim load(1 To COMPONENT_COUNT) As Double, coordinate As Double, trialTolerance As Double
        For i = 1 To mGaugeStart - 1: coordinate = coordinate + newProjection(i) * result(i): Next i
        mControlProjection = newProjection: mTargetControl = coordinate
        mControlActive = True
        SetControlledLoad trialLambda, load
        trialTolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
        If Evaluate(result, False) Then
            If EquilibriumNorm(load, result) <= trialTolerance And GaugesVerified(trialTolerance) Then
                mRecoveredProjection = newProjection: mRecoveredControlReady = True
                mCandidate = result
                mConsistentControl = (station.principalIndex = 0)
                PublishCandidate trialLambda
                If station.principalIndex = 0 Then
                    mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; равновесие восстановлено после смены ветви бетона"
                Else
                    mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; равновесие восстановлено у знаковой границы ASD; точка: " & _
                        CStr(station.point) & "; станция: " & CStr(station.side) & "; главное напряжение: " & CStr(station.principalIndex)
                End If
                RecoverYieldStep = True
                Exit Function
            End If
        End If
    End If
Restore:
    mControlActive = True
    mControlProjection = previousProjection: mTargetControl = previousTarget
    On Error GoTo 0
    If errorNumber <> 0 Then Err.Raise errorNumber, errorSource, errorText
    Exit Function
Failed:
    errorNumber = Err.number: errorSource = Err.source: errorText = Err.description
    Resume Restore
End Function

' Выбирает ближайшее пересечение CDP или знаковой границы ASD на действительной отклонённой поправке.
' Для CDP дополнительно подтверждает смену упругой и пластической ветвей локальным возвратом.
Private Function FirstYieldCrossing(ByRef field() As Double, ByRef ends() As Double, ByRef first As TYieldStation) As Boolean
    Dim probe As TYieldStation, fraction As Double, nearest As Double
    Dim point As Long, side As Long, principalIndex As Long
    nearest = 1#
    For point = 1 To mPointCount
        For side = -1 To 1
            For principalIndex = 0 To 3
                If ReadYieldCrossing(point, side, field, ends, probe, principalIndex) Then
                    If LocateYieldCoordinate(probe, field, ends, 0#, fraction) Then
                        If Not FirstYieldCrossing Or fraction < nearest Then
                            nearest = fraction: first = probe: FirstYieldCrossing = True
                        End If
                    End If
                End If
            Next principalIndex
        Next side
    Next point
End Function

' Проверяет поверхность CDP или выбранную знаковую границу ASD и сохраняет исходные значения в МПа.
Private Function ReadYieldCrossing(ByVal point As Long, ByVal side As Long, ByRef field() As Double, _
        ByRef ends() As Double, ByRef station As TYieldStation, Optional ByVal principalIndex As Long = 0) As Boolean
    Dim response As CCoupledReinforcedResponse: Set response = YieldResponse(side)
    Dim leftStrain(1 To COMPONENT_COUNT) As Double, rightStrain(1 To COMPONENT_COUNT) As Double
    Dim unused(1 To COMPONENT_COUNT) As Double, leftF As Double, rightF As Double
    YieldStrain point, side, field, leftStrain
    YieldStrain point, side, ends, rightStrain
    If principalIndex > 0 Then
        If Not response.TryReadPrincipalBoundary(point, leftStrain, principalIndex, leftF, unused, False) Then Exit Function
        If Not response.TryReadPrincipalBoundary(point, rightStrain, principalIndex, rightF, unused, False) Then Exit Function
    Else
        If Not response.TryReadTrialYield(point, leftStrain, leftF, unused, False) Then Exit Function
        If Not response.TryReadTrialYield(point, rightStrain, rightF, unused, False) Then Exit Function
    End If
    If (leftF < 0#) = (rightF < 0#) Or leftF = 0# Or rightF = 0# Then Exit Function
    If principalIndex = 0 Then
        Dim leftPlastic As Boolean, rightPlastic As Boolean, principal As Long, leftSteps As Long, rightSteps As Long
        If Not response.TryReadConcreteBranch(point, leftStrain, leftPlastic, principal, leftSteps) Then Exit Function
        If Not response.TryReadConcreteBranch(point, rightStrain, rightPlastic, principal, rightSteps) Then Exit Function
        If leftSteps > 1 Or rightSteps > 1 Or leftPlastic = rightPlastic Then Exit Function
        If leftPlastic <> (leftF > 0#) Or rightPlastic <> (rightF > 0#) Then Exit Function
    End If
    station.point = point: station.side = side: station.principalIndex = principalIndex
    station.FromValue = leftF: station.ToValue = rightF
    ReadYieldCrossing = True
End Function

' Читает координату и производную именно выбранной материальной границы без изменения принятой истории.
Private Function ReadTransitionValue(ByRef station As TYieldStation, ByRef strain() As Double, ByRef value As Double, _
        ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True) As Boolean
    Dim response As CCoupledReinforcedResponse: Set response = YieldResponse(station.side)
    If station.principalIndex > 0 Then
        ReadTransitionValue = response.TryReadPrincipalBoundary(station.point, strain, station.principalIndex, value, gradient, needGradient)
    Else
        ReadTransitionValue = response.TryReadTrialYield(station.point, strain, value, gradient, needGradient)
    End If
End Function

' Передаёт бетон за центральной или боковой материальной историей.
Private Function YieldResponse(ByVal side As Long) As CCoupledReinforcedResponse
    Select Case side
        Case -1: Set YieldResponse = mMinusResponse
        Case 0: Set YieldResponse = mResponse
        Case 1: Set YieldResponse = mPlusResponse
    End Select
End Function

' Вычисляет деформацию или её направленное приращение на станции z/L.
Private Sub YieldStrain(ByVal point As Long, ByVal side As Long, ByRef field() As Double, ByRef strain() As Double)
    mSection.PointStrainAtStation point, field, side * SPATIAL_HALF_STEP, strain
End Sub

' Делит фактический отрезок до заданной материальной координаты, лежащей между концами.
Private Function LocateYieldCoordinate(ByRef station As TYieldStation, ByRef field() As Double, _
        ByRef ends() As Double, ByVal target As Double, ByRef fraction As Double, _
        Optional ByVal lowerFraction As Double = 0#, Optional ByVal upperFraction As Double = 1#, _
        Optional ByVal rootTolerance As Double = YIELD_ROOT_TOLERANCE) As Boolean
    Dim response As CCoupledReinforcedResponse: Set response = YieldResponse(station.side)
    Dim leftStrain(1 To COMPONENT_COUNT) As Double, rightStrain(1 To COMPONENT_COUNT) As Double
    Dim strain(1 To COMPONENT_COUNT) As Double, unused(1 To COMPONENT_COUNT) As Double
    YieldStrain station.point, station.side, field, leftStrain
    YieldStrain station.point, station.side, ends, rightStrain
    Dim low As Double, high As Double, value As Double, j As Long, i As Long
    low = lowerFraction: high = upperFraction
    For j = 1 To 40
        fraction = 0.5 * (low + high)
        For i = 1 To COMPONENT_COUNT: strain(i) = leftStrain(i) + fraction * (rightStrain(i) - leftStrain(i)): Next i
        If Not ReadTransitionValue(station, strain, value, unused, False) Then Exit Function
        If Abs(value - target) <= rootTolerance Then
            LocateYieldCoordinate = True
            Exit Function
        End If
        If (value < target) = (station.FromValue < target) Then low = fraction Else high = fraction
    Next j
End Function

' Для CDP начинает со стороны исходного поля, для ASD сначала проверяет сторону обнаруженного изменения знака.
' Вторая сторона остаётся запасной пробой; малый отступ отделяет обе цели от границы округления.
Private Function TraceYieldCrossing(ByRef station As TYieldStation, ByRef field() As Double, ByRef ends() As Double, _
        ByVal fromLambda As Double, ByVal toLambda As Double, ByVal tolerance As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal allowSuccessor As Boolean, _
        ByRef result() As Double, ByRef Lambda As Double, ByRef projection() As Double, _
        Optional ByVal iterationLimit As Long = 0) As Boolean
    Dim target As Double, fraction As Double, trial As Long, i As Long, anchor() As Double
    target = Sgn(station.FromValue) * GeomMin(0.125 * tolerance, _
        0.25 * GeomMin(Abs(station.FromValue), Abs(station.ToValue)))
    If station.principalIndex > 0 Then target = -target ' Повтор принятого состояния перед нулём не заменяет переход на соседнюю спектральную ветвь.
    ReDim anchor(1 To mDegreeCount)
    For trial = 1 To 2
        If iterationLimit > 0 And mIterations >= iterationLimit Then Exit Function
        If LocateYieldCoordinate(station, field, ends, target, fraction) Then
            For i = 1 To mDegreeCount: anchor(i) = field(i) + fraction * (ends(i) - field(i)): Next i
            If FollowYieldCoordinate(station, anchor, fromLambda + fraction * (toLambda - fromLambda), _
                    target, absoluteTolerance, relativeTolerance, allowSuccessor, result, Lambda, projection, iterationLimit) Then
                TraceYieldCrossing = True
                Exit Function
            End If
        End If
        target = -target
    Next trial
End Function

' Ведёт короткую серию читающих проб при заданной материальной координате. Две правые
' части одной факторизации задают поправку и направление её точного удержания.
' Следующая станция допускается по фактической ошибке текущего шага.
Private Function FollowYieldCoordinate(ByRef station As TYieldStation, ByRef startField() As Double, _
        ByVal Lambda As Double, ByVal target As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal allowSuccessor As Boolean, _
        ByRef result() As Double, ByRef resultLambda As Double, ByRef projection() As Double, _
        Optional ByVal iterationLimit As Long = 0) As Boolean
    Dim field() As Double, trial() As Double, load(1 To COMPONENT_COUNT) As Double
    Dim correction() As Double, nullDirection() As Double, eventRow() As Double, nextStation As TYieldStation
    Dim strainRate(1 To COMPONENT_COUNT) As Double, i As Long, iteration As Long, damping As Long
    Dim baseNorm As Double, norm As Double, value As Double, beta As Double, fraction As Double, trialLambda As Double
    Dim trialTolerance As Double
    Dim row As Long, baseRow As Double, expected As Double, previousTrySuccessor As Boolean, accepted As Boolean
    field = startField
    ReDim trial(1 To mDegreeCount)
    For iteration = 1 To YIELD_TRACE_ITERATIONS
        If iterationLimit > 0 Then
            If mIterations >= iterationLimit Then Exit Function
            mIterations = mIterations + 1 ' Направляющая итерация расходует общий остаток, даже при отказе.
        End If
        SetControlledLoad Lambda, load
        If Not Evaluate(field, True, recordTrial:=False, consistentBranch:=(station.principalIndex = 0)) Then Exit Function
        baseNorm = EquilibriumNorm(load, field)
        row = LargestEquilibriumResidualRow(): baseRow = mResidual(row)
        If Not YieldDirections(station, field, target, value, eventRow, correction, nullDirection) Then Exit Function
        baseNorm = GeomMax(baseNorm, Abs(value - target))
        YieldStrain station.point, station.side, nullDirection, strainRate
        fraction = 1#: accepted = False
        For damping = 0 To YIELD_DAMPING_STEPS
            If ProjectYieldTrial(station, target, field, correction, nullDirection, strainRate, fraction, trial, beta) Then
                trialLambda = Lambda + fraction * correction(mDegreeCount + 1) + beta * nullDirection(mDegreeCount + 1)
                SetControlledLoad trialLambda, load
                If Evaluate(trial, False, recordTrial:=False) Then
                    norm = EquilibriumNorm(load, trial)
                    trialTolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
                    If GaugesVerified(trialTolerance) Then
                        If norm <= trialTolerance And trialLambda > 0# Then
                            ReDim projection(1 To mDegreeCount)
                            For i = 1 To mGaugeStart - 1: projection(i) = eventRow(i) / mReferenceModulus: Next i
                            result = trial: resultLambda = trialLambda
                            FollowYieldCoordinate = True
                            Exit Function
                        End If
                        accepted = (norm < baseNorm * (1# - MIN_PROGRESS * fraction))
                    End If
                    If accepted Then Exit For
                    If allowSuccessor And Not previousTrySuccessor And damping = 0 Then
                        expected = -mDirectionEquations(row) * (trialLambda - Lambda)
                        For i = 1 To mDegreeCount: expected = expected + mMatrix(i, row) * (trial(i) - field(i)): Next i
                        If FindYieldDeparture(station, field, trial, row, mResidual(row) - baseRow - expected, nextStation) Then
                            previousTrySuccessor = True
                            If TraceYieldCrossing(nextStation, field, trial, Lambda, trialLambda, trialTolerance, _
                                    absoluteTolerance, relativeTolerance, False, result, resultLambda, projection, iterationLimit) Then
                                FollowYieldCoordinate = True
                                Exit Function
                            End If
                            ' Пробы другой ветви заменили рабочую касательную. Данное направление уже рассчитано.
                        End If
                    End If
                End If
            End If
            fraction = fraction * 0.5
        Next damping
        If Not accepted Then Exit Function
        field = trial: Lambda = trialLambda
        If iterationLimit = 0 Then mIterations = mIterations + 1
    Next iteration
End Function

' Заменяет одно уравнение управления градиентом выбранной материальной координаты по полю.
' Четыре уравнения однозначности и столбец нагрузки сохраняются.
Private Function YieldDirections(ByRef station As TYieldStation, ByRef field() As Double, ByVal target As Double, _
        ByRef value As Double, ByRef eventRow() As Double, ByRef correction() As Double, ByRef nullDirection() As Double) As Boolean
    Dim response As CCoupledReinforcedResponse: Set response = YieldResponse(station.side)
    Dim strain(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double
    YieldStrain station.point, station.side, field, strain
    If Not ReadTransitionValue(station, strain, value, gradient) Then
        RecordPrincipalDirectionFailure station, field, "Не определён градиент выбранного главного напряжения"
        Exit Function
    End If
    Dim size As Long, i As Long, j As Long, basis() As Double, augmented() As Double
    size = mDegreeCount + 1
    BuildControlledMatrix augmented, size, field
    ReDim basis(1 To mDegreeCount), correction(1 To size), nullDirection(1 To size), eventRow(1 To size)
    For i = 1 To mGaugeStart - 1
        basis(i) = 1#
        YieldStrain station.point, station.side, basis, strain
        For j = 1 To COMPONENT_COUNT: eventRow(i) = eventRow(i) + gradient(j) * strain(j): Next j
        basis(i) = 0#
        augmented(i, size) = eventRow(i)
    Next i
    For i = 1 To mDegreeCount: correction(i) = -mResidual(i): Next i
    correction(size) = target - value
    nullDirection(size) = 1#
    If Not mSystem.Solve(augmented, correction, size) Then
        RecordPrincipalDirectionFailure station, field, "Не решается расширенная линейная система; код " & CStr(mSystem.failureCode) & "; ведущий элемент " & CStr(mSystem.MinimumPivot)
        Exit Function
    End If
    YieldDirections = mSystem.SolveFactored(nullDirection)
    If Not YieldDirections Then RecordPrincipalDirectionFailure station, field, "Не решается направление по факторам расширенной системы; код " & CStr(mSystem.failureCode)
End Function
' Сохраняет причину отказа спектрального направления без изменения материала и численных решений.
' Три значения читаются от той же принятой истории без записи проб; сообщение ограничено последним отказом ASD.
Private Sub RecordPrincipalDirectionFailure(ByRef station As TYieldStation, ByRef field() As Double, ByVal reason As String)
    If station.principalIndex = 0 Then Exit Sub
    Dim strain(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double
    Dim candidate As TYieldStation, principal As Long, value As Double, values As String
    candidate = station
    YieldStrain station.point, station.side, field, strain
    For principal = 1 To 3
        candidate.principalIndex = principal
        If ReadTransitionValue(candidate, strain, value, gradient, False) Then values = values & "; s" & CStr(principal) & "=" & CStr(value)
    Next principal
    mMaterialEventDetails = "ASD: " & reason & "; точка " & CStr(station.point) & "; станция " & CStr(station.side) & _
        "; главный индекс " & CStr(station.principalIndex) & values
End Sub



' Удерживает фактическую материальную координату на каждой доле поправки. Скалярная
' доводка вдоль нулевого направления сохраняет линейные силовые строки.
Private Function ProjectYieldTrial(ByRef station As TYieldStation, ByVal target As Double, ByRef field() As Double, _
        ByRef correction() As Double, ByRef nullDirection() As Double, ByRef strainRate() As Double, _
        ByVal fraction As Double, ByRef trial() As Double, ByRef beta As Double) As Boolean
    Const MAX_NULL_SHIFT As Double = 0.002 ' МПа по координате Ftrial, а не масштаб нагрузки.
    Dim response As CCoupledReinforcedResponse: Set response = YieldResponse(station.side)
    Dim strain(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double
    Dim i As Long, iteration As Long, slope As Double, value As Double
    beta = 0#
    For iteration = 1 To 7
        For i = 1 To mDegreeCount: trial(i) = field(i) + fraction * correction(i) + beta * nullDirection(i): Next i
        YieldStrain station.point, station.side, trial, strain
        If Not ReadTransitionValue(station, strain, value, gradient) Then Exit Function
        If Abs(value - target) <= YIELD_ROOT_TOLERANCE Then
            ProjectYieldTrial = True
            Exit Function
        End If
        slope = 0#
        For i = 1 To COMPONENT_COUNT: slope = slope + gradient(i) * strainRate(i): Next i
        If slope < 0.5 Or slope > 1.5 Then Exit Function
        beta = beta + (target - value) / slope
        If Abs(beta) > MAX_NULL_SHIFT Then Exit Function
    Next iteration
End Function

' Выбирает станцию, на которой фактический переход объясняет рост
' определяющего уравнения. Станции без пересечения не меняют координату.
Private Function FindYieldDeparture(ByRef held As TYieldStation, ByRef field() As Double, ByRef trial() As Double, _
        ByVal row As Long, ByVal Mismatch As Double, ByRef selected As TYieldStation) As Boolean
    If Mismatch = 0# Then Exit Function
    Dim point As Long, side As Long, principalIndex As Long, crossing As TYieldStation
    Dim departure As Double, largest As Double
    For point = 1 To mPointCount
        For side = -1 To 1
            For principalIndex = 0 To 3
                If point <> held.point Or side <> held.side Or principalIndex <> held.principalIndex Then
                    If ReadYieldCrossing(point, side, field, trial, crossing, principalIndex) Then
                        If YieldPointDeviation(crossing, field, trial, row, departure) Then
                            If Sgn(departure) = Sgn(Mismatch) And Abs(departure) > largest Then
                                largest = Abs(departure): selected = crossing
                                FindYieldDeparture = True
                            End If
                        End If
                    End If
                End If
            Next principalIndex
        Next side
    Next point
End Function

' Проецирует поправку к действию касательной тем же оператором, что и
' сборка. Для стержня используется уже собранный отклик стали и бетона.
Private Function YieldPointDeviation(ByRef station As TYieldStation, ByRef field() As Double, _
        ByRef trial() As Double, ByVal row As Long, ByRef departure As Double) As Boolean
    Dim response As ICoupledPointResponse: Set response = YieldResponse(station.side)
    Dim beforeStrain(1 To COMPONENT_COUNT) As Double, afterStrain(1 To COMPONENT_COUNT) As Double
    Dim beforeStress(1 To COMPONENT_COUNT) As Double, afterStress(1 To COMPONENT_COUNT) As Double
    Dim tangent(1 To COMPONENT_COUNT, 1 To COMPONENT_COUNT) As Double
    YieldStrain station.point, station.side, field, beforeStrain
    YieldStrain station.point, station.side, trial, afterStrain
    If response.EvaluatePoint(station.point, beforeStrain, beforeStress, tangent, ctmFullBranchConsistent, False) <> sfcNone Then Exit Function
    If response.EvaluatePoint(station.point, afterStrain, afterStress, tangent, ctmStressOnly, False) <> sfcNone Then Exit Function
    Dim center(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double
    Dim resultants(1 To COMPONENT_COUNT) As Double, residual() As Double, unused() As Double
    Dim j As Long, i As Long, value As Double
    For i = 1 To COMPONENT_COUNT
        value = afterStress(i) - beforeStress(i)
        For j = 1 To COMPONENT_COUNT: value = value - tangent(i, j) * (afterStrain(j) - beforeStrain(j)): Next j
        If station.side = 0 Then center(i) = value Else gradient(i) = station.side * value / (2# * SPATIAL_HALF_STEP)
    Next i
    ReDim residual(1 To mDegreeCount)
    mSection.AddSpatialPointEquilibrium station.point, center, mTangent, gradient, mGradientTangent, _
        mSlopeTangent, residual, unused, False, resultants
    departure = residual(row)
    YieldPointDeviation = True
End Function

' Публикует только пробное поле, чья невязка проверена по всей системе.
Private Sub PublishCandidate(ByVal Lambda As Double)
    mTrialLambda = Lambda
    mCandidateReady = True
    mMeta.SetResult rsSuccess, rcNone, rkDirectState
    mMeta.diagnosticDetails = DiagnosticSummary()
End Sub

' Решает полные уравнения равновесия и текущую меру сжатия ASD доверительным QR-корректором или ограниченной минимакс-поправкой.
' Исключение линейных связей можно запросить для одной пробы; заключительная проверка работает по исходной системе.
' История не принимается; ограничения материала и направление продолжения проверяет владелец поиска.
Friend Function TryASDCompressionDriveStep(ByRef baseLoad() As Double, ByRef direction() As Double, _
        ByVal point As Long, ByVal side As Long, ByVal targetStrain As Double, ByVal initialLambda As Double, _
        ByRef trialLambda As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal maxIterations As Long, Optional ByRef initialField As Variant, Optional ByVal minimizeMaximum As Boolean = False, _
        Optional ByVal steelOrientation As Long = 1, Optional ByVal checkSeed As Boolean = False, _
        Optional ByVal tensionActivation As Boolean = False, Optional ByVal correctionRadius As Double = 0#, _
        Optional ByVal reducedCoordinates As Boolean = False, Optional ByVal centerCorrectionAtAccepted As Boolean = False, _
        Optional ByVal sufficientDeclineBelow As Double = 0#, Optional ByRef stoppedAtSufficientDecline As Boolean = False) As Boolean
    stoppedAtSufficientDecline = False
    If mHybridActive Then Err.Raise 5, "CCoupledNewtonSolver", "Нельзя начать материальный шаг внутри действующей гибридной пробы."
    ResetSolveState
    mMinimaxAtCorner = False
    On Error GoTo Failed
    If tensionActivation And (minimizeMaximum Or checkSeed) Then
        RecordFailure sfcInvalidConfiguration, "Для активации растяжения ASD требуется отдельная знаковая цель."
        Exit Function
    End If
    If Not IsFiniteDouble(targetStrain) Or absoluteTolerance <= 0# Or relativeTolerance <= 0# Or maxIterations < 1 Or (targetStrain <= 0# And Not tensionActivation) Then
        RecordFailure sfcInvalidConfiguration, "Проверьте цель материального шага ASD, положительные допуски и лимит итераций."
        Exit Function
    End If
    If Not mUseSpatialHistory Or Not HasPrincipalBoundaries Then
        RecordFailure sfcInvalidConfiguration, "Текущая мера сжатия требует пространственного ASD-отклика."
        Exit Function
    End If
    If LBound(baseLoad) <> 1 Or UBound(baseLoad) <> COMPONENT_COUNT Or LBound(direction) <> 1 Or UBound(direction) <> COMPONENT_COUNT Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Размер нагрузочной траектории не совпадает с материальным шагом."
    Dim hasDirection As Boolean, i As Long, size As Long, field() As Double, load(1 To COMPONENT_COUNT) As Double
    For i = 1 To COMPONENT_COUNT
        If direction(i) <> 0# Then hasDirection = True
    Next i
    If Not hasDirection Then Err.Raise 5, "CCoupledNewtonSolver", "Для материального шага нужна ненулевая переменная часть нагрузки."
    ConfigureControlledLoad baseLoad, direction
    mControlActive = True: mConsistentControl = False: mArcLoadProjection = 0#: mSpatialArcRadius = 0#
    mNearArcAbsoluteTolerance = 0#: mNearArcRelativeTolerance = 0#: Set mNearArcHybrid = Nothing
    ReDim mControlProjection(1 To mDegreeCount): mTargetControl = 0#
    If Not PrepareHybridScales() Then GoTo Unsuccessful
    field = mAccepted
    If Not IsMissing(initialField) Then field = initialField
    If LBound(field) <> 1 Or UBound(field) <> mDegreeCount Then Err.Raise 5, "CCoupledNewtonSolver", "Размер прогноза материального шага не совпадает с полем."
    size = mDegreeCount + 1: ReDim mHybridSeed(1 To size)
    For i = 1 To mDegreeCount: mHybridSeed(i) = field(i): Next i
    mHybridSeed(size) = initialLambda: mHybridOriginRevision = mAcceptedRevision
    mHybridAbsoluteTolerance = absoluteTolerance: mHybridRelativeTolerance = relativeTolerance
    ActivateHybridContext
    If checkSeed Then
        Dim strain(1 To COMPONENT_COUNT) As Double, unused() As Double
        YieldStrain point, side, field, strain
        If Not TryReadASDCompressionDriveAtStation(point, side, strain, targetStrain, unused, False) Then GoTo Unsuccessful
        If targetStrain <= 0# Then GoTo Unsuccessful
    End If
    Set mScalarControl = CreateASDCompressionConstraint(point, side, targetStrain, tensionActivation)
    If mScalarControl Is Nothing Then GoTo Unsuccessful
    Dim zero() As Double, solution() As Double, gradient() As Double, value As Double, solved As Boolean
    ReDim zero(1 To size)
    If Not mScalarControl.TryEvaluate(zero, False, value, gradient) Then
        RecordFailure sfcInvalidConfiguration, "Материал не поддерживает текущую меру сжатия однократного ASD."
        GoTo Finished
    End If
    Dim corrector As New CCoupledHybridSolver, equations As ICoupledEquationSystem, acceptance As ICoupledEquationAcceptance
    Set equations = Me: Set acceptance = Me
    Dim remainingSteps As Long, remainingCalls As Long, phase As Long, phaseSteps As Long, differenceStep As Double
    If checkSeed Then
        solution = zero
        GoTo CheckCompressionField
    End If
    If tensionActivation Then
        If SolveTensionActivation(zero, solution, absoluteTolerance, maxIterations) Then GoTo CheckCompressionField
        GoTo Unsuccessful
    End If
    If minimizeMaximum Then
        Dim acceptedMeasure As Double
        If Not TryReadAcceptedASDCompression(point, side, acceptedMeasure) Then GoTo Unsuccessful
        If Not TryBoundedCompressionStep(targetStrain - acceptedMeasure, maxIterations, solution, steelOrientation, _
                fieldRadius:=correctionRadius, centerRadiusAtAccepted:=centerCorrectionAtAccepted, _
                sufficientDeclineBelow:=sufficientDeclineBelow, stoppedAtSufficientDecline:=stoppedAtSufficientDecline) Then GoTo Unsuccessful
        GoTo CheckCompressionField
    End If
    If reducedCoordinates Or mUseReducedCompressionCorrector Then
        If TryReducedCompressionCoordinates(corrector, equations, zero, absoluteTolerance, maxIterations, solution) Then GoTo CheckCompressionField
        GoTo Unsuccessful ' Владелец продолжения уточняет материальный шаг от той же принятой истории.
    End If
    remainingSteps = maxIterations: remainingCalls = CLng((2# * size + 1#) * (maxIterations + 1#) + maxIterations)
    For phase = 1 To 2
        phaseSteps = remainingSteps: differenceStep = HYBRID_DIFFERENCE_STEP
        If phase = 1 And maxIterations >= 20 Then phaseSteps = maxIterations \ 2 ' Короткая исходная касательная оставляет часть общего бюджета для проверки физического масштаба разности.
        If phase = 2 Then differenceStep = HYBRID_DIFFERENCE_STEP * (0.001 / HYBRID_STRAIN_SCALE) ' Численный опорный масштаб 10^-3 не является пределом материала.
        solved = corrector.TrySolveLeastSquaresTrust(equations, zero, remainingCalls, phaseSteps, absoluteTolerance, solution, _
            relativeDifferenceStep:=differenceStep, initialRadius:=1#, acceptance:=acceptance)
        mIterations = mIterations + corrector.steps
        mHybridSteps = mHybridSteps + corrector.steps: mHybridMatrices = mHybridMatrices + corrector.JacobianCalls
        mHybridEvaluations = mHybridEvaluations + corrector.FunctionCalls
        remainingSteps = remainingSteps - corrector.steps: remainingCalls = remainingCalls - corrector.FunctionCalls
        If phase = 2 Or solved Or maxIterations < 20 Or remainingSteps < 1 Or remainingCalls < 1 Or WallTimeExpired Then Exit For
    Next phase
    If Not corrector.HasBestPoint Then GoTo Unsuccessful
CheckCompressionField:
    ReadEquationField solution, field, trialLambda
    If trialLambda <= 0# Then GoTo Unsuccessful
    If Not mScalarControl.TryEvaluate(solution, True, value, gradient) Then GoTo Unsuccessful
    If Abs(value) > absoluteTolerance Then GoTo Unsuccessful
    SetControlledLoad trialLambda, load
    If Not Evaluate(field, False) Then GoTo Unsuccessful
    Dim tolerance As Double: tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    If EquilibriumNorm(load, field) > tolerance Or Not GaugesVerified(tolerance) Then GoTo Unsuccessful
    For i = 1 To mDegreeCount
        mControlProjection(i) = gradient(i) / (mHybridScales(i) * mReferenceModulus)
        mTargetControl = mTargetControl + mControlProjection(i) * field(i)
    Next i
    mCandidate = field: PublishCandidate trialLambda
    mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; текущая мера сжатия ASD; точка: " & CStr(point) & _
        "; станция: " & CStr(side) & "; цель деформации: " & CStr(targetStrain) & "; остаток, МПа: " & CStr(value)
    If checkSeed Then
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; проверено поле внутри материального шага"
    ElseIf minimizeMaximum Then
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; ограниченная минимакс-поправка"
    ElseIf reducedCoordinates Or mUseReducedCompressionCorrector Then
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; служебные связи исключены, полное равновесие проверено"
    Else
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; фаз касательной: " & CStr(phase) & "; шаг разности: " & CStr(differenceStep)
    End If
    TryASDCompressionDriveStep = True
    GoTo Finished
Unsuccessful:
    RecordFailure sfcNumericalFailure, "Не подтверждено равновесие при заданной текущей мере сжатия ASD."
Finished:
    Set mScalarControl = Nothing: mHybridActive = False
    Exit Function
Failed:
    Dim number As Long, origin As String, description As String
    number = Err.number: origin = Err.source: description = Err.description
    Set mScalarControl = Nothing: mHybridActive = False: mCandidateReady = False
    If number <> 6 And number <> 11 Then Err.Raise number, origin, description
    RecordFailure sfcNumericalFailure, "Численная ошибка материального шага ASD. " & description
End Function

' Исключает линейные связи и восстанавливает реакции перед проверкой полной системы сжатия.
Private Function TryReducedCompressionCoordinates(ByVal corrector As CCoupledHybridSolver, ByVal equations As ICoupledEquationSystem, _
        ByRef origin() As Double, ByVal absoluteTolerance As Double, ByVal maxIterations As Long, ByRef solution() As Double) As Boolean
    Dim projected As New CCoupledGaugeEquations
    If Not projected.Prepare(equations, origin, GAUGE_COUNT) Then Exit Function
    Dim reducedEquation As ICoupledEquationSystem, reducedCheck As ICoupledEquationAcceptance
    Dim reducedSeed() As Double, reducedSolution() As Double, solved As Boolean
    ReDim reducedSeed(1 To projected.Count)
    Set reducedEquation = projected: Set reducedCheck = projected
    solved = corrector.TrySolveLeastSquaresTrust(reducedEquation, reducedSeed, 40, GeomMin(14, maxIterations), absoluteTolerance, reducedSolution, _
        relativeDifferenceStep:=0#, initialRadius:=1#, acceptance:=reducedCheck) ' Короткая попытка на локальных касательных без разностей всей системы.
    mIterations = mIterations + corrector.steps
    mHybridSteps = mHybridSteps + corrector.steps: mHybridMatrices = mHybridMatrices + corrector.JacobianCalls
    mHybridEvaluations = mHybridEvaluations + corrector.FunctionCalls
    If solved Then TryReducedCompressionCoordinates = projected.TryMap(reducedSolution, solution)
End Function

' Пробует достаточную линейную поправку с обязательной проверкой исходного нелинейного равновесия.
Friend Sub UseSufficientMinimaxCorrection(ByVal enabled As Boolean)
    mAllowSufficientMinimax = enabled
End Sub

' Показывает, различались ли односторонние касательные стали в пределах машинной точности на этой пробе.
Friend Property Get MinimaxAtYieldCorner() As Boolean
    MinimaxAtYieldCorner = mMinimaxAtCorner
End Property

' Минимизирует наибольшую нормированную невязку при ограничении шага в тензорной метрике сечения.
' Каждая проба пересчитывает материал от одной принятой истории. Кандидат проверяется полными уравнениями вызывающей процедуры.
Private Function TryBoundedCompressionStep(ByVal strainStep As Double, ByVal maxIterations As Long, ByRef solution() As Double, _
        ByVal steelOrientation As Long, Optional ByVal phaseTolerance As Double = 0#, _
        Optional ByVal principalTolerance As Double = 0#, Optional ByVal fieldRadius As Double = 0#, Optional ByVal checkSeed As Boolean = False, Optional ByVal refinedControl As Boolean = False, _
        Optional ByVal reuseMinimaxBasis As Boolean = False, Optional ByVal forecastWideProbe As Boolean = False, _
        Optional ByVal centerRadiusAtAccepted As Boolean = False, Optional ByVal sufficientDeclineBelow As Double = 0#, _
        Optional ByRef stoppedAtSufficientDecline As Boolean = False) As Boolean
    If strainStep <= 0# Then Exit Function
    Dim physical As Long, size As Long, free As Long, i As Long, iteration As Long, cut As Long
    physical = mGaugeStart - 1: size = mDegreeCount + 1: free = physical - GAUGE_COUNT
    Dim tangent() As Double, residual() As Double, matrix() As Double, reduced() As Double, trialResidual() As Double
    Dim widths() As Double, delta() As Double, correction() As Double, trial() As Double, projection() As Double
    Dim area As Double, length As Double, score As Double, candidateScore As Double, forceTolerance As Double, controlTolerance As Double
    Dim norm As Double, predicted As Double, candidateNorm As Double, ratio As Double, radius As Double, fraction As Double
    Dim optimizer As New CCoupledMinimaxStep, advanced As Boolean, candidateLoad As Double
    If reuseMinimaxBasis And fieldRadius = 0# And phaseTolerance = 0# And principalTolerance = 0# And _
        steelOrientation = 0 And mFieldConstraint Is Nothing And mScalarControl Is Nothing Then optimizer.EnableBasisReuse
    Dim trialField() As Double, anchor() As Double, unusedLoad As Double, inside As Boolean
    Dim strategy As Long, beginStrategy As Long, ready As Boolean
    Dim reuseNext As Boolean, usedRetained As Boolean
    Dim sufficientNorm As Double, linearTarget As Double, paused As Boolean
    If mAllowSufficientMinimax And Not refinedControl And fieldRadius = 0# And phaseTolerance = 0# And principalTolerance = 0# And _
            mFieldConstraint Is Nothing And mScalarControl Is Nothing Then
        If HasPrincipalBoundaries Then sufficientNorm = 0.7 ' Запас для отличия линейного прогноза от нелинейной невязки.
    End If
    Dim probeDecline As Boolean
    probeDecline = (sufficientDeclineBelow > 0# And fieldRadius > 0# And Not mScalarControl Is Nothing)
    If probeDecline Then sufficientNorm = 0.7
    Dim recent(1 To 6) As Double, firstScore As Double, sample As Long
    Dim scoreForForecast As Double, previousScore As Double, bestContraction As Double, k As Long
    ReDim solution(1 To size), trial(1 To size), widths(1 To size - GAUGE_COUNT)
    mSection.CopyResultantResidualProjection projection
    mSection.CopyResultantResidualScales area, length
    Dim load(1 To COMPONENT_COUNT) As Double
    SetControlledLoad mHybridSeed(size), load
    forceTolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    controlTolerance = GeomMin(mHybridAbsoluteTolerance, 0.1 * strainStep * mReferenceModulus)
    If principalTolerance > 0# Then controlTolerance = principalTolerance
    If centerRadiusAtAccepted Then
        anchor = mAccepted
    ElseIf fieldRadius > 0# Then
        ReadEquationField solution, anchor, unusedLoad
    End If

    ' Эта проверка предназначена для ранее принятой пробы на той же предыстории.
    ' Заново оценивает те же минимакс-уравнения без построения производных.
    If checkSeed And Not WallTimeExpired Then
        If ReadMinimaxEquations(solution, False, forceTolerance, controlTolerance, area, residual, tangent, score, norm, _
                steelOrientation, phaseTolerance) Then
            If score <= 1# Then TryBoundedCompressionStep = True: Exit Function ' Повторное чтение допустимого поля не улучшает его до внутреннего запаса нового поиска.
        End If
    End If
    radius = 1#: advanced = True
    For iteration = 1 To maxIterations
        If WallTimeExpired Then Exit Function
        ' После отклонения всех проб меняется только радиус. Поле, принятая история и уравнения сохранены.
RefreshGuideTangent:
        usedRetained = False
        If advanced And reuseNext Then
            residual = trialResidual: score = candidateScore: norm = candidateNorm
            reuseNext = False: usedRetained = True
        ElseIf advanced Then
            If Not ReadMinimaxEquations(solution, True, forceTolerance, controlTolerance, area, residual, tangent, score, norm, steelOrientation, phaseTolerance, refinedControl) Then Exit Function
            If score <= 0.97 Then TryBoundedCompressionStep = True: Exit Function
            If mMinimaxBasis Is Nothing Then
                PrepareSpatialArcMetric
                Dim basis As New CCoupledMinimaxBasis
                If Not basis.Prepare(physical, GAUGE_COUNT, tangent, mSpatialArcMetric, mHybridScales) Then Exit Function
                Set mMinimaxBasis = basis
            End If
            BuildMinimaxMatrix tangent, projection, forceTolerance, controlTolerance, matrix, phaseTolerance
            mMinimaxBasis.Reduce matrix, strainStep, reduced
        End If
        ' Досрочно возвращает управление продолжению, если наблюдавшегося сокращения невязки не хватает на оставшиеся итерации.
        If mGuideContractionCheck Or forecastWideProbe Then
            sample = (iteration - 1) Mod 6 + 1
            scoreForForecast = score
            If iteration = 1 Then firstScore = scoreForForecast
            recent(sample) = scoreForForecast
            If (iteration > 5 And scoreForForecast > 9.7) Or _
                    (forecastWideProbe And iteration >= 11 And radius <= 0.125 And scoreForForecast > 1.25) Then
                If scoreForForecast > 0.5 * firstScore Or radius <= 0.125 Then
                    bestContraction = 0#: previousScore = recent(sample Mod 6 + 1)
                    For k = 1 To 5
                        If recent((sample + k) Mod 6 + 1) > 0# Then
                            bestContraction = GeomMax(bestContraction, Log(previousScore / recent((sample + k) Mod 6 + 1)))
                            previousScore = recent((sample + k) Mod 6 + 1)
                        End If
                    Next k
                    If Log(scoreForForecast / 0.97) > 2# * bestContraction * (maxIterations - iteration + 2) Then
                        mGuideProbeDeferred = True: Exit Function
                    End If
                End If
            End If
        End If
        For i = 1 To free: widths(i) = radius: Next i
        For i = free + 1 To UBound(widths): widths(i) = -1#: Next i
        beginStrategy = 2
        If refinedControl And fieldRadius = 0# And phaseTolerance = 0# And _
                mFieldConstraint Is Nothing And mScalarControl Is Nothing Then beginStrategy = 1
        For strategy = beginStrategy To 2
            If strategy = 1 Then
                ready = TryPhaseConstrainedQR(reduced, residual, free, radius, norm, delta, predicted)
            Else
                linearTarget = 0#
                If norm > 0.97 Then linearTarget = sufficientNorm
                ready = optimizer.TryMinimize(reduced, residual, widths, delta, predicted, linearTarget, paused)
                If paused Then
                    If WallTimeExpired Then Exit Function
                    If ready Then
                        mMinimaxBasis.Expand delta, strainStep, correction
                        For i = 1 To size: trial(i) = solution(i) + correction(i): Next i
                        candidateLoad = mHybridSeed(size) + mHybridScales(size) * trial(size)
                        inside = True
                        If probeDecline Then
                            ReadEquationField trial, trialField, unusedLoad
                            inside = (candidateLoad < sufficientDeclineBelow And SpatialFieldDistance(anchor, trialField) <= fieldRadius)
                        End If
                        If candidateLoad > 0# And inside Then
                            If ReadMinimaxEquations(trial, False, forceTolerance, controlTolerance, area, trialResidual, tangent, _
                                    candidateScore, candidateNorm, phaseTolerance:=phaseTolerance) Then
                                If candidateScore <= 0.97 Then
                                    mIterations = mIterations + 1: stoppedAtSufficientDecline = probeDecline
                                    solution = trial: TryBoundedCompressionStep = True: Exit Function
                                End If
                            End If
                        End If
                    End If
                    ready = optimizer.ResumeMinimize(reduced, residual, widths, delta, predicted)
                End If
                If Not ready Then
                    If Not usedRetained Then Exit Function
                    advanced = True: GoTo RefreshGuideTangent
                End If
            End If
            If Not ready Then GoTo NextStrategy
            mIterations = mIterations + 1
            mMinimaxBasis.Expand delta, strainStep, correction
            If fieldRadius > 0# Then
                RefineMinimaxSpatialCorrection optimizer, solution, anchor, fieldRadius, strainStep, _
                    reduced, residual, widths, correction, predicted
            End If
            fraction = 1#: advanced = False
            For cut = 0 To 4
                If WallTimeExpired Then Exit Function
                For i = 1 To size: trial(i) = solution(i) + fraction * correction(i): Next i
                candidateLoad = mHybridSeed(size) + mHybridScales(size) * trial(size)
                inside = True
                If fieldRadius > 0# Then
                    ReadEquationField trial, trialField, unusedLoad
                    inside = (SpatialFieldDistance(anchor, trialField) <= fieldRadius)
                End If
                If candidateLoad > 0# And inside Then
                    If Not ReadMinimaxEquations(trial, False, forceTolerance, controlTolerance, area, trialResidual, tangent, candidateScore, candidateNorm, phaseTolerance:=phaseTolerance) Then Exit Function
                    If candidateScore <= 0.97 Or candidateNorm < norm - 0.000001 * GeomMax(norm, 1#) Then
                        solution = trial: advanced = True
                        If candidateScore <= 0.97 Then TryBoundedCompressionStep = True: Exit Function
                        ratio = (norm - candidateNorm) / GeomMax(fraction * (norm - predicted), 0.00000000000001)
                        ' Один раз используем касательную той же истории после хорошего полного шага.
                        reuseNext = (mReuseGuideTangent And Not usedRetained And (refinedControl Or mReuseOrdinaryTurnTangent) And _
                            fieldRadius = 0# And phaseTolerance = 0# And _
                            mFieldConstraint Is Nothing And mScalarControl Is Nothing And cut = 0 And candidateNorm <= 0.5 * norm And ratio >= 0.65)
                        If ratio > 0.65 And cut = 0 Then radius = GeomMin(8#, 1.7 * radius) Else radius = 0.8 * radius
                        Exit For
                    End If
                End If
                fraction = fraction * 0.5
            Next cut
            If advanced Then Exit For
NextStrategy:
        Next strategy
        If Not advanced Then
            If usedRetained Then
                advanced = True: GoTo RefreshGuideTangent ' Отказ старой касательной требует пересборки в той же точке и с тем же радиусом.
            End If
            radius = 0.3 * radius
        End If
        If radius < 0.00001 Then Exit Function
    Next iteration
End Function

' Строит пробу по всем строкам нормированного остатка. Нулевые столбцы дополняют прямоугольную задачу до квадратной.
' Множители связей и нагрузка сохраняются. Физические границы остаются у исходной проверки равновесия.
Private Function TryPhaseConstrainedQR(ByRef matrix() As Double, ByRef residual() As Double, ByVal free As Long, _
        ByVal radius As Double, ByVal currentNorm As Double, ByRef delta() As Double, ByRef predicted As Double) As Boolean
    Dim rows As Long, columns As Long, i As Long, j As Long
    rows = UBound(residual): columns = UBound(matrix, 1)
    If rows < columns Or free > columns Then Exit Function
    Dim phase() As Double, particular() As Double, reflected() As Double, columnNorm() As Double
    Dim beta As Double, phaseNorm As Double, product As Double, particularFactor As Double
    ReDim phase(1 To columns), particular(1 To columns), reflected(1 To columns), columnNorm(1 To columns - 1)
    For j = 1 To columns: phaseNorm = phaseNorm + matrix(j, rows) ^ 2: Next j
    If phaseNorm <= 0# Then Exit Function
    phaseNorm = Sqr(phaseNorm): particularFactor = -residual(rows) / phaseNorm
    For j = 1 To columns
        phase(j) = matrix(j, rows) / phaseNorm
        particular(j) = particularFactor * phase(j)
        If j <= free And Abs(particular(j)) > radius Then Exit Function
    Next j
    If phase(1) < 0# Then phase(1) = phase(1) - 1# Else phase(1) = phase(1) + 1#
    For j = 1 To columns: beta = beta + phase(j) ^ 2: Next j
    beta = 2# / beta
    Dim padded() As Double, reducedResidual() As Double, solution() As Double, projected() As Double
    Dim entry As Double, representative As Double
    ReDim padded(1 To rows - 1, 1 To rows - 1), reducedResidual(1 To rows - 1), projected(1 To columns)
    For i = 1 To rows - 1
        product = 0#: entry = residual(i)
        For j = 1 To columns
            product = product + matrix(j, i) * phase(j)
            entry = entry + matrix(j, i) * particular(j)
        Next j
        product = beta * product: reducedResidual(i) = entry
        For j = 2 To columns
            entry = matrix(j, i) - product * phase(j)
            padded(j - 1, i) = entry: columnNorm(j - 1) = columnNorm(j - 1) + entry * entry
        Next j
    Next i
    For j = 1 To columns - 1
        If j < free Then representative = representative + columnNorm(j)
        columnNorm(j) = Sqr(columnNorm(j))
        If columnNorm(j) > 0# Then
            For i = 1 To rows - 1: padded(j, i) = padded(j, i) / columnNorm(j): Next i
        End If
    Next j
    If representative <= 0# Then Exit Function
    Dim factorization As New CCoupledHybridFactorization, damping As Double, tries As Long
    factorization.Factor padded, reducedResidual, rows - 1, True
    If Not factorization.TryLeastSquaresRadius(radius * Sqr(representative / free), damping, solution, tries) Then Exit Function
    product = 0#
    For j = 2 To columns
        If columnNorm(j - 1) > 0# Then projected(j) = solution(j - 1) / columnNorm(j - 1)
        product = product + phase(j) * projected(j)
    Next j
    product = beta * product
    Dim factor As Double: factor = 1#
    For j = 1 To columns
        reflected(j) = projected(j) - product * phase(j)
        If j <= free Then
            If reflected(j) > 0# Then
                factor = GeomMin(factor, (radius - particular(j)) / reflected(j))
            ElseIf reflected(j) < 0# Then
                factor = GeomMin(factor, (-radius - particular(j)) / reflected(j))
            End If
        End If
    Next j
    ReDim delta(1 To columns)
    For j = 1 To columns: delta(j) = particular(j) + factor * reflected(j): Next j
    predicted = 0#
    For i = 1 To rows
        entry = residual(i)
        For j = 1 To columns: entry = entry + matrix(j, i) * delta(j): Next j
        predicted = GeomMax(predicted, Abs(entry))
    Next i
    TryPhaseConstrainedQR = (predicted < currentNorm)
End Function


' Вводит касательные плоскости тензорной сферы в линейную задачу, если её свободная поправка вышла за радиус.
' Геометрический запас считается от текущего допустимого поля. Приёмка по полной невязке остаётся у вызывающего метода.
Private Sub RefineMinimaxSpatialCorrection(ByVal optimizer As CCoupledMinimaxStep, ByRef solution() As Double, _
        ByRef anchor() As Double, ByVal fieldRadius As Double, ByVal strainStep As Double, ByRef reduced() As Double, _
        ByRef residual() As Double, ByRef widths() As Double, ByRef correction() As Double, ByRef predicted As Double)
    Const MAX_PLANES As Long = 4
    Dim trial() As Double, probe() As Double, movement() As Double, normal() As Double, current() As Double
    Dim fullPlane() As Double, newPlane() As Double, planes() As Double, bounds() As Double, delta() As Double
    Dim size As Long, physical As Long, index As Long, degree As Long, count As Long
    Dim ignoredLoad As Double, length As Double, gap As Double, localPrediction As Double, component As Double
    size = UBound(solution): physical = mGaugeStart - 1
    ReDim trial(1 To size), movement(1 To physical), normal(1 To physical), fullPlane(1 To size, 1 To 1)
    For count = 1 To MAX_PLANES
        If WallTimeExpired Then Exit Sub
        For index = 1 To size: trial(index) = solution(index) + correction(index): Next index
        ReadEquationField trial, probe, ignoredLoad
        For index = 1 To physical: movement(index) = probe(index) - anchor(index): Next index
        length = 0#
        For index = 1 To physical
            component = 0#
            For degree = 1 To physical: component = component + mSpatialArcMetric(degree, index) * movement(degree): Next degree
            normal(index) = component: length = length + movement(index) * component
        Next index
        length = Sqr(GeomMax(0#, length))
        If length <= fieldRadius Then Exit Sub
        If count = 1 Then
            ReadEquationField solution, current, ignoredLoad
            ReDim planes(1 To UBound(widths), 1 To MAX_PLANES), bounds(1 To MAX_PLANES)
        End If
        gap = fieldRadius
        For index = 1 To physical
            gap = gap - (current(index) - anchor(index)) * (normal(index) / length)
            fullPlane(index, 1) = mHybridScales(index) * (normal(index) / length)
        Next index
        If gap < -0.00000001 * fieldRadius Then Exit Sub
        bounds(count) = GeomMax(0#, gap)
        mMinimaxBasis.Reduce fullPlane, strainStep, newPlane
        For index = 1 To UBound(widths): planes(index, count) = newPlane(index, 1): Next index
        If Not optimizer.TryMinimizeConstrained(reduced, residual, widths, planes, bounds, count, delta, localPrediction) Then Exit Sub
        mMinimaxSpatialPlanes = mMinimaxSpatialPlanes + 1
        mMinimaxBasis.Expand delta, strainStep, correction
        predicted = localPrediction
    Next count
End Sub

' Нормирует слабые уравнения, интегралы Qx и Qy и меру сжатия. Приёмка учитывает все шесть интегральных усилий и кинематические связи.
Private Function ReadMinimaxEquations(ByRef coordinates() As Double, ByVal withMatrix As Boolean, ByVal forceTolerance As Double, _
        ByVal controlTolerance As Double, ByVal area As Double, ByRef residual() As Double, ByRef tangent() As Double, _
        ByRef score As Double, ByRef norm As Double, Optional ByVal steelOrientation As Long = 0, Optional ByVal phaseTolerance As Double = 0#, Optional ByVal refinedControl As Boolean = False) As Boolean
    Dim raw() As Double, load(1 To COMPONENT_COUNT) As Double, physical As Long, size As Long, i As Long, factor As Double, tolerance As Double
    If Not ReadEquationSystem(coordinates, withMatrix, raw, tangent, True, centeredProbe:=Not refinedControl, steelOrientation:=steelOrientation) Then Exit Function
    size = mDegreeCount + 1: physical = mGaugeStart - 1
    factor = mHybridSeed(size) + mHybridScales(size) * coordinates(size)
    For i = 1 To COMPONENT_COUNT: load(i) = mBaseLoad(i) + factor * mLoadDirection(i): Next i
    tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    ReDim residual(1 To physical + 3): norm = 0#
    score = mSection.ResultantResidualNorm(mTrialResultants, load) / tolerance
    For i = 1 To physical
        residual(i) = raw(i) / forceTolerance
        score = GeomMax(score, Abs(raw(i)) / tolerance)
    Next i
    For i = mGaugeStart To mDegreeCount: score = GeomMax(score, Abs(raw(i)) / tolerance): Next i
    residual(physical + 1) = (mTrialResultants(5) - load(5)) / (area * forceTolerance)
    residual(physical + 2) = (mTrialResultants(6) - load(6)) / (area * forceTolerance)
    residual(physical + 3) = raw(size) / controlTolerance
    score = GeomMax(score, Abs(residual(physical + 3)))
    If phaseTolerance > 0# Then
        Dim phaseField() As Double, phaseFactor As Double
        ReadEquationField coordinates, phaseField, phaseFactor
        ReDim Preserve residual(1 To physical + 4)
        residual(physical + 4) = ControlResidual(phaseField) / phaseTolerance
        score = GeomMax(score, Abs(residual(physical + 4)))
    End If
    For i = 1 To UBound(residual): norm = GeomMax(norm, Abs(residual(i))): Next i
    ReadMinimaxEquations = True
End Function

' Строит касательную тех же нормированных уравнений; проекции интегралов используют фактическую квадратуру сечения.
Private Sub BuildMinimaxMatrix(ByRef tangent() As Double, ByRef projection() As Double, ByVal forceTolerance As Double, _
        ByVal controlTolerance As Double, ByRef matrix() As Double, Optional ByVal phaseTolerance As Double = 0#)
    Dim physical As Long, size As Long, i As Long, j As Long, value As Double
    physical = mGaugeStart - 1: size = mDegreeCount + 1
    ReDim matrix(1 To size, 1 To physical + 3)
    If phaseTolerance > 0# Then ReDim matrix(1 To size, 1 To physical + 4)
    For j = 1 To size
        For i = 1 To physical
            value = tangent(j, i) / forceTolerance: matrix(j, i) = value
            matrix(j, physical + 1) = matrix(j, physical + 1) + projection(i, 5) * value
            matrix(j, physical + 2) = matrix(j, physical + 2) + projection(i, 6) * value
        Next i
        matrix(j, physical + 3) = tangent(j, size) / controlTolerance
        If phaseTolerance > 0# And j <= physical Then _
            matrix(j, physical + 4) = mControlProjection(j) * mHybridScales(j) * mReferenceModulus / phaseTolerance
    Next j
End Sub

' Обновляет шесть внешних усилий и их заранее нормированные уравнения.
Private Sub SetControlledLoad(ByVal Lambda As Double, ByRef load() As Double)
    mCurrentControlLambda = Lambda
    Dim i As Long
    For i = 1 To COMPONENT_COUNT
        load(i) = mBaseLoad(i) + Lambda * mLoadDirection(i)
    Next i
    For i = 1 To mDegreeCount
        mExternal(i) = mBaseEquations(i) + Lambda * mDirectionEquations(i)
    Next i
End Sub

' Решает поправку Ньютона. При управлении деформацией добавляет столбец
' производной нагрузки по lambda и строку выбранной меры деформации.
Private Function SolveCorrection(ByRef field() As Double, ByRef correction() As Double) As Boolean
    Dim started As Double: started = Timer
    On Error GoTo Failed
    SolveCorrection = SolveCorrectionCore(field, correction)
    mTestProfileSolveCorrectionSeconds = mTestProfileSolveCorrectionSeconds + PerformanceElapsedSeconds(started)
    Exit Function
Failed:
    Dim number As Long, origin As String, reason As String
    number = Err.number: origin = Err.source: reason = Err.description
    mTestProfileSolveCorrectionSeconds = mTestProfileSolveCorrectionSeconds + PerformanceElapsedSeconds(started)
    Err.Raise number, origin, reason
End Function

' Решает линейную поправку текущего равновесия без изменения принятой материальной истории.
Private Function SolveCorrectionCore(ByRef field() As Double, ByRef correction() As Double) As Boolean
    Dim i As Long
    If Not mControlActive Then
        correction = mResidual
        For i = 1 To mDegreeCount: correction(i) = -correction(i): Next i
        SolveCorrectionCore = mSystem.Solve(mMatrix, correction, mDegreeCount)
        Exit Function
    End If

    Dim augmented() As Double, size As Long
    size = mDegreeCount + 1
    ReDim correction(1 To size)
    BuildControlledMatrix augmented, size, field
    For i = 1 To mDegreeCount: correction(i) = -mResidual(i): Next i
    correction(size) = -ControlResidual(field)
    SolveCorrectionCore = mSystem.Solve(augmented, correction, size)
End Function

' Возвращает направление уточнения пробного поля с сохранённой касательной управляющей строки.
Friend Function TryControlledTrialDirection(ByRef correction() As Double) As Boolean
    RequireCandidate
    If Not mControlActive Or mEnvelopeControl Or WallTimeExpired Then Exit Function
    If Not Evaluate(mCandidate, True, True, recordTrial:=Not mUseSpatialHistory, _
            consistentBranch:=mConsistentControl, refinedBranch:=mRefinedControlTangent) Then Exit Function
    TryControlledTrialDirection = SolveCorrection(mCandidate, correction)
End Function

' Вычисляет регуляризованные поправки в метрике поля. Связи сечения исключены точно.
Friend Function TryDampedFieldDirections(ByRef directions() As Double, ByVal count As Long) As Boolean
    RequireCandidate
    If Not mControlActive Or mEnvelopeControl Or WallTimeExpired Or count < 1 Then Exit Function
    If Not Evaluate(mCandidate, True, True, recordTrial:=Not mUseSpatialHistory, _
            consistentBranch:=mConsistentControl, refinedBranch:=mRefinedControlTangent) Then Exit Function
    Dim physical As Long, free As Long, n As Long, size As Long, i As Long, j As Long, k As Long
    physical = mGaugeStart - 1: free = physical - GAUGE_COUNT: n = free + 1: size = mDegreeCount + 1
    Dim matrix() As Double, right() As Double, left() As Double, coupling() As Double, units() As Double
    Dim basis As New CCoupledMinimaxBasis, reaction As New CCoupledNullSpace
    BuildControlledMatrix matrix, size, mCandidate
    PrepareSpatialArcMetric
    ReDim units(1 To physical), coupling(1 To GAUGE_COUNT, 1 To physical)
    For i = 1 To physical
        units(i) = 1#
        For j = 1 To GAUGE_COUNT: coupling(j, i) = matrix(physical + j, i): Next j
    Next i
    If Not basis.Prepare(physical, GAUGE_COUNT, matrix, mSpatialArcMetric, units) Then Exit Function
    If Not reaction.Prepare(coupling, physical, GAUGE_COUNT) Then Exit Function
    basis.CopyFieldLoadProjection 1#, right: reaction.CopyNullBasis left
    Dim tangent() As Double, reduced() As Double, residual() As Double, value As Double, fieldNorm As Double, loadNorm As Double
    ReDim tangent(1 To n, 1 To physical), reduced(1 To n, 1 To n), residual(1 To n)
    For i = 1 To physical
        For j = 1 To free
            value = 0#
            For k = 1 To physical: value = value + matrix(k, i) * right(k, j): Next k
            tangent(j, i) = value
        Next j
        tangent(n, i) = matrix(size, i)
        For j = 1 To free
            residual(j) = residual(j) + left(j, i) * mResidual(i)
            reduced(j, n) = reduced(j, n) + matrix(i, size) * right(i, j)
            For k = 1 To n: reduced(k, j) = reduced(k, j) + left(j, i) * tangent(k, i): Next k
        Next j
    Next i
    residual(n) = ControlResidual(mCandidate)
    ' Единая шкала для всех осей поля сохраняет независимость от поворота ортонормированного базиса.
    For i = 1 To n
        For j = 1 To free: fieldNorm = fieldNorm + reduced(j, i) ^ 2: Next j
        loadNorm = loadNorm + reduced(n, i) ^ 2
    Next i
    If fieldNorm <= 0# Or loadNorm <= 0# Then Exit Function
    fieldNorm = Sqr(fieldNorm / free): loadNorm = Sqr(loadNorm)
    For i = 1 To n
        For j = 1 To free: reduced(j, i) = reduced(j, i) / fieldNorm: Next j
        reduced(n, i) = reduced(n, i) / loadNorm
    Next i
    Dim qr As New CCoupledHybridFactorization, increment() As Double, derivative As Double, stepIndex As Long
    Dim unbalanced() As Double, coefficients() As Double, parameter As Double
    ReDim directions(1 To size, 1 To count), unbalanced(1 To physical)
    qr.Factor reduced, residual, n, True
    parameter = 0.001
    For stepIndex = 1 To count
        If WallTimeExpired Then Exit Function
        If Not qr.TryDampedStep(parameter, increment, derivative) Then Exit Function
        For j = 1 To free: increment(j) = increment(j) / fieldNorm: Next j
        increment(n) = increment(n) / loadNorm
        For i = 1 To physical
            unbalanced(i) = mResidual(i) + tangent(n, i) * increment(n)
            For j = 1 To free
                directions(i, stepIndex) = directions(i, stepIndex) + right(i, j) * increment(j)
                unbalanced(i) = unbalanced(i) + tangent(j, i) * increment(j)
            Next j
        Next i
        reaction.FitColumns unbalanced, coefficients
        For i = 1 To GAUGE_COUNT: directions(physical + i, stepIndex) = -coefficients(i): Next i
        directions(size, stepIndex) = increment(n)
        parameter = parameter / 10#
    Next stepIndex
    TryDampedFieldDirections = True
End Function

' Пересматривает ветви стали без изменения принятой истории и базовой матрицы.
' После отказа локального направления использует касательную бетонного остатка.
Private Sub RefineSteelCorrection(ByRef field() As Double, ByRef correction() As Double, ByVal useFieldTangent As Boolean)
    If Not useFieldTangent Then
        mSteelBranchBuilds = mSteelBranchBuilds + mSteelCorrector.Refine(field, mMatrix, mResidual, correction)
        Exit Sub
    End If
    Dim concrete() As Double
    mSteelFieldTangents = mSteelFieldTangents + 1
    If Not mSteelCorrector.TryConcreteTangent(field, mExternal, concrete, mEvaluations) Then Exit Sub
    mSteelBranchBuilds = mSteelBranchBuilds + mSteelCorrector.Refine(field, concrete, mResidual, correction, concreteMatrix:=True)
End Sub

' Завершает близкую к равновесию пространственную пробу при том же
' управлении. Малая поправка нужна там, где демпфирование Ньютона
' не уменьшает действительный остаток после возврата материалов.
Private Function TrySmallStrainEquilibrium(ByRef field() As Double, ByVal Lambda As Double, _
        ByRef load() As Double, ByVal norm As Double, ByVal tolerance As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByRef trialLambda As Double) As Boolean
    Dim force() As Double, forceResidual() As Double, equality() As Double, equalityResidual() As Double
    Dim scales() As Double, strain() As Double, correction() As Double, trial() As Double
    Dim optimizer As New CCoupledStepOptimizer, i As Long, row As Long, fraction As Double, radius As Double
    Dim trialTolerance As Double
    On Error GoTo UnavailableCorrection
    SetControlledLoad Lambda, load
    If Not Evaluate(field, True, recordTrial:=False, refinedBranch:=True) Then Exit Function
    If Not BuildSmallStrainSystem(field, load, tolerance, force, forceResidual, equality, equalityResidual, scales) Then Exit Function
    mSection.CopySpatialStrainCoefficients SPATIAL_HALF_STEP, strain
    For row = 1 To UBound(strain, 2)
        For i = 1 To UBound(scales)
            strain(i, row) = strain(i, row) / scales(i)
        Next i
    Next row
    radius = SMALL_STRAIN_RADIUS * norm ' Столбцы касательной приведены к единичному максимуму.
    If Not optimizer.TryMinimizeStrain(force, forceResidual, equality, equalityResidual, strain, _
            radius, SMALL_STRAIN_FORCE_FRACTION * tolerance, correction, mWallBudget) Then Exit Function

    For i = 1 To UBound(scales)
        correction(i) = correction(i) / scales(i)
    Next i
    ReDim trial(1 To mDegreeCount)
    fraction = 1#
    Do While fraction >= 0.125
        For i = 1 To mDegreeCount
            trial(i) = field(i) + fraction * correction(i)
        Next i
        trialLambda = Lambda + fraction * correction(mDegreeCount + 1)
        SetControlledLoad trialLambda, load
        trialTolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
        If Evaluate(trial, False, recordTrial:=False) Then
            If EquilibriumNorm(load, trial) <= trialTolerance And GaugesVerified(trialTolerance) Then
                If Evaluate(trial, False) Then
                    If EquilibriumNorm(load, trial) <= trialTolerance And GaugesVerified(trialTolerance) Then
                        mCandidate = trial
                        TrySmallStrainEquilibrium = True
                        Exit Function
                    End If
                ElseIf mFailureCode <> sfcNumericalFailure And mFailureCode <> sfcSingularTangent Then
                    Exit Function
                End If
            End If
        ElseIf mFailureCode <> sfcNumericalFailure And mFailureCode <> sfcSingularTangent Then
            Exit Function
        End If
        fraction = fraction * 0.5
    Loop
    Exit Function

UnavailableCorrection:
    If Err.number <> 6 And Err.number <> 7 And Err.number <> 11 Then Err.Raise Err.number, Err.source, Err.description
End Function

' Приводит касательную и правую часть к общей шкале координат.
' Шесть усилий проверяются как отдельные силовые строки, а связи
' и уравнение управления задаются точными равенствами.
Private Function BuildSmallStrainSystem(ByRef field() As Double, ByRef load() As Double, ByVal tolerance As Double, _
        ByRef force() As Double, ByRef forceResidual() As Double, ByRef equality() As Double, _
        ByRef equalityResidual() As Double, ByRef scales() As Double) As Boolean
    Dim matrix() As Double, residual() As Double
    Dim size As Long, i As Long, j As Long
    size = mDegreeCount + 1
    BuildControlledMatrix matrix, size, field
    ReDim residual(1 To size), scales(1 To size)
    For i = 1 To mDegreeCount
        residual(i) = mResidual(i)
    Next i
    residual(size) = ControlResidual(field)
    For i = mGaugeStart To mDegreeCount
        residual(i) = residual(i) * mReferenceModulus
        For j = 1 To size
            matrix(j, i) = matrix(j, i) * mReferenceModulus
        Next j
    Next i
    BuildSmallStrainSystem = PrepareSmallStrainSystem(matrix, residual, load, tolerance, _
        force, forceResidual, equality, equalityResidual, scales)
End Function

' Собирает ограничения малой поправки из уже нормированных силовых строк и выбранного уравнения управления.
Private Function PrepareSmallStrainSystem(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef load() As Double, ByVal tolerance As Double, ByRef force() As Double, ByRef forceResidual() As Double, _
        ByRef equality() As Double, ByRef equalityResidual() As Double, ByRef scales() As Double) As Boolean
    Dim projection() As Double
    Dim size As Long, weakRows As Long, i As Long, j As Long, k As Long, row As Long
    Dim maximum As Double, factor As Double, normalized As Double, direct As Double, area As Double, lengthScale As Double
    size = mDegreeCount + 1: weakRows = mGaugeStart - 1
    ReDim scales(1 To size)
    For j = 1 To size
        maximum = 0#
        For i = 1 To size
            maximum = GeomMax(maximum, Abs(matrix(j, i)))
        Next i
        If maximum = 0# Then Exit Function
        scales(j) = maximum
        For i = 1 To size
            matrix(j, i) = matrix(j, i) / maximum
        Next i
    Next j
    ReDim force(1 To size, 1 To weakRows + COMPONENT_COUNT), forceResidual(1 To weakRows + COMPONENT_COUNT)
    ReDim equality(1 To size, 1 To GAUGE_COUNT + 1), equalityResidual(1 To GAUGE_COUNT + 1)
    For i = 1 To weakRows
        forceResidual(i) = residual(i)
        For j = 1 To size
            force(j, i) = matrix(j, i)
        Next j
    Next i
    For i = mGaugeStart To size
        row = i - weakRows: maximum = 0#
        For j = 1 To size
            maximum = GeomMax(maximum, Abs(matrix(j, i)))
        Next j
        If maximum = 0# Then Exit Function
        equalityResidual(row) = residual(i) / maximum
        For j = 1 To size
            equality(j, row) = matrix(j, i) / maximum
        Next j
    Next i

    mSection.CopyResultantResidualProjection projection
    mSection.CopyResultantResidualScales area, lengthScale
    For k = 1 To COMPONENT_COUNT
        row = weakRows + k: normalized = 0#
        For i = 1 To weakRows
            factor = projection(i, k)
            If factor <> 0# Then
                normalized = normalized + factor * residual(i)
                For j = 1 To size
                    force(j, row) = force(j, row) + factor * matrix(j, i)
                Next j
            End If
        Next i
        direct = (mTrialResultants(k) - load(k)) / area
        If k >= 2 And k <= 4 Then direct = direct / lengthScale
        If Abs(normalized - direct) > 0.001 * tolerance Then Exit Function ' Проверяем замыкание проекции на исходном поле.
        forceResidual(row) = direct
    Next k
    PrepareSmallStrainSystem = True
End Function

' Добавляет неизвестный множитель и уравнение управления деформацией.
Private Sub BuildControlledMatrix(ByRef augmented() As Double, ByVal size As Long, ByRef field() As Double)
    Dim i As Long, j As Long
    ReDim augmented(1 To size, 1 To size)
    For i = 1 To mDegreeCount
        For j = 1 To mDegreeCount: augmented(j, i) = mMatrix(j, i): Next j
        augmented(size, i) = -mDirectionEquations(i)
        If i < mGaugeStart Then augmented(i, size) = mControlProjection(i) * mReferenceModulus
    Next i
    If mSpatialArcRadius > 0# Then
        Dim row() As Double, square As Double
        square = SpatialArcSquare(field, row, True)
        For i = 1 To mGaugeStart - 1: augmented(i, size) = row(i) * mReferenceModulus: Next i
        augmented(size, size) = mSpatialArcLoadWeight ^ 2 * (mCurrentControlLambda - mSpatialArcBaseLambda) * _
            mReferenceModulus / mSpatialArcRadius
    ElseIf Not mFieldConstraint Is Nothing Then
        mFieldConstraint.CopyGradient field, row
        For i = 1 To mGaugeStart - 1: augmented(i, size) = row(i) * mReferenceModulus: Next i
    End If
    If mArcLoadProjection <> 0# Then augmented(size, size) = mArcLoadProjection * mReferenceModulus
End Sub

' Оценивает чувствительность множителя к невязке при том же принятом
' состоянии. Сопряжённая система даёт строку обратного оператора по lambda.
' Ошибка повторной сборки исключает принятие пробы.
Friend Function TrialLambdaUncertainty(ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByRef uncertainty As Double, Optional ByVal componentwise As Boolean = False, _
        Optional ByVal projectedAllowance As Double = -1#) As Boolean
    Dim started As Double: started = Timer
    On Error GoTo Failed
    TrialLambdaUncertainty = TrialLambdaUncertaintyCore(absoluteTolerance, relativeTolerance, uncertainty, componentwise, _
        projectedAllowance:=projectedAllowance)
    mTestProfileTrialLambdaUncertaintySeconds = mTestProfileTrialLambdaUncertaintySeconds + PerformanceElapsedSeconds(started)
    Exit Function
Failed:
    Dim number As Long, origin As String, reason As String
    number = Err.number: origin = Err.source: reason = Err.description
    mTestProfileTrialLambdaUncertaintySeconds = mTestProfileTrialLambdaUncertaintySeconds + PerformanceElapsedSeconds(started)
    Err.Raise number, origin, reason
End Function

' Сужает абсолютный коридор уже решённой материальной пробы. Вызывать сразу после покомпонентной оценки этой же касательной.
' Если все строки укладываются в меньший коридор, линейная часть оценки уменьшается пропорционально его ширине.
Friend Function TryTightenMaterialTrialBound(ByVal absolute As Double, ByVal estimate As Double, _
        ByVal allowance As Double, ByRef tightened As Double) As Boolean
    RequireCandidate
    If Not mControlActive Or mEnvelopeControl Or mSpatialArcRadius <> 0# Or mArcLoadProjection <> 0# Then Exit Function
    Dim roundoff As Double: roundoff = LAMBDA_BOUND_ROUNDOFF * (1# + Abs(mTrialLambda))
    If absolute <= 0# Or allowance <= roundoff Or estimate <= allowance Then Exit Function
    Dim width As Double: width = 0.8 * absolute * (allowance - roundoff) / (estimate - roundoff)
    If width <= 0# Then Exit Function

    ' Слабые строки, шесть усилий и фазовая строка приведены к МПа. Связи проверяются в масштабе деформаций.
    Dim load(1 To COMPONENT_COUNT) As Double, oldNorm As Double, norm As Double, part As Long
    For part = 1 To COMPONENT_COUNT: load(part) = mBaseLoad(part) + mTrialLambda * mLoadDirection(part): Next part
    oldNorm = mLastNorm: norm = EquilibriumNorm(load, mCandidate): mLastNorm = oldNorm
    If norm > width Or Not GaugesVerified(width) Then Exit Function

    ' В исходной оценке каждый вес умножался как минимум на absolute. При меньшем допустимом остатке масштабирование даёт верхнюю оценку.
    tightened = (estimate - roundoff) * (width / absolute) + roundoff
    TryTightenMaterialTrialBound = (tightened <= allowance)
End Function

' Проверяет отсутствие необратимой работы бетона ASD и пластичности стали в пробном равновесии всех трёх станций.
Friend Function HasReversibleASDStep() As Boolean
    RequireCandidate
    If Not mUseSpatialHistory Then Exit Function
    If Not (TypeOf mResponse Is CCoupledReinforcedResponse And TypeOf mPlusResponse Is CCoupledReinforcedResponse And _
            TypeOf mMinusResponse Is CCoupledReinforcedResponse) Then Exit Function
    Dim station As CCoupledReinforcedResponse
    Set station = mResponse
    If Not station.HasReversibleASDStep(mSection) Then Exit Function
    Set station = mPlusResponse
    If Not station.HasReversibleASDStep(mSection) Then Exit Function
    Set station = mMinusResponse
    HasReversibleASDStep = station.HasReversibleASDStep(mSection)
End Function

' Оценивает нагрузку на принятой касательной стали с запасом её физической деформации.
' Требует сохранённой строки именно этого стержня и станции в текущем пробном равновесии.
Friend Function TrySignedSteelTerminalBound(ByVal absoluteTolerance As Double, _
        ByVal material As CCoupledFieldMaterialControl, ByRef uncertainty As Double, _
        Optional ByVal resolutionThreshold As Double = -1#, Optional ByRef resolutionLower As Double = -1#) As Boolean
    uncertainty = 0#: resolutionLower = -1#
    RequireCandidate
    If material Is Nothing Then Exit Function
    If material.Kind <> cplSteel Or Not mControlActive Or mEnvelopeControl Or _
            mArcLoadProjection <> 0# Or mSpatialArcRadius <> 0# Then Exit Function
    If Not mFieldConstraint Is Nothing Then Exit Function
    Dim constraint As ICoupledFieldConstraint, gradient() As Double, value As Double, i As Long
    Set constraint = material
    constraint.CopyGradient mCandidate, gradient
    For i = 1 To mGaugeStart - 1
        If gradient(i) <> mControlProjection(i) Then Exit Function
    Next i
    value = material.ValueAt(mCandidate)
    If value <= 0# Or value > material.LimitValue Or Abs(ControlResidual(mCandidate)) > absoluteTolerance Then Exit Function
    TrySignedSteelTerminalBound = TrialLambdaUncertaintyCore(absoluteTolerance, 0#, uncertainty, True, _
        signedMaterialWidth:=(material.LimitValue - value) * mReferenceModulus, _
        resolutionThreshold:=resolutionThreshold, resolutionLower:=resolutionLower)
End Function

' Оценивает чувствительность множителя к невязке сопряжённой управляемой системы.
Private Function TrialLambdaUncertaintyCore(ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByRef uncertainty As Double, ByVal componentwise As Boolean, _
        Optional ByVal signedMaterialWidth As Double = -1#, Optional ByVal resolutionThreshold As Double = -1#, _
        Optional ByRef resolutionLower As Double = -1#, Optional ByVal projectedAllowance As Double = -1#) As Boolean
    RequireCandidate
    If Not mControlActive Then Exit Function
    If Not Evaluate(mCandidate, True, True, recordTrial:=Not mUseSpatialHistory, _
            consistentBranch:=mConsistentControl, refinedBranch:=(mEnvelopeControl Or mRefinedControlTangent)) Then
        If mEnvelopeControl Then
            TrialLambdaUncertaintyCore = TryEnvelopeDifferenceUncertainty(absoluteTolerance, relativeTolerance, uncertainty)
            If TrialLambdaUncertaintyCore Then Exit Function
        End If
        mCandidateReady = False
        Exit Function
    End If
    Dim singular As Boolean
    TrialLambdaUncertaintyCore = TryEstimateFromTrialEquations(absoluteTolerance, relativeTolerance, uncertainty, singular, _
        componentwise, signedMaterialWidth, resolutionThreshold, resolutionLower, projectedAllowance)
    If singular And mEnvelopeControl Then
        TrialLambdaUncertaintyCore = TryEnvelopeDifferenceUncertainty(absoluteTolerance, relativeTolerance, uncertainty)
    End If
End Function

' Оценивает ту же погрешность через разности полной системы H, когда локальная касательная или её сопряжённое решение недоступны.
' Невязка и все материальные истории остаются исходными; подготовка ограничена одной полной разностной матрицей и итоговым повтором.
Private Function TryEnvelopeDifferenceUncertainty(ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByRef uncertainty As Double) As Boolean
    If Not PrepareHybridScales() Then Exit Function
    On Error GoTo Failed
    Dim size As Long, i As Long, j As Long: size = mDegreeCount + 1
    ReDim mHybridSeed(1 To size)
    For i = 1 To mDegreeCount: mHybridSeed(i) = mCandidate(i): Next i
    mHybridSeed(size) = mTrialLambda: mHybridOriginRevision = mAcceptedRevision: ActivateHybridContext
    Dim wrapper As CCoupledEnvelopeEquations: Set wrapper = mEnvelope.AtTarget(Me, mEnvelopeTarget)
    Dim equations As ICoupledEquationSystem: Set equations = wrapper
    Dim zero() As Double, matrix() As Double, residual() As Double, unused() As Double, weights() As Double
    ReDim zero(1 To size)
    Dim linearizer As New CCoupledHybridSolver, built As Boolean
    built = linearizer.TryLinearizeByDifferences(equations, zero, HYBRID_DIFFERENCE_STEP, 2 * size + 1, matrix)
    mHybridEvaluations = mHybridEvaluations + linearizer.FunctionCalls: mHybridMatrices = mHybridMatrices + linearizer.JacobianCalls
    If Not built Then GoTo Finished
    mHybridEvaluations = mHybridEvaluations + 1
    If Not equations.TryEvaluate(zero, False, residual, unused) Then GoTo Finished
    Dim norm As Double, tolerance As Double, temp As Double
    tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    For i = 1 To size: norm = GeomMax(norm, Abs(residual(i))): Next i
    If norm > tolerance Then GoTo Finished
    For i = 1 To size
        For j = i + 1 To size
            temp = matrix(j, i): matrix(j, i) = matrix(i, j): matrix(i, j) = temp
        Next j
    Next i
    ReDim weights(1 To size): weights(size) = mHybridScales(size) ' Сопряжённая правая часть восстанавливает физическое приращение lambda из нормированной координаты.
    Dim adjoint As New CCoupledLinearSystem
    If Not adjoint.Solve(matrix, weights, size) Then GoTo Finished
    uncertainty = 0#
    For i = 1 To size: uncertainty = uncertainty + Abs(weights(i)): Next i
    uncertainty = uncertainty * tolerance + 0.000000000002 * (1# + Abs(mTrialLambda))
    mEnvelopeDetails = mEnvelopeDetails & "; погрешность lambda по полной разностной касательной"
    mMeta.diagnosticDetails = DiagnosticSummary() & " | Материальное продолжение" & mEnvelopeDetails
    TryEnvelopeDifferenceUncertainty = True
Finished:
    mHybridActive = False
    Exit Function
Failed:
    Dim number As Long, source As String, reason As String
    number = Err.number: source = Err.source: reason = Err.description
    mHybridActive = False
    If number <> 6 And number <> 11 Then Err.Raise number, source, reason
End Function

' Приводит невязку контролируемой деформации к масштабу силовых уравнений.
Private Function ControlResidual(ByRef field() As Double) As Double
    Dim i As Long, value As Double
    If Not mFieldConstraint Is Nothing Then
        ControlResidual = mFieldConstraint.Residual(field) * mReferenceModulus
        Exit Function
    End If
    If mSpatialArcRadius > 0# Then
        Dim unused() As Double
        value = (SpatialArcSquare(field, unused) - mSpatialArcRadius * mSpatialArcRadius) / (2# * mSpatialArcRadius)
        ControlResidual = value * mReferenceModulus
        Exit Function
    End If
    value = -mTargetControl
    If mArcLoadProjection <> 0# Then value = value + mArcLoadProjection * mCurrentControlLambda
    For i = 1 To mGaugeStart - 1
        value = value + field(i) * mControlProjection(i)
    Next i
    ControlResidual = value * mReferenceModulus
End Function

' Публикует пробное поле и материальную историю после инженерной приёмки шага.
' Повторный вызов требует нового успешного решения.
Friend Sub AcceptStep()
    RequireCandidate
    Dim keepTransition As Boolean
    If mPrincipalIncomingCandidate Then
        If Not mPrincipalTransition Is Nothing Then keepTransition = mPrincipalTransition.matchesOrigin(mAcceptedRevision, mAccepted)
    End If
    Dim completed As CCoupledPrincipalTransition
    If mPrincipalOutgoingCandidate Then
        If Not mPrincipalTransition Is Nothing Then
            If mPrincipalTransition.matchesIncoming(mAcceptedRevision, mAccepted) Then Set completed = mPrincipalTransition
        End If
    End If
    Dim acceptedField() As Double: acceptedField = mCandidate
    PrepareAcceptedEnvelopeSegment
    AcceptMaterialTrials
    mAccepted = acceptedField
    RememberAcceptedHistory acceptedField
    mAcceptedRevision = mAcceptedRevision + 1
    mCandidateReady = False: mCompletionReady = False
    mHasRejectedDirection = False: Erase mRejectedDirection
    mHasTransitionSegment = False: mPrincipalIncomingCandidate = False
    If keepTransition Then
        If Not mPrincipalTransition.matchesIncoming(mAcceptedRevision, mAccepted) Then Set mPrincipalTransition = Nothing
    Else
        Set mPrincipalTransition = Nothing
    End If
    Set mPrincipalDeparture = completed: mDepartureRevision = mAcceptedRevision: mPrincipalOutgoingCandidate = False
End Sub

' Отбрасывает вычисленную пробу после поиска или пользовательской отмены.
Friend Sub DiscardStep()
    mCandidateReady = False
    mPrincipalIncomingCandidate = False
    mPrincipalOutgoingCandidate = False
    If Not mPrincipalTransition Is Nothing Then
        If Not mPrincipalTransition.matchesIncoming(mAcceptedRevision, mAccepted) Then Set mPrincipalTransition = Nothing
    End If
End Sub

' Передаёт независимые копии равновесного пробного поля и шести интегралов напряжений.
Friend Sub copyTrial(ByRef field() As Double, ByRef resultants() As Double)
    RequireCandidate
    field = mCandidate
    resultants = mTrialResultants
End Sub

' Возвращает ранее принятое поле без пробных поправок.
Friend Sub CopyAccepted(ByRef field() As Double)
    field = mAccepted
End Sub

' Возвращает ревизию принятого состояния; пробные вычисления её не изменяют.
' Восстановление истории создаёт новые ревизии, даже если итоговые координаты совпали.
Friend Property Get acceptedRevision() As Long
    acceptedRevision = mAcceptedRevision
End Property

' Возвращает число поправок последней пробы; адаптация следующего численного шага не изменяет критерии её приёмки.
Friend Property Get IterationCount() As Long
    IterationCount = mIterations
End Property

' Возвращает число вызовов функции гибридного резерва последней пробы без подготовительных чтений.
Friend Property Get CorrectionFunctionCalls() As Long
    CorrectionFunctionCalls = mHybridEvaluations
End Property

' Восстанавливает состояние после известных принятых полей. Напряжения
' и история вычисляются по той же последовательности без поиска НДС.
' Вызывающий передаёт поля этой секции с начала той же траектории.
Friend Function ReplayAcceptedFields(ByVal history As Collection, ByVal lastField As Long) As Boolean
    Dim started As Double: started = Timer
    On Error GoTo Failed
    ReplayAcceptedFields = ReplayAcceptedFieldsCore(history, lastField)
    mTestProfileReplayAcceptedFieldsSeconds = mTestProfileReplayAcceptedFieldsSeconds + PerformanceElapsedSeconds(started)
    mTestProfileReplays = mTestProfileReplays + 1
    Exit Function
Failed:
    Dim number As Long, origin As String, reason As String
    number = Err.number: origin = Err.source: reason = Err.description
    mTestProfileReplayAcceptedFieldsSeconds = mTestProfileReplayAcceptedFieldsSeconds + PerformanceElapsedSeconds(started)
    Err.Raise number, origin, reason
End Function

' Восстанавливает материальную историю по принятому префиксу полей с проверкой каждой ступени.
Private Function ReplayAcceptedFieldsCore(ByVal history As Collection, ByVal lastField As Long) As Boolean
    If history Is Nothing Then Err.Raise 5, "CCoupledNewtonSolver", "Для восстановления не сохранена история полей."
    If lastField < 0 Or lastField > history.count Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Точка восстановления вне сохранённой истории полей."
    Dim cacheEligible As Boolean, index As Long, first As Long, order As Long, nextField As Long
    cacheEligible = (lastField >= REPLAY_CHECKPOINT_MINIMUM And mUseSpatialHistory And Not mHybridActive And Not mTestSkipReplayCheckpoint)
    nextField = 1
    If cacheEligible Then
        first = 1
        If mReplayCheckpointLength(2) > mReplayCheckpointLength(1) Then first = 2
        For order = 1 To 2
            index = first
            If order = 2 Then index = 3 - first
            If mReplayCheckpointLength(index) > 0 And mReplayCheckpointLength(index) <= lastField Then
                If TryRestoreASDHistory(mReplayCheckpoint(index), history, mReplayCheckpointLength(index)) Then
                    mReplayCheckpointHits = mReplayCheckpointHits + 1
                    mReplayCheckpointFields = mReplayCheckpointFields + mReplayCheckpointLength(index)
                    nextField = mReplayCheckpointLength(index) + 1
                    Exit For
                End If
            End If
        Next order
    End If
    If nextField = 1 Then ResetHistory
    If nextField > lastField Then ReplayAcceptedFieldsCore = True: Exit Function
    If Not ReplayAcceptedSuffix(history, nextField, lastField) Then Exit Function
    ' Снимок всех станций пригоден для ASD после полного воспроизведения префикса.
    If cacheEligible And Not mEnvelopePathReady Then
        Dim checkpoint As CCoupledASDHistoryCheckpoint
        Set checkpoint = CaptureASDHistory
        If Not checkpoint Is Nothing Then
            Set mReplayCheckpoint(mReplayCheckpointSlot) = checkpoint
            mReplayCheckpointLength(mReplayCheckpointSlot) = lastField
            mReplayCheckpointSlot = 3 - mReplayCheckpointSlot
        End If
    End If
    ReplayAcceptedFieldsCore = True
End Function

' Продолжает воспроизведение для измерения равновесий на последовательных полях.
' Префикс перед продолжением должен побайтно совпасть по всем координатам каждого принятого поля.
Friend Function ExtendObservedHistory(ByVal history As Collection, ByVal lastField As Long) As Boolean
    If Not mCommittedFields Is Nothing And Not mHybridActive Then
        Dim prefix As Long: prefix = mCommittedFields.Count
        If prefix <= lastField And MatchesAcceptedHistory(history, prefix) Then
            DiscardStep
            ExtendObservedHistory = ReplayAcceptedSuffix(history, prefix + 1, lastField)
            Exit Function
        End If
    End If
    ExtendObservedHistory = ReplayAcceptedFields(history, lastField)
End Function

' Восстанавливает хвост от принятого префикса, включая все материальные станции.
Private Function ReplayAcceptedSuffix(ByVal history As Collection, ByVal firstField As Long, ByVal lastField As Long) As Boolean
    If lastField > history.Count Then Err.Raise 5, "CCoupledNewtonSolver", "Конец наблюдаемой истории не сохранён."
    Dim index As Long, point As Long, field() As Double, failedSide As Long
    For index = firstField To lastField
        RequireWallTime
        field = history(index)
        For point = 1 To mPointCount
            If point Mod 32 = 0 Then RequireWallTime
            mSection.PointStrain point, field, mPointStrain
            If EvaluatePointResponses(point, field, ctmStressOnly, True, failedSide) <> sfcNone Then
                ResetHistory
                Exit Function
            End If
        Next point
        RequireWallTime
        PrepareAcceptedEnvelopeSegment
        AcceptMaterialTrials
        mAccepted = field
        RememberAcceptedHistory field
        mAcceptedRevision = mAcceptedRevision + 1
    Next index
    ReplayAcceptedSuffix = True
End Function

' Снимает точную принятую историю пространственного ASD без пробных поправок.
Friend Function CaptureASDHistory() As CCoupledASDHistoryCheckpoint
    If Not mUseSpatialHistory Or mHybridActive Then Exit Function
    If mCommittedFields Is Nothing Or Not HasPrincipalBoundaries Then Exit Function
    If mCommittedFields.Count = 0 Then Exit Function
    Dim stations(-1 To 1) As CCoupledASDStationHistory, response As CCoupledReinforcedResponse, side As Long
    For side = -1 To 1
        Set response = ReinforcedResponseAtStation(side)
        If response Is Nothing Then Exit Function
        Set stations(side) = response.CaptureASDHistory
        If stations(side) Is Nothing Then Exit Function
    Next side
    Dim checkpoint As New CCoupledASDHistoryCheckpoint
    checkpoint.Initialize mSection, mCommittedFields, stations(-1), stations(0), stations(1)
    Set CaptureASDHistory = checkpoint
End Function

' Восстанавливает все три станции только после проверки полного префикса и параметров.
' При несовместимости вызывающий может повторить материальное интегрирование.
Friend Function TryRestoreASDHistory(ByVal checkpoint As CCoupledASDHistoryCheckpoint, _
        ByVal history As Collection, ByVal lastField As Long) As Boolean
    If checkpoint Is Nothing Or Not mUseSpatialHistory Or mHybridActive Then Exit Function
    If Not checkpoint.MatchesPrefix(mSection, history, lastField) Then Exit Function
    Dim stations(-1 To 1) As CCoupledReinforcedResponse, side As Long
    For side = -1 To 1
        Set stations(side) = ReinforcedResponseAtStation(side)
        If stations(side) Is Nothing Then Exit Function
        If Not stations(side).CanLoadASDHistory(checkpoint.Station(side)) Then Exit Function
    Next side
    ResetHistory
    For side = -1 To 1
        stations(side).LoadASDHistory checkpoint.Station(side)
    Next side
    Dim index As Long
    For index = 1 To lastField
        mCommittedFields.Add history(index)
    Next index
    mAccepted = history(lastField): mAcceptedRevision = mAcceptedRevision + lastField
    mEnvelopePathReady = False: mEnvelopePathCount = lastField ' Координата огибающей используется только CDP.
    TryRestoreASDHistory = True
End Function

' Продвигает материальные буферы после успешной пробы всех точек.
' Цикл проб гарантирует заполнение каждой истории до смены буфера.
Private Sub AcceptMaterialTrials()
    mResponse.AcceptTrial
    If mUseSpatialHistory Then
        mPlusResponse.AcceptTrial
        mMinusResponse.AcceptTrial
    End If
End Sub

' Возвращает независимый статус последнего шага.
Friend Property Get ResultMeta() As CResultMeta
    Set ResultMeta = mMeta.clone
End Property

' Считает отклик всех точек от фиксированной принятой истории.
' При демпфировании собирает только невязку и интегралы. Читающая проба
' касательной сохраняет материальные буферы ранее подтверждённого поля.
' Силовая читающая проекция пропускает только нулевые веса; запись и публикация всегда используют полный набор.
Private Function Evaluate(ByRef field() As Double, ByVal withMatrix As Boolean, _
        Optional ByVal useGradientTangent As Boolean = False, Optional ByVal recordTrial As Boolean = True, _
        Optional ByVal consistentBranch As Boolean = False, Optional ByVal refinedBranch As Boolean = False, _
        Optional ByVal forceEquationsOnly As Boolean = False, Optional ByVal centeredProbe As Boolean = False) As Boolean
    Dim started As Double: started = Timer
    On Error GoTo Failed
    mCompletionReady = False
    Evaluate = EvaluateCore(field, withMatrix, useGradientTangent, recordTrial, consistentBranch, refinedBranch, forceEquationsOnly, centeredProbe)
    If withMatrix Then
        mTestProfileMatrixSeconds = mTestProfileMatrixSeconds + PerformanceElapsedSeconds(started)
        mTestProfileMatrices = mTestProfileMatrices + 1
    Else
        mTestProfileResidualSeconds = mTestProfileResidualSeconds + PerformanceElapsedSeconds(started)
        mTestProfileResiduals = mTestProfileResiduals + 1
    End If
    Exit Function
Failed:
    Dim number As Long, origin As String, reason As String
    number = Err.number: origin = Err.source: reason = Err.description
    If withMatrix Then
        mTestProfileMatrixSeconds = mTestProfileMatrixSeconds + PerformanceElapsedSeconds(started)
        mTestProfileMatrices = mTestProfileMatrices + 1
    Else
        mTestProfileResidualSeconds = mTestProfileResidualSeconds + PerformanceElapsedSeconds(started)
        mTestProfileResiduals = mTestProfileResiduals + 1
    End If
    Err.Raise number, origin, reason
End Function

' При смене фазового условия силовая сборка может совпадать. Для касательной учитывается способ дифференцирования на каждой станции.
Private Function TryForceEquations(ByRef field() As Double, ByVal withMatrix As Boolean, ByVal spectralMask As Long) As Boolean
    If mForceRevision <> mAcceptedRevision Then
        mForceRevision = mAcceptedRevision: mForceCount = 0: mForceNext = 0
        mForceResidualCount = 0: mForceResidualNext = 0
    End If
    If withMatrix Then mTestForceReads = mTestForceReads + 1
    Dim slot As Long
    For slot = 1 To mForceCount
        If RestoreForceEquations(mForceCache(slot), field, withMatrix, spectralMask) Then
            If withMatrix Then mTestForceHits = mTestForceHits + 1
            TryForceEquations = True
            Exit Function
        End If
    Next slot
    If withMatrix Then Exit Function
    For slot = 1 To mForceResidualCount
        If RestoreForceEquations(mForceResidualCache(slot), field, False, spectralMask) Then TryForceEquations = True: Exit Function
    Next slot
End Function

' Сверяет координаты без округления и возвращает только запрошенную часть силовой сборки.
Private Function RestoreForceEquations(ByRef saved As TForceTangent, ByRef field() As Double, _
        ByVal withMatrix As Boolean, ByVal spectralMask As Long) As Boolean
    If withMatrix And saved.SpectralMask <> spectralMask Then Exit Function
    Dim degree As Long
    For degree = 1 To mDegreeCount
        If saved.Field(degree) <> field(degree) Or saved.External(degree) <> mExternal(degree) Then Exit Function
    Next degree
    mResidual = saved.Residual: mTrialResultants = saved.Resultants
    If withMatrix Then mMatrix = saved.Matrix
    mMaterialPoint = 0: mFailureCode = sfcNone
    RestoreForceEquations = True
End Function

' Сохраняет читающую сборку до преобразования касательной и нормирования столбцов.
Private Sub SaveForceEquations(ByRef field() As Double, ByVal withMatrix As Boolean, ByVal spectralMask As Long)
    If withMatrix Then
        mForceNext = 1 + (mForceNext Mod UBound(mForceCache))
        StoreForceEquations mForceCache(mForceNext), field, True, spectralMask
        If mForceCount < mForceNext Then mForceCount = mForceNext
    Else
        mForceResidualNext = 1 + (mForceResidualNext Mod UBound(mForceResidualCache))
        StoreForceEquations mForceResidualCache(mForceResidualNext), field, False, spectralMask
        If mForceResidualCount < mForceResidualNext Then mForceResidualCount = mForceResidualNext
    End If
End Sub

' Копирует входы и силовой отклик. Материальная история остаётся в решателе и никогда не восстанавливается из кэша сил.
Private Sub StoreForceEquations(ByRef saved As TForceTangent, ByRef field() As Double, _
        ByVal withMatrix As Boolean, ByVal spectralMask As Long)
    saved.Field = field: saved.External = mExternal
    saved.Residual = mResidual: saved.Resultants = mTrialResultants
    If withMatrix Then saved.Matrix = mMatrix: saved.SpectralMask = spectralMask
End Sub

' Собирает невязку, шесть усилий и запрошенную касательную при неизменной принятой истории.
Private Function EvaluateCore(ByRef field() As Double, ByVal withMatrix As Boolean, _
        Optional ByVal useGradientTangent As Boolean = False, Optional ByVal recordTrial As Boolean = True, _
        Optional ByVal consistentBranch As Boolean = False, Optional ByVal refinedBranch As Boolean = False, _
        Optional ByVal forceEquationsOnly As Boolean = False, Optional ByVal centeredProbe As Boolean = False) As Boolean
    If forceEquationsOnly And recordTrial Then Err.Raise 5, "CCoupledNewtonSolver", "Силовая читающая проекция не может записывать неполную материальную историю."
    RequireWallTime
    mEvaluations = mEvaluations + 1
    Dim readForceCache As Boolean, spectralMask As Long
    readForceCache = mCacheMaterialTrial And mUseSpatialHistory And forceEquationsOnly And Not recordTrial And _
                     Not centeredProbe And Not useGradientTangent And Not mJointGradientBlend And _
                     (Not withMatrix Or (consistentBranch And refinedBranch))
    If readForceCache Then
        If withMatrix Then spectralMask = JointSpectralTangentMask
        If TryForceEquations(field, withMatrix, spectralMask) Then EvaluateCore = True: Exit Function
    End If
    mSection.StartEquations field, mExternal, mResidual, mMatrix, withMatrix
    Dim flatAssembly As Boolean
    flatAssembly = withMatrix And mUseSpatialHistory
    If flatAssembly Then mSection.BeginSpatialFlatAssembly
    Dim point As Long, useAxialGradient As Boolean, tangentMode As ECoupledTangentMode, responseMode As ECoupledTangentMode
    Dim pointX As Double, pointY As Double, pointArea As Double
    If Not mUseSpatialHistory Then useAxialGradient = mSection.HasAxialGradient(field)
    tangentMode = ctmFull
    If withMatrix And consistentBranch Then tangentMode = ctmFullBranchConsistent
    If withMatrix And refinedBranch Then tangentMode = ctmRefinedBranchConsistent
    If withMatrix And centeredProbe Then tangentMode = ctmCenteredProbe
    If Not withMatrix Then
        If useAxialGradient Then tangentMode = ctmAxialGradient Else tangentMode = ctmStressOnly
    End If
    useGradientTangent = useGradientTangent And withMatrix And useAxialGradient
    If useGradientTangent Then mGradientBuilds = mGradientBuilds + 1
    Dim differenceScale As Double, plusOk As Boolean, minusOk As Boolean, failedSide As Long
    ReDim mTrialResultants(1 To COMPONENT_COUNT)
    Dim preparedKinematics As Boolean
    If mUseSpatialHistory Then preparedKinematics = mSection.PreparePointKinematics(field, forceEquationsOnly)
    For point = 1 To mPointCount
        If point Mod 32 = 0 Then RequireWallTime ' Нулевой вес пропускает отклик, но не проверку срока.
        mMaterialPoint = point
        mSection.point point, pointX, pointY, pointArea
        If forceEquationsOnly And pointArea = 0# Then GoTo NextEquationPoint ' Только читающие уравнения ASD: граничный отклик не имеет силового веса.
        If preparedKinematics Then
            mSection.PreparedPointStrain point, mPointStrain
        Else
            mSection.PointStrain point, field, mPointStrain
        End If
        responseMode = tangentMode
        If pointArea = 0# Then responseMode = ctmStressOnly ' Граничная история проверяет материал без вклада в силовые уравнения.
        If useGradientTangent And pointArea <> 0# Then TakeGradientProbes point, field, differenceScale, plusOk, minusOk
        mFailureCode = EvaluatePointResponses(point, field, responseMode, recordTrial, failedSide, _
            preparedKinematics:=preparedKinematics)
        If mFailureCode <> sfcNone Then
            mMaterialFailures = mMaterialFailures + 1: mLastFailedPoint = point: mLastFailedSide = failedSide
            Exit Function
        End If
        If pointArea <> 0# Then
        If mUseSpatialHistory Then
            BuildSpatialGradient withMatrix
            If mJointGradientBlend Then ScaleJointGradient withMatrix
            mSection.AddSpatialPointEquilibrium point, mStress, mTangent, mSpatialGradient, mGradientTangent, _
                mSlopeTangent, mResidual, mMatrix, withMatrix, mTrialResultants, flatAssembly
        Else
            mSection.AddPointEquilibrium point, field, mStress, mTangent, mResidual, mMatrix, withMatrix, mTrialResultants, useAxialGradient
        End If
        If differenceScale > 0# Then
            If Not plusOk And Not minusOk Then
                mFailureCode = sfcNumericalFailure
                mMaterialFailures = mMaterialFailures + 1: mLastFailedPoint = point
                Exit Function
            End If
            If TryLocalGradientDerivative(point, field, plusOk, minusOk) Then
                mLocalGradientBuilds = mLocalGradientBuilds + 1
                mSection.AddPointGradientTangent point, mGradientTangent, mMatrix
            Else
                AddGradientDerivative point, differenceScale, plusOk, minusOk
            End If
        End If
        End If
NextEquationPoint:
    Next point
    If flatAssembly Then mSection.FinishSpatialFlatAssembly mMatrix
    RequireWallTime
    mMaterialPoint = 0
    If readForceCache Then SaveForceEquations field, withMatrix, spectralMask
    EvaluateCore = True
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сверяет сборки при нулевой внешней нагрузке вне живого контекста; принятые поле и ревизия не должны измениться.
Friend Function TestCompareForceEquationProjection(ByRef field() As Double, ByVal withMatrix As Boolean, ByRef maximumError As Double) As Boolean
    If mHybridActive Then Err.Raise 5, "TestCompareForceEquationProjection", "Проверка сборок не изменяет внешний вектор действующего контекста."
    ReDim mExternal(1 To mDegreeCount)
    Dim revision As Long, accepted() As Double, residual() As Double, resultants() As Double, matrix() As Double, i As Long, j As Long
    revision = mAcceptedRevision: accepted = mAccepted: maximumError = 0#
    If Not Evaluate(field, withMatrix, recordTrial:=False) Then Exit Function
    residual = mResidual: resultants = mTrialResultants
    If withMatrix Then matrix = mMatrix
    If Not Evaluate(field, withMatrix, recordTrial:=False, forceEquationsOnly:=True) Then Exit Function
    For i = 1 To UBound(residual): maximumError = GeomMax(maximumError, Abs(residual(i) - mResidual(i))): Next i
    For i = 1 To COMPONENT_COUNT: maximumError = GeomMax(maximumError, Abs(resultants(i) - mTrialResultants(i))): Next i
    If withMatrix Then
        For i = 1 To UBound(matrix, 1)
            For j = 1 To UBound(matrix, 2): maximumError = GeomMax(maximumError, Abs(matrix(i, j) - mMatrix(i, j))): Next j
        Next i
    End If
    If revision <> mAcceptedRevision Then Exit Function
    For i = 1 To UBound(accepted)
        If accepted(i) <> mAccepted(i) Then Exit Function
    Next i
    TestCompareForceEquationProjection = (maximumError = 0#)
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Просроченная читающая сборка должна завершиться до подготовки уравнений.
Friend Sub TestExpiredForceAssembly()
    Dim field() As Double, evaluations As Long, revision As Long, completed As Boolean
    If Not WallTimeExpired Then Err.Raise 5, "TestExpiredForceAssembly", "Для проверки нужен истёкший расчётный срок."
    field = mAccepted: evaluations = mEvaluations: revision = mAcceptedRevision
    Dim number As Long, origin As String
    On Error Resume Next
    completed = Evaluate(field, True, recordTrial:=False, forceEquationsOnly:=True)
    number = Err.Number: origin = Err.Source
    On Error GoTo 0
    If completed Or number <> vbObjectError + 1874 Or origin <> "CCoupledWallBudget" Or _
            mEvaluations <> evaluations Or mAcceptedRevision <> revision Then _
        Err.Raise 5, "TestExpiredForceAssembly", "Просроченная силовая проба начала сборку или изменила историю."
End Sub

' Получает отклики продольных точек и, при полной сборке, центральный отклик.
' Каждая история читает свой принятый буфер. Стороны вычисляются и при g=0,
' поскольку ранее различавшиеся истории могут давать разные напряжения.
Private Function EvaluatePointResponses(ByVal point As Long, ByRef field() As Double, _
        ByVal tangentMode As ECoupledTangentMode, ByVal recordTrial As Boolean, _
        ByRef failedSide As Long, Optional ByVal endStationsOnly As Boolean = False, _
        Optional ByVal preparedKinematics As Boolean = False) As ESolverFailureCode
    If Not endStationsOnly Then
        failedSide = 0
        EvaluatePointResponses = mResponse.EvaluatePoint(point, mPointStrain, mStress, mTangent, tangentMode, recordTrial)
    End If
    If EvaluatePointResponses <> sfcNone Or Not mUseSpatialHistory Then Exit Function

    Dim gradient(1 To COMPONENT_COUNT) As Double, i As Long, offset As Double
    If preparedKinematics Then
        mSection.PreparedAxialGradient point, gradient
    Else
        mSection.AxialGradientAtPoint point, field, gradient
    End If
    For i = 1 To COMPONENT_COUNT
        offset = SPATIAL_HALF_STEP * gradient(i) ' Приращение деформации от центра до продольной точки.
        mPlusStrain(i) = mPointStrain(i) + offset
        mMinusStrain(i) = mPointStrain(i) - offset
    Next i
    failedSide = 1
    EvaluatePointResponses = mPlusResponse.EvaluatePoint(point, mPlusStrain, mPlusStress, mPlusTangent, tangentMode, recordTrial)
    If EvaluatePointResponses <> sfcNone Then Exit Function
    failedSide = -1
    EvaluatePointResponses = mMinusResponse.EvaluatePoint(point, mMinusStrain, mMinusStress, mMinusTangent, tangentMode, recordTrial)
End Function

' Собирает секущую по z/L в МПа и её производные. Производная по
' центральной деформации берётся из разности материальных касательных,
' производная по уклону g — из их среднего.
Private Sub BuildSpatialGradient(ByVal withMatrix As Boolean)
    Dim i As Long, j As Long
    For i = 1 To COMPONENT_COUNT
        mSpatialGradient(i) = (mPlusStress(i) - mMinusStress(i)) / (2# * SPATIAL_HALF_STEP)
    Next i
    If Not withMatrix Then Exit Sub
    For j = 1 To COMPONENT_COUNT
        For i = 1 To COMPONENT_COUNT
            mGradientTangent(i, j) = (mPlusTangent(i, j) - mMinusTangent(i, j)) / (2# * SPATIAL_HALF_STEP)
            mSlopeTangent(i, j) = 0.5 * (mPlusTangent(i, j) + mMinusTangent(i, j))
        Next i
    Next j
End Sub

' При резком изменении касательной бетона на деформационном шаге уточняет
' производную фактического Dg по деформации. В g входят zz, xz и yz.
' Каждая проба читает ту же принятую историю и сохраняет базовый отклик.
Private Function TryLocalGradientDerivative(ByVal point As Long, ByRef field() As Double, _
        ByVal plusOk As Boolean, ByVal minusOk As Boolean) As Boolean
    If Not mControlActive Or point > mSection.ConcretePointCount Then Exit Function
    If Not plusOk Or Not minusOk Then Exit Function
    If Not HasLargeGradientTangentChange() Then Exit Function

    Dim gradient(1 To COMPONENT_COUNT) As Double, strain(1 To COMPONENT_COUNT) As Double
    Dim plusTangent(1 To COMPONENT_COUNT, 1 To COMPONENT_COUNT) As Double
    Dim minusTangent(1 To COMPONENT_COUNT, 1 To COMPONENT_COUNT) As Double
    Dim stress(1 To COMPONENT_COUNT) As Double, perturbation As Double
    Dim row As Long, column As Long
    mSection.AxialGradientAtPoint point, field, gradient
    For column = 1 To COMPONENT_COUNT: strain(column) = mPointStrain(column): Next column
    For column = 1 To COMPONENT_COUNT
        perturbation = LOCAL_GRADIENT_DIFFERENCE_STEP * (1# + Abs(strain(column)))
        strain(column) = mPointStrain(column) + perturbation
        If mResponse.EvaluatePoint(point, strain, stress, plusTangent, ctmAxialGradient, recordTrial:=False) <> sfcNone Then Exit Function
        strain(column) = mPointStrain(column) - perturbation
        If mResponse.EvaluatePoint(point, strain, stress, minusTangent, ctmAxialGradient, recordTrial:=False) <> sfcNone Then Exit Function
        strain(column) = mPointStrain(column)
        For row = 1 To COMPONENT_COUNT
            mGradientTangent(row, column) = ((plusTangent(row, 3) - minusTangent(row, 3)) * gradient(3) + _
                (plusTangent(row, 5) - minusTangent(row, 5)) * gradient(5) + _
                (plusTangent(row, 6) - minusTangent(row, 6)) * gradient(6)) / (2# * perturbation)
        Next row
    Next column
    TryLocalGradientDerivative = True
End Function

' Сравнивает успешные касательные широкой пробы вдоль Bp·d. Порог
' применяется при сборке поправки Ньютона.
Private Function HasLargeGradientTangentChange() As Boolean
    Dim row As Long, column As Long, threshold As Double
    threshold = GRADIENT_TANGENT_CHANGE_RATIO * mReferenceModulus
    For column = 1 To COMPONENT_COUNT
        For row = 1 To COMPONENT_COUNT
            If Abs(mPlusTangent(row, column) - mMinusTangent(row, column)) > threshold Then
                HasLargeGradientTangentChange = True
                Exit Function
            End If
        Next row
    Next column
End Function

' При неизменной принятой истории берёт две пробные касательные вдоль Bp·d.
' Возмущения сохраняют отклик и готовые столбцы базовой деформации.
Private Sub TakeGradientProbes(ByVal point As Long, ByRef field() As Double, _
        ByRef differenceScale As Double, ByRef plusOk As Boolean, ByRef minusOk As Boolean)
    Dim gradient(1 To COMPONENT_COUNT) As Double, perturbed(1 To COMPONENT_COUNT) As Double
    Dim perturbedStress(1 To COMPONENT_COUNT) As Double, magnitude As Double, i As Long
    mSection.AxialGradientAtPoint point, field, gradient
    For i = 1 To COMPONENT_COUNT
        If Abs(gradient(i)) > magnitude Then magnitude = Abs(gradient(i))
    Next i
    differenceScale = magnitude / GRADIENT_DIFFERENCE_STEP
    If differenceScale = 0# Then Exit Sub
    For i = 1 To COMPONENT_COUNT
        perturbed(i) = mPointStrain(i) + (gradient(i) / magnitude) * GRADIENT_DIFFERENCE_STEP
    Next i
    plusOk = mResponse.EvaluatePoint(point, perturbed, perturbedStress, mPlusTangent, recordTrial:=False) = sfcNone
    For i = 1 To COMPONENT_COUNT
        perturbed(i) = mPointStrain(i) - (gradient(i) / magnitude) * GRADIENT_DIFFERENCE_STEP
    Next i
    minusOk = mResponse.EvaluatePoint(point, perturbed, perturbedStress, mMinusTangent, recordTrial:=False) = sfcNone
End Sub

' На гладком материальном участке смешанные производные напряжений
' перестановочны. Поэтому производную D·(Bp·d) по деформации можно
' вычислить направленной производной D вдоль Bp·d.
Private Sub AddGradientDerivative(ByVal point As Long, ByVal differenceScale As Double, _
        ByVal plusOk As Boolean, ByVal minusOk As Boolean)
    Dim i As Long, j As Long, changed As Boolean
    For j = 1 To COMPONENT_COUNT
        For i = 1 To COMPONENT_COUNT
            If plusOk And minusOk Then
                mGradientTangent(i, j) = 0.5 * differenceScale * (mPlusTangent(i, j) - mMinusTangent(i, j))
            ElseIf plusOk Then
                mGradientTangent(i, j) = differenceScale * (mPlusTangent(i, j) - mTangent(i, j))
            Else
                mGradientTangent(i, j) = differenceScale * (mTangent(i, j) - mMinusTangent(i, j))
            End If
            If mGradientTangent(i, j) <> 0# Then changed = True
        Next i
    Next j
    If changed Then mSection.AddPointGradientTangent point, mGradientTangent, mMatrix
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Копирует невязку и линеаризацию для независимой проверки разностями.
' Проба использует принятую историю, которую этот вызов не публикует.
Friend Function TestEquilibriumLinearization(ByRef field() As Double, ByVal withMatrix As Boolean, _
        ByVal useGradientTangent As Boolean, ByRef residual() As Double, ByRef tangent() As Double) As Boolean
    Dim savedExternal() As Double, savedResultants() As Double
    If mCandidateReady Then
        savedExternal = mExternal: savedResultants = mTrialResultants
    End If
    ReDim mExternal(1 To mDegreeCount)
    If Evaluate(field, withMatrix, useGradientTangent, recordTrial:=False) Then
        residual = mResidual
        If withMatrix Then tangent = mMatrix
        TestEquilibriumLinearization = True
    End If
    If mCandidateReady Then
        mExternal = savedExternal: mTrialResultants = savedResultants
    End If
End Function

' Уточняет сторону предела на пробной истории. Если знак не разделён,
' сохраняет только то силовое поле, которое проверила та же система уравнений.
Friend Function VerifyDirectSteelTrial(ByRef load() As Double, ByVal reinforcement As CCoupledReinforcedResponse, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maxIterations As Long, _
        ByRef details As String, ByRef unresolved As ECoupledSteelUncertainty) As Boolean
    Const CHECK_TOLERANCE As Double = 0.00001 ' МПа или относительный масштаб повторной проверки равновесия.
    RequireCandidate
    unresolved = csuNone: details = vbNullString
    If mControlActive Then Err.Raise 5, , "Проверка стали требует силовой пробы."
    If Not reinforcement.HasSteel Then VerifyDirectSteelTrial = True: Exit Function

    Dim original() As Double, correction() As Double, point As Long
    Dim position As Double, limit As Double, halfStep As Double
    If mUseSpatialHistory Then halfStep = SPATIAL_HALF_STEP
    original = mCandidate
    If Not ReadDirectScreen(original, correction) Then
        unresolved = reinforcement.PresentSteelCriteria
        details = "Равновесие сохранено. Чувствительность предела стали не подтверждена."
        VerifyDirectSteelTrial = True
        Exit Function
    End If
    If Not reinforcement.SteelBoundaryWithinCorrection(mSection, original, correction, point, unresolved, halfStep, position, limit) Then
        VerifyDirectSteelTrial = True
        Exit Function
    End If

    ' Уточнение начинается из принятого поля. Остаток и знак меняются с кривизной ветви.
    Dim seed As Variant, strictAbsolute As Double, strictRelative As Double
    seed = original
    strictAbsolute = GeomMin(absoluteTolerance, CHECK_TOLERANCE)
    strictRelative = GeomMin(relativeTolerance, CHECK_TOLERANCE)
    If Not TryStep(load(1), load(2), load(3), load(4), load(5), load(6), strictAbsolute, strictRelative, maxIterations, seed) Then
        If mMeta.InternalStatus <> rsNumericalFailure Then Exit Function
        details = "Уточнение стороны предела: " & mMeta.resultComment
        VerifyDirectSteelTrial = RestoreDirectForceField(original, load, absoluteTolerance, relativeTolerance)
        Exit Function
    End If
    If Not WithinDirectCorrection(original, correction, mCandidate) Then
        details = "Уточнение стороны предела вышло из окрестности силовой пробы."
        VerifyDirectSteelTrial = RestoreDirectForceField(original, load, absoluteTolerance, relativeTolerance)
        Exit Function
    End If

    Dim polished() As Double, refinedCorrection() As Double, refinedUncertainty As ECoupledSteelUncertainty
    polished = mCandidate
    If ReadDirectCorrection(polished, refinedCorrection) Then
        If Not reinforcement.SteelBoundaryWithinCorrection(mSection, polished, refinedCorrection, point, refinedUncertainty, halfStep, position, limit) Then
            unresolved = csuNone
            details = "Сторона предела стали подтверждена уточнённым силовым равновесием."
            VerifyDirectSteelTrial = True
            Exit Function
        End If
        unresolved = refinedUncertainty
    Else
        unresolved = reinforcement.PresentSteelCriteria
        details = "Силовое равновесие уточнено. Чувствительность предела стали не подтверждена."
        VerifyDirectSteelTrial = True
        Exit Function
    End If

    ' Предельное поле даёт диагностическую невязку, даже при равенстве в пределах арифметики.
    ' Напряжения для публикации всегда остаются на подтверждённом силовом поле.
    Dim boundary() As Double: boundary = polished
    If point > 0 Then
        If reinforcement.ProjectSteelBoundary(mSection, point, boundary, position, limit) Then
            If WithinDirectCorrection(original, correction, boundary) Then
                If CheckDirectBoundaryField(boundary, load, strictAbsolute, strictRelative) Then _
                    details = "Невязка поля на границе стали, МПа: " & CStr(mLastNorm) & "."
                VerifyDirectSteelTrial = RestoreDirectForceField(polished, load, strictAbsolute, strictRelative)
                Exit Function
            End If
        End If
    End If
    VerifyDirectSteelTrial = True
End Function

' Пересчитывает фиксированное силовое поле из прежнего принятого буфера.
' Проба удовлетворяет всем усилиям, слабым условиям и связям однозначности.
Private Function RestoreDirectForceField(ByRef field() As Double, ByRef load() As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double) As Boolean
    mCandidateReady = False
    If Evaluate(field, False) Then
        Dim tolerance As Double: tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
        If EquilibriumNorm(load, field) <= tolerance And GaugesVerified(tolerance) Then
            mCandidate = field
            PublishCandidate 0#
            RestoreDirectForceField = True
            Exit Function
        End If
        RecordFailure sfcNumericalFailure, "Повторная проверка не подтвердила равновесие сохранённого силового поля."
    Else
        RecordFailure mFailureCode, "Не восстановлен материальный отклик сохранённого силового поля."
    End If
End Function

' Оценивает чувствительность по матрице принятого поля. После принятой
' поправки нужна новая касательная, поскольку наклон диаграммы мог измениться.
Private Function ReadDirectScreen(ByRef field() As Double, ByRef correction() As Double) As Boolean
    If mDirectProofMatrix Then
        correction = mResidual
        Dim i As Long
        For i = 1 To mDegreeCount: correction(i) = -correction(i): Next i
        ReadDirectScreen = mSystem.Solve(mMatrix, correction, mDegreeCount)
        If ReadDirectScreen Then Exit Function
    End If
    ReadDirectScreen = ReadDirectCorrection(field, correction)
End Function

' Оценивает поправку на пробном поле без замены принятой истории, пробных
' напряжений и исходного результата силового шага.
Private Function ReadDirectCorrection(ByRef field() As Double, ByRef correction() As Double) As Boolean
    Dim savedResidual() As Double, savedForces() As Double, savedNorm As Double
    Dim savedFailure As ESolverFailureCode, savedPoint As Long, savedLastPoint As Long, savedSide As Long
    Dim savedEvaluations As Long, savedGradient As Long, savedLocalGradient As Long, savedFailures As Long
    savedResidual = mResidual: savedForces = mTrialResultants: savedNorm = mLastNorm
    savedFailure = mFailureCode: savedPoint = mMaterialPoint: savedLastPoint = mLastFailedPoint: savedSide = mLastFailedSide
    savedEvaluations = mEvaluations: savedGradient = mGradientBuilds: savedLocalGradient = mLocalGradientBuilds
    savedFailures = mMaterialFailures
    Dim useGradient As Boolean: useGradient = mSection.HasAxialGradient(field)
    If Evaluate(field, True, useGradient, recordTrial:=False) Then
        ReadDirectCorrection = SolveCorrection(field, correction)
    End If
    mResidual = savedResidual: mTrialResultants = savedForces: mLastNorm = savedNorm
    mFailureCode = savedFailure: mMaterialPoint = savedPoint: mLastFailedPoint = savedLastPoint: mLastFailedSide = savedSide
    mEvaluations = savedEvaluations: mGradientBuilds = savedGradient: mLocalGradientBuilds = savedLocalGradient
    mMaterialFailures = savedFailures
    If Not ReadDirectCorrection Then ReDim correction(1 To mDegreeCount)
End Function

' Ограничивает уточнение окрестностью исходной поправки Ньютона.
' Множитель два резервирует следующее приращение в сжимающейся итерации.
Private Function WithinDirectCorrection(ByRef reference() As Double, ByRef correction() As Double, ByRef trial() As Double) As Boolean
    Const ROUNDING_STEP As Double = 2.22044604925031E-16
    Dim i As Long, change As Double, radius As Double, fieldMagnitude As Double
    For i = 1 To mGaugeStart - 1
        change = GeomMax(change, Abs(trial(i) - reference(i)))
        radius = GeomMax(radius, Abs(correction(i)))
        fieldMagnitude = GeomMax(fieldMagnitude, Abs(reference(i)))
    Next i
    WithinDirectCorrection = (change <= 2# * radius + 8# * ROUNDING_STEP * fieldMagnitude)
End Function

' Проверяет неподвижное поле на пределах арифметической точности
' интегралов и более строгом допуске силовой задачи.
Private Function CheckDirectBoundaryField(ByRef field() As Double, ByRef load() As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double) As Boolean
    Const ROUNDING_STEP As Double = 2.22044604925031E-16
    Dim forceMagnitude As Double: forceMagnitude = 1# + StressScale(mExternal)
    Dim tolerance As Double: tolerance = GeomMin(EquilibriumTolerance(absoluteTolerance, relativeTolerance), _
        (mPointCount + mDegreeCount) * ROUNDING_STEP * forceMagnitude)
    If Not Evaluate(field, False) Then Exit Function
    If EquilibriumNorm(load, field) > tolerance Then Exit Function
    CheckDirectBoundaryField = GaugesVerified(tolerance)
End Function

' Возвращает максимум по всем силовым уравнениям и интегралам в масштабе МПа.
' Связи однозначности заданы в масштабе деформации и проверяются отдельно.
Private Function EquilibriumNorm(ByRef load() As Double, ByRef field() As Double, Optional ByVal includeControl As Boolean = True) As Double
    Dim i As Long, value As Double
    mLastNorm = 0#
    For i = 1 To mGaugeStart - 1
        value = Abs(mResidual(i))
        If value > mLastNorm Then mLastNorm = value
    Next i
    Dim resultantNorm As Double: resultantNorm = mSection.ResultantResidualNorm(mTrialResultants, load)
    If resultantNorm > mLastNorm Then mLastNorm = resultantNorm
    If mControlActive And includeControl Then
        value = Abs(ControlResidual(field))
        If value > mLastNorm Then mLastNorm = value
    End If
    EquilibriumNorm = mLastNorm
End Function

' Проверяет кинематические ограничения через эквивалентный допуск по деформации.
Private Function GaugesVerified(ByVal tolerance As Double) As Boolean
    Dim i As Long
    For i = mGaugeStart To mDegreeCount
        If Abs(mResidual(i)) > tolerance / mReferenceModulus Then Exit Function
    Next i
    GaugesVerified = True
End Function

' Нормирует относительный допуск на максимальную приведённую нагрузку в МПа.
Private Function StressScale(ByRef values() As Double) As Double
    Dim i As Long, value As Double
    For i = 1 To mGaugeStart - 1
        value = Abs(values(i))
        If value > StressScale Then StressScale = value
    Next i
End Function

' Вычисляет допуск в МПа по внешним уравнениям текущей пробы. При управлении
' деформацией они меняются вместе с множителем нагрузки.
Private Function EquilibriumTolerance(ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double) As Double
    EquilibriumTolerance = absoluteTolerance + relativeTolerance * StressScale(mExternal)
End Function

' Проверяет, что кандидат относится к последней успешной пробе.
Private Sub RequireCandidate()
    If Not mCandidateReady Then Err.Raise 5, "CCoupledNewtonSolver", "Нет подтверждённого равновесия пробного шага."
End Sub

' Формирует общий статус численного отказа, сохраняя диагностический контекст.
Private Sub RecordFailure(ByVal Code As ESolverFailureCode, ByVal reason As String)
    mMeta.SetSolverFailure Code, rkDirectState, reason, (mEvaluations > 0)
    mMeta.diagnosticDetails = DiagnosticSummary()
    If Len(mSameControlInitialFailure) > 0 Then _
        mMeta.diagnosticDetails = mMeta.diagnosticDetails & " | До восстанавливающей пробы: " & mSameControlInitialFailure
End Sub

' Возвращает параметры последней итерации, необходимые для проверки отказа.
Private Function DiagnosticSummary() As String
    DiagnosticSummary = "Итерации: " & CStr(mIterations) & "; пробы: " & CStr(mEvaluations) & _
        "; невязка, МПа: " & CStr(mLastNorm) & "; мин. ведущий элемент: " & CStr(mMinimumPivot)
    If mMaterialPoint > 0 Then DiagnosticSummary = DiagnosticSummary & "; материальная точка: " & CStr(mMaterialPoint)
    If mMaterialFailures > 0 Then DiagnosticSummary = DiagnosticSummary & "; отказов материала: " & CStr(mMaterialFailures) & _
        "; последняя точка отказа: " & CStr(mLastFailedPoint)
    If mLastFailedSide <> 0 Then DiagnosticSummary = DiagnosticSummary & _
        "; продольное положение последней точки отказа: " & format$(mLastFailedSide * SPATIAL_HALF_STEP, "+0.000;-0.000") & " z/L"
    If mGradientBuilds > 0 Then DiagnosticSummary = DiagnosticSummary & "; уточнений касательной: " & CStr(mGradientBuilds)
    If mSameControlRecoveryTried Then DiagnosticSummary = DiagnosticSummary & "; проверен переход для исходной меры"
    If mLocalGradientBuilds > 0 Then DiagnosticSummary = DiagnosticSummary & _
        "; локальных производных градиента напряжений: " & CStr(mLocalGradientBuilds)
    If mMinimaxSpatialPlanes > 0 Then DiagnosticSummary = DiagnosticSummary & _
        "; пространственных ограничений поправки: " & CStr(mMinimaxSpatialPlanes)
    If mRefinedControlTangent Then DiagnosticSummary = DiagnosticSummary & _
        "; пространственная касательная уточнена" & mRefinedControlReason
    If mSteelBranchBuilds > 0 Then DiagnosticSummary = DiagnosticSummary & _
        "; пересборок ветвей стали: " & CStr(mSteelBranchBuilds)
    If mSteelFieldTangents > 0 Then DiagnosticSummary = DiagnosticSummary & _
        "; разностных бетонных касательных по полю: " & CStr(mSteelFieldTangents)
    If mHybridEvaluations > 0 Then DiagnosticSummary = DiagnosticSummary & "; гибридных поправок: " & CStr(mHybridSteps) & _
        "; глобальных касательных: " & CStr(mHybridMatrices) & "; разностных и прочих гибридных проб: " & CStr(mHybridEvaluations)
    If Len(mReducedFieldDetails) > 0 Then DiagnosticSummary = DiagnosticSummary & " | Сокращённый корректор поля: " & mReducedFieldDetails
    If Len(mMaterialEventDetails) > 0 Then DiagnosticSummary = DiagnosticSummary & " | " & mMaterialEventDetails
    If mReplayCheckpointHits > 0 Then DiagnosticSummary = DiagnosticSummary & _
        " | Снимков истории: " & CStr(mReplayCheckpointHits) & "; восстановлено полей: " & CStr(mReplayCheckpointFields)
End Function

' Выбирает материальную границу после отклонённой пробы и решает входящее равновесие от принятой истории.
' Для CDP принимается точное начало пластичности; для ASD отдельно решается входящая сторона знаковой границы.
' Радиус определяется предыдущим механическим шагом; выбранный номер точки не зависит от формы сечения.
Friend Function TryPreparePrincipalTransition(ByRef baseLoad() As Double, ByRef direction() As Double, _
        ByRef previous() As Double, ByVal currentLambda As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal maxIterations As Long, ByRef transition As CCoupledPrincipalTransition, _
        ByRef trialLambda As Double, ByRef projection() As Double) As Boolean
    Set transition = Nothing
    If Not mPrincipalTransition Is Nothing Then Exit Function
    If Not HasPrincipalTransitionSegment Then Exit Function
    If absoluteTolerance <= 0# Or relativeTolerance <= 0# Or maxIterations < 3 Or currentLambda <= 0# Then Exit Function
    If Not SamePrincipalLoadPath(baseLoad, direction, mBaseLoad, mLoadDirection) Then Exit Function
    Dim station As TYieldStation
    If Not SelectPrincipalTransitionStation(previous, station, _
            PrincipalCandidateTolerance(currentLambda, absoluteTolerance, relativeTolerance)) Then Exit Function
    Dim strain(1 To COMPONENT_COUNT) As Double, unused(1 To COMPONENT_COUNT) As Double, value As Double
    YieldStrain station.point, station.side, mAccepted, strain
    If Not ReadTransitionValue(station, strain, value, unused, False) Then Exit Function
    If value = 0# Or Sgn(value) <> Sgn(station.FromValue) Then Exit Function
    Dim reference As Double: reference = SpatialFieldDistance(previous, mAccepted)
    If reference <= 0# Then Exit Function
    Dim originalMeta As CResultMeta, originalProjection() As Double, originalTarget As Double, originalLambda As Double
    Dim originalDirection() As Double, hadDirection As Boolean, segmentFrom() As Double, segmentTo() As Double
    Set originalMeta = mMeta.clone
    originalProjection = mControlProjection: originalTarget = mTargetControl: originalLambda = mCurrentControlLambda
    hadDirection = mHasRejectedDirection
    If hadDirection Then originalDirection = mRejectedDirection
    segmentFrom = mTransitionFrom: segmentTo = mTransitionTo
    ConfigureControlledLoad baseLoad, direction
    ResetSolveState
    Set mPrincipalTransition = Nothing
    mControlActive = False: mArcLoadProjection = 0#: mConsistentControl = False
    Dim load(1 To COMPONENT_COUNT) As Double, gap As Double, tolerance As Double, radius As Double
    SetControlledLoad currentLambda, load
    If station.principalIndex = 0 Then
        gap = 3# * EquilibriumTolerance(absoluteTolerance, relativeTolerance) ' Материальное приращение отличимо от силового допуска; два размера проверяются независимо.
        tolerance = GeomMin(YIELD_EVENT_TOLERANCE, 0.125 * gap)
    Else
        gap = GeomMin(0.25 * Abs(value), 0.125 * EquilibriumTolerance(absoluteTolerance, relativeTolerance))
        ' Точность силовой невязки не должна совмещать входящую сторону с нулевой материальной координатой.
        If gap <= 16# * YIELD_ROOT_TOLERANCE Then gap = GeomMin(0.25 * Abs(value), 32# * YIELD_ROOT_TOLERANCE)
        If gap <= 16# * YIELD_ROOT_TOLERANCE Then
            mMaterialEventDetails = "Недостаточно различимый зазор входящей стороны ASD: " & CStr(gap) & " МПа."
            GoTo Unsuccessful
        End If
        tolerance = GeomMin(PRINCIPAL_EVENT_TOLERANCE, 0.125 * gap)
    End If
    radius = PRINCIPAL_EVENT_RADIUS * reference
    Dim face() As Double, incoming() As Double, faceLambda As Double
    On Error GoTo Failed
    Dim faceSeed() As Double, secant As Boolean, faceSolved As Boolean, savedDetails As String
    faceSeed = mAccepted
    If station.principalIndex = 0 Then
        If Not YieldEventPrediction(previous, station, faceSeed) Then GoTo Unsuccessful
    ElseIf UsePrincipalSecant(station.point) Then
        secant = YieldEventPrediction(previous, station, faceSeed)
    End If

    Dim cacheableFace As Boolean, reuseFaceFailure As Boolean
    ' Повтор границы ASD после отклонения внешней пробы использует тот же результат только при точном совпадении состояния и прогноза.
    cacheableFace = (station.principalIndex > 0)
    If cacheableFace And mPrincipalFaceRevision = mAcceptedRevision And mPrincipalFacePoint = station.point And _
            mPrincipalFaceSide = station.side And mPrincipalFacePrincipal = station.principalIndex And mPrincipalFaceIterations = maxIterations And _
            mPrincipalFaceLambda = currentLambda And mPrincipalFaceRadius = radius And mPrincipalFaceTolerance = tolerance And _
            mPrincipalFaceAbsolute = absoluteTolerance And mPrincipalFaceRelative = relativeTolerance And _
            mPrincipalFaceAssembled = mUseAssembledShearFace Then
        reuseFaceFailure = SamePrincipalLoadPath(baseLoad, direction, mPrincipalFaceBase, mPrincipalFaceDirection)
        If reuseFaceFailure Then
            Dim degree As Long
            For degree = 1 To mDegreeCount
                If faceSeed(degree) <> mPrincipalFaceSeed(degree) Then reuseFaceFailure = False: Exit For
            Next degree
        End If
    End If
    If reuseFaceFailure Then
        AddSolveEffort mPrincipalFaceEffort ' Остаток итераций для альтернативного прогноза сохраняется как после исходной пробы.
        mMaterialEventDetails = mPrincipalFaceDetails: mLastNorm = mPrincipalFaceLastNorm: mMinimumPivot = mPrincipalFacePivot
        mFailureCode = mPrincipalFaceFailure: mMaterialPoint = mPrincipalFaceMaterialPoint
        mMaterialEventDetails = mMaterialEventDetails & "; использован сохранённый результат пробы границы ASD"
    Else
        faceSolved = FollowPrincipalCoordinate(station, faceSeed, currentLambda, 0#, tolerance, maxIterations, _
            mAccepted, radius, face, faceLambda, projection, absoluteTolerance, relativeTolerance)
        If cacheableFace And Not faceSolved And Not WallTimeExpired Then
            mPrincipalFaceRevision = mAcceptedRevision: mPrincipalFacePoint = station.point: mPrincipalFaceSide = station.side
            mPrincipalFacePrincipal = station.principalIndex: mPrincipalFaceIterations = maxIterations
            mPrincipalFaceLambda = currentLambda: mPrincipalFaceRadius = radius: mPrincipalFaceTolerance = tolerance
            mPrincipalFaceAbsolute = absoluteTolerance: mPrincipalFaceRelative = relativeTolerance
            mPrincipalFaceBase = baseLoad: mPrincipalFaceDirection = direction
            mPrincipalFaceSeed = faceSeed: mPrincipalFaceAssembled = mUseAssembledShearFace
            mPrincipalFaceDetails = mMaterialEventDetails: mPrincipalFaceLastNorm = mLastNorm: mPrincipalFacePivot = mMinimumPivot
            mPrincipalFaceFailure = mFailureCode: mPrincipalFaceMaterialPoint = mMaterialPoint
            ReadSolveEffort mPrincipalFaceEffort
        End If
    End If
    Dim recoveredSeed As Boolean
    ' Повтор решает ту же цель от принятого равновесия, в остатке общего бюджета итераций.
    If mAllowLocalPrincipalSeedRecovery And Not faceSolved And secant And _
            maxIterations - mIterations >= 3 And Not WallTimeExpired Then
        savedDetails = mMaterialEventDetails: mMaterialEventDetails = vbNullString
        recoveredSeed = FollowPrincipalCoordinate(station, mAccepted, currentLambda, 0#, tolerance, maxIterations, _
            mAccepted, radius, face, faceLambda, projection, absoluteTolerance, relativeTolerance)
        If Not recoveredSeed Then mMaterialEventDetails = savedDetails
        faceSolved = recoveredSeed
    End If
    If Not faceSolved Then GoTo Unsuccessful
    If Not PrincipalSteelWithinLimits(face) Then GoTo Unsuccessful
    Dim advance As Double, oldIncrement As Double
    If Not SpatialIncrementAdvances(previous, mAccepted, face, advance, oldIncrement) Then GoTo Unsuccessful
    If station.principalIndex = 0 Then
        incoming = face: trialLambda = faceLambda ' Начало пластичности принимается до решения исходящей ветви с новой историей.
    Else
        Dim incomingSeed() As Double, incomingSeedLambda As Double
        incomingSeed = face: incomingSeedLambda = faceLambda
        If UsePrincipalSecant(station.point) And Not recoveredSeed Then
            Call InterpolatePrincipalSeed(station, mAccepted, face, currentLambda, faceLambda, _
                    Sgn(value) * gap, incomingSeed, incomingSeedLambda)
        End If
        If Not FollowPrincipalCoordinate(station, incomingSeed, incomingSeedLambda, Sgn(value) * gap, tolerance, maxIterations, _
                mAccepted, radius, incoming, trialLambda, projection, absoluteTolerance, relativeTolerance) Then GoTo Unsuccessful
    End If
    If Not SpatialIncrementAdvances(previous, mAccepted, incoming, advance, oldIncrement) Then
        If station.principalIndex = 0 Or gap <= 32# * YIELD_ROOT_TOLERANCE Or _
                maxIterations - mIterations < 2 Or WallTimeExpired Then GoTo Unsuccessful
        ' Граница лежит впереди опоры. Проверяем входящее равновесие ближе к границе.
        gap = 0.5 * gap
        tolerance = GeomMin(PRINCIPAL_EVENT_TOLERANCE, 0.125 * gap)
        incomingSeed = face: incomingSeedLambda = faceLambda
        Call InterpolatePrincipalSeed(station, incoming, face, trialLambda, faceLambda, _
                Sgn(value) * gap, incomingSeed, incomingSeedLambda)
        If Not FollowPrincipalCoordinate(station, incomingSeed, incomingSeedLambda, Sgn(value) * gap, tolerance, maxIterations, _
                mAccepted, radius, incoming, trialLambda, projection, absoluteTolerance, relativeTolerance) Then GoTo Unsuccessful
        If Not SpatialIncrementAdvances(previous, mAccepted, incoming, advance, oldIncrement) Then GoTo Unsuccessful
        mMaterialEventDetails = mMaterialEventDetails & "; входящая сторона уточнена уменьшением зазора"
    End If
    Dim designVerified As Boolean
    If Not VerifyPrincipalDesignLoad(station, mAccepted, currentLambda, incoming, trialLambda, radius, _
            absoluteTolerance, relativeTolerance, maxIterations, designVerified) Then GoTo Unsuccessful
    Dim prepared As New CCoupledPrincipalTransition
    prepared.Initialize mAcceptedRevision, station.point, station.side, station.principalIndex, Sgn(value), gap, _
        reference, faceLambda, trialLambda, mAccepted, face, incoming
    Dim publishTolerance As Double: publishTolerance = tolerance
    If station.principalIndex > 0 Then publishTolerance = PrincipalCandidateTolerance(trialLambda, absoluteTolerance, relativeTolerance)
    If Not PublishPrincipalCandidate(incoming, trialLambda, projection, publishTolerance) Then GoTo Unsuccessful
    Set mPrincipalTransition = prepared: Set transition = prepared
    mPrincipalTransitionUsedAcceptedSeed = recoveredSeed
    mPrincipalBaseLoad = baseLoad: mPrincipalLoadDirection = direction
    mPrincipalIncomingCandidate = True: mPrincipalDesignVerified = designVerified
    mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; подтверждено входящее материальное событие; точка: " & _
        CStr(station.point) & "; станция: " & CStr(station.side) & "; координата (0 — CDP, 1..3 — ASD): " & CStr(station.principalIndex)
    If recoveredSeed Then mMeta.diagnosticDetails = mMeta.diagnosticDetails & _
        "; граница уточнена от принятого равновесия после отклонения секущего прогноза"
    TryPreparePrincipalTransition = True
    Exit Function
Unsuccessful:
    mControlActive = True: mCandidateReady = False
    Dim failureDetails As String: failureDetails = DiagnosticSummary()
    mControlProjection = originalProjection: mTargetControl = originalTarget: mCurrentControlLambda = originalLambda
    mHasRejectedDirection = hadDirection
    If hadDirection Then mRejectedDirection = originalDirection Else Erase mRejectedDirection
    mTransitionFrom = segmentFrom: mTransitionTo = segmentTo: mTransitionRevision = mAcceptedRevision
    mHasTransitionSegment = True: Set mPrincipalTransition = Nothing: mPrincipalIncomingCandidate = False
    Set mMeta = originalMeta
    mMeta.diagnosticDetails = "Не подтверждено входящее равновесие материального события; " & failureDetails & _
        " | Исходная проба: " & originalMeta.diagnosticDetails
    Exit Function
Failed:
    If Err.number <> 6 And Err.number <> 11 Then Err.Raise Err.number, Err.source, Err.description
    Resume Unsuccessful
End Function

' Решает исходящую сторону только после принятия сохранённого входящего поля.
' Общая точка повторно проверяется уже с новой историей; чужой или устаревший контекст не используется.
' При нелинейном половинном прогнозе повторно решает полный уровень; сравнивает конечные равновесия в общем бюджете.
Friend Function TryCompletePrincipalTransition(ByVal transition As CCoupledPrincipalTransition, _
        ByRef baseLoad() As Double, ByRef direction() As Double, ByVal currentLambda As Double, _
        ByVal maxIterations As Long, ByRef trialLambda As Double, ByRef projection() As Double, _
        Optional ByVal absoluteTolerance As Double = 0.0000005, Optional ByVal relativeTolerance As Double = 0.0000005) As Boolean
    If transition Is Nothing Or mPrincipalTransition Is Nothing Then Exit Function
    If Not (transition Is mPrincipalTransition) Then Exit Function
    If Not transition.matchesIncoming(mAcceptedRevision, mAccepted) Or maxIterations < 2 Then Exit Function
    If Not SamePrincipalLoadPath(baseLoad, direction, mPrincipalBaseLoad, mPrincipalLoadDirection) Then Exit Function
    Dim incoming() As Double, incomingLambda As Double
    transition.CopyIncoming incoming, incomingLambda
    If currentLambda <> incomingLambda Then Exit Function
    Dim station As TYieldStation
    station.point = transition.point: station.side = transition.side: station.principalIndex = transition.principalIndex
    ConfigureControlledLoad baseLoad, direction
    ResetSolveState
    mControlActive = False: mArcLoadProjection = 0#: mConsistentControl = False
    Dim tolerance As Double, radius As Double, face() As Double, faceLambda As Double, outgoing() As Double
    tolerance = GeomMin(PRINCIPAL_EVENT_TOLERANCE, 0.125 * transition.PrincipalGap)
    If station.principalIndex = 0 Then tolerance = GeomMin(tolerance, YIELD_EVENT_TOLERANCE)
    radius = PRINCIPAL_EVENT_RADIUS * transition.referenceIncrement
    If station.principalIndex = 0 Then radius = YIELD_EVENT_RADIUS * transition.referenceIncrement
    Dim originalFace() As Double, originalLambda As Double
    transition.CopyFace originalFace, originalLambda
    Dim faceSeed() As Double, faceSeedLambda As Double
    faceSeed = mAccepted: faceSeedLambda = currentLambda
    If station.principalIndex > 0 Then
        faceSeed = originalFace: faceSeedLambda = originalLambda ' Старт с найденной границы, и равновесие заново проверяется с принятой историей.
    End If
    On Error GoTo Failed
    If Not FollowPrincipalCoordinate(station, faceSeed, faceSeedLambda, 0#, tolerance, maxIterations, _
            mAccepted, radius, face, faceLambda, projection, absoluteTolerance, relativeTolerance) Then GoTo Unsuccessful
    If Not PrincipalSteelWithinLimits(face) Then GoTo Unsuccessful
    If SpatialFieldDistance(originalFace, face) > radius Then GoTo Unsuccessful
    Dim outgoingSeed() As Double, outgoingSeedLambda As Double, origin() As Double, seedDegree As Long
    Dim outgoingTarget As Double: outgoingTarget = -transition.incomingSign * transition.PrincipalGap
    outgoingSeed = face: outgoingSeedLambda = faceLambda
    If station.principalIndex = 0 Then
        transition.CopyOrigin origin
        For seedDegree = 1 To mGaugeStart - 1: outgoingSeed(seedDegree) = face(seedDegree) + face(seedDegree) - origin(seedDegree): Next seedDegree
    ElseIf UsePrincipalSecant(station.point) And Not mPrincipalTransitionUsedAcceptedSeed Then
        Dim extension() As Double: extension = face
        For seedDegree = 1 To UBound(face)
            extension(seedDegree) = face(seedDegree) + 2# * (face(seedDegree) - incoming(seedDegree))
        Next seedDegree
        Call InterpolatePrincipalSeed(station, face, extension, faceLambda, faceLambda + 2# * (faceLambda - currentLambda), _
                outgoingTarget, outgoingSeed, outgoingSeedLambda)
    End If
    If Not FollowPrincipalCoordinate(station, outgoingSeed, outgoingSeedLambda, outgoingTarget, _
            tolerance, maxIterations, mAccepted, radius, outgoing, trialLambda, projection, absoluteTolerance, relativeTolerance) Then GoTo Unsuccessful
    If station.principalIndex = 0 Then
        Dim halfField() As Double, halfLambda As Double, halfSeed() As Double, doubled() As Double, stepLength As Double, i As Long
        halfSeed = face
        For i = 1 To mDegreeCount: halfSeed(i) = 0.5 * (face(i) + outgoing(i)): Next i ' Прогноз половинного шага отдельно подтверждается нелинейными уравнениями от той же истории.
        If Not FollowPrincipalCoordinate(station, halfSeed, 0.5 * (faceLambda + trialLambda), -0.5 * transition.incomingSign * transition.PrincipalGap, _
                tolerance, maxIterations, mAccepted, radius, halfField, halfLambda, projection, absoluteTolerance, relativeTolerance) Then GoTo Unsuccessful
        stepLength = SpatialFieldDistance(face, outgoing)
        If stepLength <= 0# Then GoTo Unsuccessful
        doubled = halfField
        For i = 1 To mGaugeStart - 1: doubled(i) = 2# * halfField(i) - face(i): Next i
        Dim repeatRequired As Boolean
        repeatRequired = (SpatialFieldDistance(doubled, outgoing) > YIELD_EVENT_HALF_ERROR * stepLength)
        If Abs(trialLambda - faceLambda) > 0.000000000001 * (1# + Abs(faceLambda)) Then
            If Abs(2# * (halfLambda - faceLambda) - (trialLambda - faceLambda)) > _
                    YIELD_EVENT_HALF_ERROR * Abs(trialLambda - faceLambda) Then repeatRequired = True
        End If
        If repeatRequired Then
            Dim confirmed() As Double, confirmedLambda As Double, predictedLambda As Double
            predictedLambda = 2# * halfLambda - faceLambda ' Половинное равновесие задаёт прогноз того же полного материального уровня.
            If Not FollowPrincipalCoordinate(station, doubled, predictedLambda, -transition.incomingSign * transition.PrincipalGap, _
                    tolerance, maxIterations, mAccepted, radius, confirmed, confirmedLambda, projection, absoluteTolerance, relativeTolerance) Then GoTo Unsuccessful
            If SpatialFieldDistance(confirmed, outgoing) > YIELD_EVENT_HALF_ERROR * stepLength Then GoTo Unsuccessful
            If Abs(trialLambda - faceLambda) > 0.000000000001 * (1# + Abs(faceLambda)) Then
                If Abs(confirmedLambda - trialLambda) > YIELD_EVENT_HALF_ERROR * Abs(trialLambda - faceLambda) Then GoTo Unsuccessful
            End If
            outgoing = confirmed: trialLambda = confirmedLambda
        End If
    End If
    Dim designVerified As Boolean
    If Not VerifyPrincipalDesignLoad(station, mAccepted, currentLambda, outgoing, trialLambda, radius, _
            absoluteTolerance, relativeTolerance, maxIterations, designVerified) Then GoTo Unsuccessful
    Dim publishTolerance As Double: publishTolerance = tolerance
    If station.principalIndex > 0 Then publishTolerance = PrincipalCandidateTolerance(trialLambda, absoluteTolerance, relativeTolerance)
    If Not PublishPrincipalCandidate(outgoing, trialLambda, projection, publishTolerance) Then GoTo Unsuccessful
    mPrincipalDesignVerified = designVerified: mPrincipalOutgoingCandidate = True
    mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; подтверждена исходящая сторона материального события; точка: " & _
        CStr(station.point) & "; станция: " & CStr(station.side) & "; координата (0 — CDP, 1..3 — ASD): " & CStr(station.principalIndex)
    TryCompletePrincipalTransition = True
    Exit Function
Unsuccessful:
    mControlActive = True: mCandidateReady = False
    RecordFailure sfcNumericalFailure, "Не подтверждено локальное равновесие исходящей стороны материального перехода."
    Exit Function
Failed:
    If Err.number <> 6 And Err.number <> 11 Then Err.Raise Err.number, Err.source, Err.description
    Resume Unsuccessful
End Function

' Интерполирует знаковую цель по двум полям при неизменной принятой истории.
' Пригодность прогноза проверяется в FollowPrincipalCoordinate по исходным уравнениям.
Private Function InterpolatePrincipalSeed(ByRef station As TYieldStation, ByRef first() As Double, _
        ByRef last() As Double, ByVal firstLambda As Double, ByVal lastLambda As Double, _
        ByVal target As Double, ByRef seed() As Double, ByRef seedLambda As Double) As Boolean
    Dim interval As TYieldStation: interval = station
    Dim strain(1 To COMPONENT_COUNT) As Double, unused() As Double, fraction As Double
    YieldStrain interval.point, interval.side, first, strain
    If Not ReadTransitionValue(interval, strain, interval.FromValue, unused, False) Then Exit Function
    YieldStrain interval.point, interval.side, last, strain
    If Not ReadTransitionValue(interval, strain, interval.ToValue, unused, False) Then Exit Function
    If target < GeomMin(interval.FromValue, interval.ToValue) Or target > GeomMax(interval.FromValue, interval.ToValue) Then Exit Function
    If target = interval.ToValue Then
        fraction = 1#
    ElseIf target <> interval.FromValue Then
        If Not LocateYieldCoordinate(interval, first, last, target, fraction) Then Exit Function
    End If

    Dim factor As Double: factor = firstLambda + fraction * (lastLambda - firstLambda)
    If factor <= 0# Then Exit Function
    Dim degree As Long
    seed = first
    For degree = 1 To UBound(seed)
        seed(degree) = first(degree) + fraction * (last(degree) - first(degree))
    Next degree
    seedLambda = factor
    InterpolatePrincipalSeed = True
End Function

' Сообщает о проверенном точном lambda=1 только для ещё не принятого кандидата материального перехода.
Friend Property Get PrincipalDesignLoadVerified() As Boolean
    PrincipalDesignLoadVerified = mCandidateReady And mPrincipalDesignVerified
End Property

' Передаёт точное проверенное заданное сочетание до принятия следующего состояния, не восстанавливая материал скрыто.
Friend Function CopyPrincipalDesignState(ByRef field() As Double, ByRef resultants() As Double) As Boolean
    If Not PrincipalDesignLoadVerified Then Exit Function
    field = mPrincipalDesignField: resultants = mPrincipalDesignResultants
    CopyPrincipalDesignState = True
End Function

' При пересечении единицы отдельно решает заданные усилия от той же принятой истории в остатке бюджета.
' Читающая силовая проба не принимает материал и должна остаться между материальными координатами концов.
Private Function VerifyPrincipalDesignLoad(ByRef station As TYieldStation, ByRef first() As Double, _
        ByVal firstLambda As Double, ByRef last() As Double, ByVal lastLambda As Double, ByVal radius As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maxIterations As Long, _
        ByRef verified As Boolean) As Boolean
    verified = False
    If (firstLambda - 1#) * (lastLambda - 1#) > 0# Then VerifyPrincipalDesignLoad = True: Exit Function
    Dim remaining As Long: remaining = maxIterations - mIterations
    If remaining < 1 Or absoluteTolerance <= 0# Or relativeTolerance <= 0# Then Exit Function
    Dim effort As TSolveEffort: ReadSolveEffort effort
    Dim strain(1 To COMPONENT_COUNT) As Double, unused(1 To COMPONENT_COUNT) As Double
    Dim firstValue As Double, lastValue As Double, value As Double, field() As Double, actual() As Double
    YieldStrain station.point, station.side, first, strain
    If Not ReadTransitionValue(station, strain, firstValue, unused, False) Then Exit Function
    YieldStrain station.point, station.side, last, strain
    If Not ReadTransitionValue(station, strain, lastValue, unused, False) Then Exit Function
    Dim load(1 To COMPONENT_COUNT) As Double, i As Long, predicted() As Double, initial As Variant, ratio As Double
    predicted = first
    If lastLambda <> firstLambda Then ratio = (1# - firstLambda) / (lastLambda - firstLambda)
    For i = 1 To mGaugeStart - 1: predicted(i) = first(i) + ratio * (last(i) - first(i)): Next i
    For i = 1 To COMPONENT_COUNT: load(i) = mBaseLoad(i) + mLoadDirection(i): Next i
    initial = predicted
    If TryStep(load(1), load(2), load(3), load(4), load(5), load(6), absoluteTolerance, relativeTolerance, remaining, initialField:=initial) Then
        copyTrial field, actual
        YieldStrain station.point, station.side, field, strain
        If ReadTransitionValue(station, strain, value, unused, False) Then
            verified = (value >= GeomMin(firstValue, lastValue) - YIELD_ROOT_TOLERANCE And _
                value <= GeomMax(firstValue, lastValue) + YIELD_ROOT_TOLERANCE And SpatialFieldDistance(first, field) <= radius)
            If Not AllTrialSteelWithinLimits() Then verified = False
            If verified Then mPrincipalDesignField = field: mPrincipalDesignResultants = actual
        End If
    End If
    DiscardStep
    AddSolveEffort effort
    mControlActive = False
    VerifyPrincipalDesignLoad = verified
End Function

' Решает G=0 при заданной материальной координате в общем бюджете итераций.
' ASD использует расширенный Ньютон с резервом нелинейного исключения; CDP использует это исключение непосредственно.
' Силы и связи ASD проверяются по допускам равновесия; координата события имеет отдельную точность.
' Читающие пробы и поиск доли не принимают историю; радиус исключает скачок к удалённому равновесию.
Private Function FollowPrincipalCoordinate(ByRef station As TYieldStation, ByRef initial() As Double, _
        ByVal initialLambda As Double, ByVal target As Double, ByVal tolerance As Double, ByVal maxIterations As Long, _
        ByRef anchor() As Double, ByVal radius As Double, ByRef result() As Double, _
        ByRef resultLambda As Double, ByRef projection() As Double, _
        Optional ByVal forceAbsoluteTolerance As Double = 0#, Optional ByVal forceRelativeTolerance As Double = 0#) As Boolean
    If station.principalIndex = 0 Then
        FollowPrincipalCoordinate = FollowYieldEventCoordinate(station, initial, initialLambda, target, tolerance, _
            maxIterations, anchor, radius, result, resultLambda, projection)
        Exit Function
    End If
    Dim field() As Double, trial() As Double, correction() As Double, nullDirection() As Double, eventRow() As Double
    Dim load(1 To COMPONENT_COUNT) As Double, strain(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double
    Dim value As Double, baseNorm As Double, trialNorm As Double, fraction As Double, trialLambda As Double
    Dim damping As Long, i As Long, accepted As Boolean
    Dim forceTolerance As Double, trialForceTolerance As Double, forceNorm As Double, baseMerit As Double, trialMerit As Double
    Dim positiveTrials As Long, insideTrials As Long, minimumDistance As Double, probeDistance As Double, eventError As Double
    field = initial: resultLambda = initialLambda
    Do While mIterations < maxIterations
        mIterations = mIterations + 1
        SetControlledLoad resultLambda, load
        If Not Evaluate(field, True, recordTrial:=False) Then Exit Function
        If Not YieldDirections(station, field, target, value, eventRow, correction, nullDirection) Then Exit Function
        mMinimumPivot = mSystem.MinimumPivot
        forceTolerance = tolerance
        If forceAbsoluteTolerance > 0# Or forceRelativeTolerance > 0# Then _
            forceTolerance = EquilibriumTolerance(forceAbsoluteTolerance, forceRelativeTolerance)
        forceNorm = EquilibriumNorm(load, field): eventError = Abs(value - target)
        baseNorm = GeomMax(forceNorm, eventError)
        baseMerit = GeomMax(forceNorm / forceTolerance, eventError / tolerance) ' Обе части сравниваются со своими назначенными точностями.
        TestRememberPrincipalEvent station, field, anchor, 0, target, resultLambda, value, tolerance, forceTolerance, forceNorm, radius
        If baseMerit <= 1# And GaugesVerified(forceTolerance) Then
            If SpatialFieldDistance(anchor, field) > radius Or resultLambda <= 0# Then Exit Function
            ReDim projection(1 To mDegreeCount)
            For i = 1 To mGaugeStart - 1: projection(i) = eventRow(i) / mReferenceModulus: Next i
            result = field: FollowPrincipalCoordinate = True
            Exit Function
        End If
        fraction = 1#: accepted = False
        positiveTrials = 0: insideTrials = 0: minimumDistance = 1E+300: eventError = Abs(value - target)
        For damping = 0 To 16
            trial = field
            For i = 1 To mDegreeCount: trial(i) = field(i) + fraction * correction(i): Next i
            trialLambda = resultLambda + fraction * correction(mDegreeCount + 1)
            probeDistance = SpatialFieldDistance(anchor, trial)
            If trialLambda > 0# Then positiveTrials = positiveTrials + 1
            If probeDistance <= radius Then insideTrials = insideTrials + 1
            minimumDistance = GeomMin(minimumDistance, probeDistance)
            If trialLambda > 0# And probeDistance <= radius Then
                SetControlledLoad trialLambda, load
                If Evaluate(trial, False, recordTrial:=False) Then
                    YieldStrain station.point, station.side, trial, strain
                    If ReadTransitionValue(station, strain, value, gradient, False) Then
                        trialForceTolerance = tolerance
                        If forceAbsoluteTolerance > 0# Or forceRelativeTolerance > 0# Then _
                            trialForceTolerance = EquilibriumTolerance(forceAbsoluteTolerance, forceRelativeTolerance)
                        forceNorm = EquilibriumNorm(load, trial)
                        trialNorm = GeomMax(forceNorm, Abs(value - target))
                        trialMerit = GeomMax(forceNorm / trialForceTolerance, Abs(value - target) / tolerance)
                        If GaugesVerified(trialForceTolerance) Then
                            accepted = (trialMerit <= 1# Or trialMerit < baseMerit * (1# - MIN_PROGRESS * fraction))
                            If accepted Then Exit For
                        End If
                    End If
                End If
            End If
            fraction = fraction * 0.5
        Next damping
        If accepted And trialMerit > 1# And fraction < MIN_FRACTION Then
            If trialMerit >= baseMerit * (1# - MIN_PROGRESS) And maxIterations - mIterations >= 2 Then _
                accepted = False ' Микрошаг без минимального относительного снижения передаётся резерву в остатке общего бюджета.
        End If
        If Not accepted Then
            If station.principalIndex > 0 Then mMaterialEventDetails = "ASD: демпфирование события; точка " & CStr(station.point) & _
                "; станция " & CStr(station.side) & "; главный индекс " & CStr(station.principalIndex) & _
                "; исходная норма, МПа " & CStr(baseNorm) & "; ошибка координаты, МПа " & CStr(eventError) & _
                "; силовой допуск, МПа " & CStr(forceTolerance) & "; допуск события, МПа " & CStr(tolerance) & _
                "; радиус " & CStr(radius) & "; ближайшая проба " & CStr(minimumDistance) & _
                "; положительных lambda " & CStr(positiveTrials) & "; внутри радиуса " & CStr(insideTrials) & _
                "; поправка lambda " & CStr(correction(mDegreeCount + 1))
            If maxIterations - mIterations >= 2 Then
                If FollowYieldEventCoordinate(station, field, resultLambda, target, forceTolerance, maxIterations, _
                        anchor, radius, result, resultLambda, projection) Then
                    SetControlledLoad resultLambda, load
                    If Evaluate(result, False, recordTrial:=False) Then
                        YieldStrain station.point, station.side, result, strain
                        If ReadTransitionValue(station, strain, value, gradient, False) Then
                            trialForceTolerance = tolerance
                            If forceAbsoluteTolerance > 0# Or forceRelativeTolerance > 0# Then _
                                trialForceTolerance = EquilibriumTolerance(forceAbsoluteTolerance, forceRelativeTolerance)
                            If Abs(value - target) <= tolerance And EquilibriumNorm(load, result) <= trialForceTolerance And _
                                    GaugesVerified(trialForceTolerance) And resultLambda > 0# Then
                                FollowPrincipalCoordinate = (SpatialFieldDistance(anchor, result) <= radius)
                            End If
                        End If
                    End If
                End If
            End If
            Exit Function
        End If
        field = trial: resultLambda = trialLambda
    Loop
End Function


' Проверяет знаковые деформации стали во всех пробных материальных буферах.
Private Function AllTrialSteelWithinLimits() As Boolean
    Dim steel As Double
    Call GoverningMaterialUse(False, steel:=steel)
    AllTrialSteelWithinLimits = (steel <= 1#)
End Function

' Проверяет арматуру в общей непринятой точке до перехода на другую сторону; пробные буферы следующего поля заполняются заново.
Private Function PrincipalSteelWithinLimits(ByRef field() As Double) As Boolean
    If Not Evaluate(field, False) Then Exit Function
    PrincipalSteelWithinLimits = AllTrialSteelWithinLimits()
End Function

' Заполняет все пробные материальные буферы подтверждённого поля и возвращает обычный контракт кандидата.
Private Function PublishPrincipalCandidate(ByRef field() As Double, ByVal Lambda As Double, _
        ByRef projection() As Double, ByVal tolerance As Double) As Boolean
    mControlProjection = projection: mTargetControl = 0#: mControlActive = True
    Dim i As Long, load(1 To COMPONENT_COUNT) As Double
    For i = 1 To mGaugeStart - 1: mTargetControl = mTargetControl + projection(i) * field(i): Next i
    SetControlledLoad Lambda, load
    If Not Evaluate(field, False) Then Exit Function
    If EquilibriumNorm(load, field) > tolerance Or Not GaugesVerified(tolerance) Then Exit Function
    mCandidate = field: PublishCandidate Lambda
    PublishPrincipalCandidate = True
End Function

' Решает равновесие при постоянной части пути с проходом в окрестности экстраполированного поля.
Friend Function TryFixedOffsetBoundary(ByRef offset() As Double, ByRef anchor() As Double, ByRef reference() As Double, _
        ByVal portion As Double, ByVal maximumDistance As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal iterations As Long, Optional ByRef attempted As Boolean = False, _
        Optional ByVal verifyPredictionOnly As Boolean = False) As Boolean
    Dim prediction() As Double, field() As Double, resultants() As Double, distance As Double, index As Long, seed As Variant
    attempted = False: prediction = anchor
    For index = 1 To UBound(anchor)
        prediction(index) = anchor(index) + portion * (reference(index) - anchor(index))
    Next index
    distance = SpatialFieldDistance(anchor, prediction)
    If distance <= 0# Then Exit Function
    If maximumDistance > 0# And distance > maximumDistance Then Exit Function
    attempted = True
    If verifyPredictionOnly Then
        TryFixedOffsetBoundary = TryCheckForceField(offset, prediction, absoluteTolerance, relativeTolerance)
        If Not TryFixedOffsetBoundary Then DiscardStep
        Exit Function
    End If
    seed = prediction
    If TryStep(offset(1), offset(2), offset(3), offset(4), offset(5), offset(6), absoluteTolerance, relativeTolerance, iterations, initialField:=seed) Then
        CopyTrial field, resultants
        If SpatialFieldDistance(prediction, field) <= 0.25 * distance Then
            TryFixedOffsetBoundary = True
            Exit Function
        End If
    End If
    DiscardStep
End Function

' Вычисляет механическое расстояние в общей тензорной метрике трёх станций без множителей связей.
Friend Function SpatialFieldDistance(ByRef first() As Double, ByRef second() As Double) As Double
    Dim movement() As Double, unused() As Double, i As Long, square As Double
    ReDim movement(1 To mDegreeCount)
    For i = 1 To mGaugeStart - 1: movement(i) = second(i) - first(i): Next i
    square = ArcPhysicalSquare(movement, unused)
    If square > 0# Then SpatialFieldDistance = Sqr(square)
End Function

' Не переносит разрешение материального перехода на другую постоянную или масштабируемую часть нагрузки.
Private Function SamePrincipalLoadPath(ByRef firstBase() As Double, ByRef firstDirection() As Double, _
        ByRef secondBase() As Double, ByRef secondDirection() As Double) As Boolean
    If LBound(firstBase) <> 1 Or UBound(firstBase) <> COMPONENT_COUNT Or _
            LBound(firstDirection) <> 1 Or UBound(firstDirection) <> COMPONENT_COUNT Then Exit Function
    Dim i As Long
    For i = 1 To COMPONENT_COUNT
        If firstBase(i) <> secondBase(i) Or firstDirection(i) <> secondDirection(i) Then Exit Function
    Next i
    SamePrincipalLoadPath = True
End Function

' Предпочитает наблюдавшееся пересечение; при возврате Ньютона к прежнему знаку ищет ближайшую границу впереди принятой секущей.
' Линейная оценка ограничена радиусом локальной доводки и сама не подтверждает ни переход, ни разрушение.
Private Function SelectPrincipalTransitionStation(ByRef previous() As Double, ByRef station As TYieldStation, _
        ByVal tolerance As Double) As Boolean
    If Not HasPrincipalBoundaries Then
        SelectPrincipalTransitionStation = SelectYieldEventStation(previous, station)
        Exit Function
    End If
    If FirstYieldCrossing(mAccepted, mTransitionFrom, station) Then
        If PrincipalStationApproachesSecant(previous, station) Then SelectPrincipalTransitionStation = True: Exit Function
    End If
    If FirstYieldCrossing(mAccepted, mTransitionTo, station) Then
        If PrincipalStationApproachesSecant(previous, station) Then SelectPrincipalTransitionStation = True: Exit Function
    End If
    Dim movement() As Double, point As Long, side As Long, principal As Long, i As Long
    ReDim movement(1 To mDegreeCount)
    For i = 1 To mGaugeStart - 1: movement(i) = mAccepted(i) - previous(i): Next i
    Dim strain(1 To COMPONENT_COUNT) As Double, rateStrain(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double
    Dim value As Double, rate As Double, fraction As Double, nearest As Double, candidate As TYieldStation
    nearest = PRINCIPAL_EVENT_RADIUS
    For point = 1 To mPointCount
        For side = -1 To 1
            YieldStrain point, side, mAccepted, strain
            YieldStrain point, side, movement, rateStrain
            For principal = 1 To 3
                candidate.point = point: candidate.side = side: candidate.principalIndex = principal
                If ReadTransitionValue(candidate, strain, value, gradient) Then
                    rate = 0#
                    For i = 1 To COMPONENT_COUNT: rate = rate + gradient(i) * rateStrain(i): Next i
                    If value * rate < 0# Then
                        fraction = -value / rate
                        If fraction <= nearest And Abs(value) > 16# * YIELD_ROOT_TOLERANCE Then
                            candidate.FromValue = value: candidate.ToValue = -value
                            station = candidate: nearest = fraction: SelectPrincipalTransitionStation = True
                        End If
                    End If
                End If
            Next principal
        Next side
    Next point
    If Not SelectPrincipalTransitionStation Then SelectPrincipalTransitionStation = NearestPrincipalStation(previous, station, tolerance)
End Function

' Определяет масштаб выбора границы от принятого множителя и исходной траектории без изменения внешних уравнений пробы.
Private Function PrincipalCandidateTolerance(ByVal Lambda As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double) As Double
    Dim loadScale As Double, value As Double, i As Long
    For i = 1 To mGaugeStart - 1
        value = Abs(mBaseEquations(i) + Lambda * mDirectionEquations(i))
        If value > loadScale Then loadScale = value
    Next i
    PrincipalCandidateTolerance = absoluteTolerance + relativeTolerance * loadScale
End Function

' При сильном повороте ищет простую границу только в пределах численно различимого напряжения текущего равновесия.
' Допуск ограничивает выбор кандидата; общая точка затем решается со своим более строгим допуском и проверкой направления.
Private Function NearestPrincipalStation(ByRef previous() As Double, ByRef station As TYieldStation, _
        ByVal tolerance As Double) As Boolean
    Dim nearest As Double: nearest = GeomMin(tolerance, _
        mReferenceModulus * PRINCIPAL_EVENT_RADIUS * SpatialFieldDistance(previous, mAccepted))
    If nearest <= 0# Then Exit Function
    Dim point As Long, side As Long, principal As Long, candidate As TYieldStation
    Dim strain(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double, value As Double
    For point = 1 To mPointCount
        For side = -1 To 1
            YieldStrain point, side, mAccepted, strain
            For principal = 1 To 3
                candidate.point = point: candidate.side = side: candidate.principalIndex = principal
                If ReadTransitionValue(candidate, strain, value, gradient) Then
                    If Abs(value) > 16# * YIELD_ROOT_TOLERANCE And Abs(value) < nearest Then
                        candidate.FromValue = value: candidate.ToValue = -value
                        station = candidate: nearest = Abs(value): NearestPrincipalStation = True
                    End If
                End If
            Next principal
        Next side
    Next point
End Function

' Включает пространственный резерв для полного поиска предела по модели ASD.
Friend Sub EnableFullASDRecovery()
    mUseFullASDRecovery = True
End Sub

' Сокращённый корректор применим к пространственному полному ASD при любой постоянной части нагрузки.
Friend Function SupportsReducedCompressionCorrection() As Boolean
    SupportsReducedCompressionCorrection = (mUseFullASDRecovery And HasPrincipalBoundaries And mUseSpatialHistory)
End Function

' Выбирает корректор для одного продолжения по текущему сжатию.
Friend Sub UseReducedCompressionCorrector(ByVal enabled As Boolean)
    mUseReducedCompressionCorrector = enabled
End Sub

' Резерв используется при совместном пропорциональном росте кручения и сдвига
' от ненулевой постоянной части продольной силы и изгиба.
Friend Function UsesMixedASDRecovery(ByRef constantLoad() As Double, ByRef direction() As Double) As Boolean
    If Not mUseFullASDRecovery Then Exit Function
    If constantLoad(4) <> 0# Or constantLoad(5) <> 0# Or constantLoad(6) <> 0# Then Exit Function
    If direction(4) = 0# Or (direction(5) = 0# And direction(6) = 0#) Then Exit Function
    UsesMixedASDRecovery = (constantLoad(1) <> 0# Or constantLoad(2) <> 0# Or constantLoad(3) <> 0#)
End Function

' Находит касательную исходящей ASD-ветви с отдельной точностью события и необязательными исходными силовыми допусками.
' Нулевые силовые аргументы сохраняют фиксированный строгий допуск; ориентацию задаёт механическое приращение от исходного поля перехода.
' Знак изменения одной главной координаты материала не задаёт направление всей механической ветви.
' Разрешение одноразового перехода нельзя переносить на другую ревизию или на другой экземпляр контекста.
Friend Function TryPrincipalDepartureControl(ByVal transition As CCoupledPrincipalTransition, ByVal Lambda As Double, _
        ByRef movement() As Double, ByRef lambdaDirection As Double, ByRef projection() As Double, _
        ByRef coordinate As Double, Optional ByRef linearizationField As Variant, _
        Optional ByRef linearizationLambda As Double = 0#, Optional ByVal maxIterations As Long = 32, _
        Optional ByVal forceAbsoluteTolerance As Double = 0#, Optional ByVal forceRelativeTolerance As Double = 0#) As Boolean
    If forceAbsoluteTolerance < 0# Or forceRelativeTolerance < 0# Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Допуски силового равновесия выхода должны быть неотрицательными."
    If transition Is Nothing Or mPrincipalDeparture Is Nothing Then Exit Function
    If Not (transition Is mPrincipalDeparture) Or mDepartureRevision <> mAcceptedRevision Or Lambda <> mTrialLambda Then Exit Function
    If transition.principalIndex = 0 Then
        TryPrincipalDepartureControl = TryYieldEventDeparture(transition, Lambda, movement, lambdaDirection, projection, _
            coordinate, linearizationField, linearizationLambda, maxIterations)
        Exit Function
    End If
    Dim station As TYieldStation, strain(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double
    station.point = transition.point: station.side = transition.side: station.principalIndex = transition.principalIndex
    YieldStrain station.point, station.side, mAccepted, strain
    Dim value As Double
    If Not ReadTransitionValue(station, strain, value, gradient, False) Then Exit Function
    Dim load(1 To COMPONENT_COUNT) As Double, wasControlled As Boolean
    wasControlled = mControlActive: mControlActive = False
    On Error GoTo Failed
    Dim tolerance As Double: tolerance = GeomMin(PRINCIPAL_EVENT_TOLERANCE, 0.125 * transition.PrincipalGap)
    Dim probe() As Double, probeLambda As Double, target As Double
    Dim departureGap As Double
    departureGap = transition.PrincipalGap ' Та же различимая ступень сохраняет локальную сторону перехода; допуск координаты не превышает восьмой части ступени.
    target = value - transition.incomingSign * departureGap
    If Not FollowPrincipalCoordinate(station, mAccepted, Lambda, target, tolerance, maxIterations, mAccepted, _
            PRINCIPAL_EVENT_RADIUS * transition.referenceIncrement, probe, probeLambda, projection, _
            forceAbsoluteTolerance, forceRelativeTolerance) Then
        If UsesMixedASDRecovery(mBaseLoad, mLoadDirection) Then
            TryPrincipalDepartureControl = TryPrincipalPlaneDeparture(transition, station, Lambda, maxIterations, _
                forceAbsoluteTolerance, forceRelativeTolerance, probe, probeLambda, projection, coordinate, movement, lambdaDirection)
            If TryPrincipalDepartureControl Then
                If Not IsMissing(linearizationField) Then linearizationField = probe
                linearizationLambda = probeLambda
            End If
        End If
        GoTo Finished
    End If
    SetControlledLoad probeLambda, load
    If Not Evaluate(probe, True, recordTrial:=False) Then GoTo Finished
    Dim forceTolerance As Double: forceTolerance = tolerance
    If forceAbsoluteTolerance > 0# Or forceRelativeTolerance > 0# Then _
        forceTolerance = EquilibriumTolerance(forceAbsoluteTolerance, forceRelativeTolerance)
    If EquilibriumNorm(load, probe) > forceTolerance Or Not GaugesVerified(forceTolerance) Then GoTo Finished
    Dim correction() As Double, nullDirection() As Double, row() As Double, prior() As Double, length As Double, i As Long
    If Not YieldDirections(station, probe, target, value, row, correction, nullDirection) Then GoTo Finished
    ReDim movement(1 To mDegreeCount)
    prior = mAccepted
    For i = 1 To mDegreeCount
        movement(i) = -transition.incomingSign * nullDirection(i)
        prior(i) = mAccepted(i) - movement(i)
    Next i
    If Not SelectSpatialDirectionControl(prior, mAccepted, movement, projection, coordinate, length) Then GoTo Finished
    For i = 1 To mDegreeCount: movement(i) = movement(i) / length: Next i
    lambdaDirection = -transition.incomingSign * nullDirection(mDegreeCount + 1) / length
    Dim mechanicalOrigin() As Double, alignment As Double
    transition.CopyOrigin mechanicalOrigin
    For i = 1 To mGaugeStart - 1: alignment = alignment + projection(i) * (mAccepted(i) - mechanicalOrigin(i)): Next i
    If alignment = 0# Then GoTo Finished
    If alignment < 0# Then
        For i = 1 To mDegreeCount: movement(i) = -movement(i): projection(i) = -projection(i): Next i
        lambdaDirection = -lambdaDirection: coordinate = -coordinate
    End If
    If Not IsMissing(linearizationField) Then linearizationField = probe
    linearizationLambda = probeLambda
    TryPrincipalDepartureControl = True
Finished:
    mControlActive = wasControlled
    Exit Function
Failed:
    Dim number As Long, source As String, reason As String
    number = Err.number: source = Err.source: reason = Err.description
    mControlActive = wasControlled
    If number <> 6 And number <> 11 Then Err.Raise number, source, reason
End Function

' Проверяет исходящее направление на локальной плоскости. Пробное поле используется только для прогноза.
Private Function TryPrincipalPlaneDeparture(ByVal transition As CCoupledPrincipalTransition, ByRef station As TYieldStation, _
        ByVal Lambda As Double, ByVal maxIterations As Long, ByVal absolute As Double, ByVal relative As Double, _
        ByRef field() As Double, ByRef reached As Double, ByRef projection() As Double, ByRef coordinate As Double, _
        ByRef movement() As Double, ByRef lambdaDirection As Double) As Boolean
    If absolute <= 0# Or relative <= 0# Then Exit Function
    Dim origin() As Double, accepted() As Double, change() As Double, seed() As Double, actual() As Double
    Dim offset() As Double, direction() As Double, width As Double, spacing As Double, distance As Double, radius As Double
    Dim j As Long, cut As Long, planned As Double, advance As Double
    Dim strain(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double
    Dim sideValue As Double, previousValue As Double
    transition.CopyOrigin origin: accepted = mAccepted
    offset = mBaseLoad: direction = mLoadDirection
    ReDim change(1 To mDegreeCount)
    For j = 1 To mGaugeStart - 1: change(j) = accepted(j) - origin(j): Next j
    If Not SelectSpatialDirectionControl(origin, accepted, change, projection, coordinate, spacing) Then Exit Function
    radius = 0.25 * transition.referenceIncrement
    width = GeomMin(radius, spacing)
    If width <= 0# Then Exit Function
    YieldStrain station.point, station.side, accepted, strain
    If Not ReadTransitionValue(station, strain, previousValue, gradient, False) Then Exit Function
    For cut = 0 To 3
        If WallTimeExpired Then Exit Function
        planned = width / (2# ^ cut)
        seed = accepted
        For j = 1 To mGaugeStart - 1: seed(j) = accepted(j) + planned * change(j) / spacing: Next j
        If TryGuidedEquilibrium(offset, direction, projection, coordinate + planned, Lambda, reached, seed, _
                planned, absolute, relative, GeomMin(maxIterations, 12), fullSectionCorrection:=True) Then
            CopyTrial field, actual
            distance = SpatialFieldDistance(accepted, field)
            advance = 0#
            For j = 1 To mGaugeStart - 1: advance = advance + projection(j) * (field(j) - accepted(j)): Next j
            YieldStrain station.point, station.side, field, strain
            If ReadTransitionValue(station, strain, sideValue, gradient, False) Then
                If distance <= radius And advance > 0# And sideValue * transition.incomingSign < 0# And _
                        (sideValue - previousValue) * transition.incomingSign <= 0# And GoverningMaterialUse(False) <= 1# Then
                    ReDim movement(1 To mDegreeCount)
                    For j = 1 To mGaugeStart - 1: movement(j) = (field(j) - accepted(j)) / distance: Next j
                    lambdaDirection = (reached - Lambda) / distance
                    TryPrincipalPlaneDeparture = SelectSpatialDirectionControl(accepted, field, movement, projection, coordinate, spacing)
                    If TryPrincipalPlaneDeparture Then coordinate = coordinate - spacing
                End If
            End If
            DiscardStep
            If TryPrincipalPlaneDeparture Then Exit Function
        End If
    Next cut
End Function

' Выбирает первое новое начало пластичности на положительной принятой секущей внутри локального радиуса.
' Уже пластически нагружаемые точки и разгрузочные пересечения не заменяют новое событие.
Private Function SelectYieldEventStation(ByRef previous() As Double, ByRef station As TYieldStation) As Boolean
    Dim ends() As Double, point As Long, side As Long, i As Long, candidate As TYieldStation
    Dim fraction As Double, nearest As Double: nearest = 1#
    ends = mAccepted
    For i = 1 To mGaugeStart - 1: ends(i) = mAccepted(i) + PRINCIPAL_EVENT_RADIUS * (mAccepted(i) - previous(i)): Next i
    For point = 1 To mPointCount
        For side = -1 To 1
            If ReadYieldCrossing(point, side, mAccepted, ends, candidate) Then
                If candidate.FromValue < -16# * YIELD_ROOT_TOLERANCE And candidate.ToValue > 0# Then
                    If LocateYieldCoordinate(candidate, mAccepted, ends, 0#, fraction) Then
                        If Not SelectYieldEventStation Or fraction < nearest Then
                            station = candidate: nearest = fraction: SelectYieldEventStation = True
                        End If
                    End If
                End If
            End If
        Next side
    Next point
End Function

' Строит только начальный прогноз по двум принятым полям; полученное поле ещё не считается равновесным.
Private Function YieldEventPrediction(ByRef previous() As Double, ByRef station As TYieldStation, ByRef field() As Double) As Boolean
    Dim ends() As Double, fraction As Double, i As Long
    ends = mAccepted
    For i = 1 To mGaugeStart - 1: ends(i) = mAccepted(i) + PRINCIPAL_EVENT_RADIUS * (mAccepted(i) - previous(i)): Next i
    If Not LocateYieldCoordinate(station, mAccepted, ends, 0#, fraction) Then Exit Function
    field = mAccepted
    For i = 1 To mGaugeStart - 1: field(i) = mAccepted(i) + fraction * (ends(i) - mAccepted(i)): Next i
    YieldEventPrediction = True
End Function

' Решает материальные уравнения общим адаптером: полный Ньютон CDP, доверительный резерв с полной силовой приёмкой ASD.
' Безразмерная строка исключённой координаты не подменяет отдельные проверки сил, связей и материального уровня.
Private Function FollowYieldEventCoordinate(ByRef station As TYieldStation, ByRef initial() As Double, _
        ByVal initialLambda As Double, ByVal target As Double, ByVal tolerance As Double, ByVal maxIterations As Long, _
        ByRef anchor() As Double, ByVal radius As Double, ByRef result() As Double, _
        ByRef resultLambda As Double, ByRef projection() As Double) As Boolean
    Dim remaining As Long: remaining = maxIterations - mIterations
    If remaining < 1 Or mHybridActive Or Not PrepareHybridScales() Then Exit Function
    Dim size As Long: size = mDegreeCount + 1
    ReDim mHybridSeed(1 To size)
    Dim i As Long
    For i = 1 To mDegreeCount: mHybridSeed(i) = initial(i): Next i
    mHybridSeed(size) = initialLambda: mHybridOriginRevision = mAcceptedRevision
    ActivateHybridContext
    On Error GoTo Failed
    Dim scalar As ICoupledScalarConstraint: Set scalar = CreateMaterialConstraint(station.point, station.side, station.principalIndex, target)
    If scalar Is Nothing Then GoTo Finished
    Dim zero() As Double: ReDim zero(1 To size)
    Dim projected As New CCoupledConstraintEquations, equations As ICoupledEquationSystem
    Dim forceAcceptance As ICoupledEquationAcceptance, mappedAcceptance As ICoupledEquationAcceptance
    If station.principalIndex > 0 Then
        mHybridAbsoluteTolerance = tolerance: mHybridRelativeTolerance = 0#
        Set forceAcceptance = Me
    End If
    projected.Initialize Me, scalar, zero, YIELD_ROOT_TOLERANCE, 16, forceAcceptance
    If station.principalIndex > 0 Then Set mappedAcceptance = projected
    Set equations = projected
    Dim solver As New CCoupledHybridSolver, solution() As Double, mapped() As Double, solved As Boolean
    Dim functionBudget As Long: functionBudget = CLng((2# * size + 1#) * (remaining + 1#) + remaining)
    Dim start() As Double, differenceStep As Double, attempt As Long, materialLabel As String
    materialLabel = "CDP"
    If station.principalIndex > 0 Then materialLabel = "ASD"
    start = zero: differenceStep = HYBRID_DIFFERENCE_STEP
    If mUseAssembledShearFace And station.principalIndex > 0 And target = 0# Then differenceStep = 0#
    Dim attemptFunctions As Long, trustRemaining As Long, trustFunctionBudget As Long
    Dim completeForce As Boolean, checkResidual() As Double, checkMatrix() As Double
    For attempt = 0 To 1
        solved = solver.TrySolve(equations, start, functionBudget, remaining, tolerance, 0.00000000001, 0.2, solution, _
            relativeDifferenceStep:=differenceStep, automaticScaling:=True, freshJacobian:=(station.principalIndex = 0), completeNewtonLineSearch:=(station.principalIndex = 0))
        mIterations = mIterations + solver.steps
        mHybridSteps = mHybridSteps + solver.steps: mHybridMatrices = mHybridMatrices + solver.JacobianCalls
        mHybridEvaluations = mHybridEvaluations + solver.FunctionCalls
        attemptFunctions = solver.FunctionCalls
        If station.principalIndex > 0 And solver.HasBestPoint And functionBudget > attemptFunctions Then
            completeForce = False: attemptFunctions = attemptFunctions + 1: mHybridEvaluations = mHybridEvaluations + 1
            If equations.TryEvaluate(solution, False, checkResidual, checkMatrix) Then _
                completeForce = mappedAcceptance.IsConverged(solution) And Abs(solution(projected.pivot)) <= tolerance
            trustRemaining = maxIterations - mIterations: trustFunctionBudget = functionBudget - attemptFunctions
            If Not completeForce And trustRemaining > 0 And trustFunctionBudget > 0 Then
                start = solution
                solved = solver.TrySolveLeastSquaresTrust(equations, start, trustFunctionBudget, trustRemaining, tolerance, solution, _
                    relativeDifferenceStep:=differenceStep, initialRadius:=0.2, acceptance:=mappedAcceptance)
                mIterations = mIterations + solver.steps
                mHybridSteps = mHybridSteps + solver.steps: mHybridMatrices = mHybridMatrices + solver.JacobianCalls
                mHybridEvaluations = mHybridEvaluations + solver.FunctionCalls: attemptFunctions = attemptFunctions + solver.FunctionCalls
                mMaterialEventDetails = mMaterialEventDetails & "; ASD: доверительная доводка полного силового баланса"
            End If
        End If
        mMaterialEventDetails = mMaterialEventDetails & "; " & materialLabel & " точка " & CStr(station.point) & ", станция " & CStr(station.side) & _
            ", цель " & CStr(target) & " МПа, шаг производных " & CStr(differenceStep) & ", остановка " & CStr(solver.StopCode) & _
            ", невязка " & CStr(solver.BestResidual) & " МПа"
        If solved Or Not solver.HasBestPoint Or attempt = 1 Then Exit For
        If solver.StopCode <> 3 And solver.StopCode <> 5 Then Exit For
        remaining = maxIterations - mIterations: functionBudget = functionBudget - attemptFunctions
        If remaining < 1 Or functionBudget < 1 Then Exit For
        start = solution: differenceStep = 0.1 * differenceStep ' После застоя уточняется только разностная матрица от той же истории; остаток общего бюджета сохраняется.
    Next attempt
    If Not solver.HasBestPoint Then GoTo Finished
    If Not projected.TryMap(solution, mapped) Then GoTo Finished
    Dim value As Double, gradient() As Double
    If Not scalar.TryEvaluate(mapped, True, value, gradient) Then GoTo Finished
    If Abs(value) > YIELD_ROOT_TOLERANCE Or Abs(solution(projected.pivot)) > tolerance Then GoTo Finished
    ReDim result(1 To mDegreeCount): ReDim projection(1 To mDegreeCount)
    For i = 1 To mDegreeCount: result(i) = mHybridSeed(i) + mHybridScales(i) * mapped(i): Next i
    resultLambda = mHybridSeed(size) + mHybridScales(size) * mapped(size)
    For i = 1 To mGaugeStart - 1: projection(i) = gradient(i) / (mHybridScales(i) * mReferenceModulus): Next i
    mHybridActive = False
    Dim load(1 To COMPONENT_COUNT) As Double
    SetControlledLoad resultLambda, load
    If resultLambda <= 0# Or SpatialFieldDistance(anchor, result) > radius Then GoTo Finished
    If Not Evaluate(result, False, recordTrial:=False) Then GoTo Finished
    TestRememberPrincipalEvent station, result, anchor, 2, target, resultLambda, target + value, _
        YIELD_ROOT_TOLERANCE, tolerance, EquilibriumNorm(load, result), radius
    If EquilibriumNorm(load, result) > tolerance Or Not GaugesVerified(tolerance) Then GoTo Finished
    FollowYieldEventCoordinate = True
Finished:
    mHybridActive = False
    Exit Function
Failed:
    Dim number As Long, source As String, reason As String
    number = Err.number: source = Err.source: reason = Err.description
    mHybridActive = False
    If number <> 6 And number <> 11 Then Err.Raise number, source, reason
End Function

' После принятия исходящего поля решает ещё одну локальную пробу от новой истории и берёт её секущую как ориентир.
' Ориентир привязан к принятой ревизии вызывающим контроллером и не является дополнительным принятым состоянием.
Private Function TryYieldEventDeparture(ByVal transition As CCoupledPrincipalTransition, ByVal Lambda As Double, _
        ByRef movement() As Double, ByRef lambdaDirection As Double, ByRef projection() As Double, ByRef coordinate As Double, _
        ByRef linearizationField As Variant, ByRef linearizationLambda As Double, ByVal maxIterations As Long) As Boolean
    Dim station As TYieldStation: station.point = transition.point: station.side = transition.side
    Dim strain(1 To COMPONENT_COUNT) As Double, unused(1 To COMPONENT_COUNT) As Double, value As Double
    YieldStrain station.point, station.side, mAccepted, strain
    If Not ReadTransitionValue(station, strain, value, unused, False) Then Exit Function
    Dim wasControlled As Boolean: wasControlled = mControlActive
    mControlActive = False
    On Error GoTo Failed
    Dim probe() As Double, probeLambda As Double, tolerance As Double, seed() As Double, incoming() As Double, incomingLambda As Double, degree As Long
    tolerance = GeomMin(YIELD_EVENT_TOLERANCE, 0.125 * transition.PrincipalGap)
    transition.CopyIncoming incoming, incomingLambda
    seed = mAccepted
    For degree = 1 To mDegreeCount: seed(degree) = mAccepted(degree) + mAccepted(degree) - incoming(degree): Next degree
    If Not FollowYieldEventCoordinate(station, seed, 2# * Lambda - incomingLambda, value - transition.incomingSign * transition.PrincipalGap, _
            tolerance, maxIterations, mAccepted, YIELD_EVENT_RADIUS * transition.referenceIncrement, _
            probe, probeLambda, projection) Then GoTo Finished
    Dim i As Long, length As Double, probeCoordinate As Double
    ReDim movement(1 To mDegreeCount)
    For i = 1 To mGaugeStart - 1: movement(i) = probe(i) - mAccepted(i): Next i
    If Not SelectSpatialDirectionControl(mAccepted, probe, movement, projection, probeCoordinate, length) Then GoTo Finished
    coordinate = 0#
    For i = 1 To mDegreeCount
        movement(i) = movement(i) / length
        coordinate = coordinate + projection(i) * mAccepted(i)
    Next i
    lambdaDirection = (probeLambda - Lambda) / length
    linearizationField = probe: linearizationLambda = probeLambda
    TryYieldEventDeparture = True
Finished:
    mControlActive = wasControlled
    Exit Function
Failed:
    Dim number As Long, source As String, reason As String
    number = Err.number: source = Err.source: reason = Err.description
    mControlActive = wasControlled
    If number <> 6 And number <> 11 Then Err.Raise number, source, reason
End Function


' Уточняет шесть силовых интегралов при малой невязке базиса, сохраняя H и кинематические связи.
' Существующий оптимизатор минимизирует изменение деформаций; каждая касательная и проба входят в общий бюджет.
Private Function TryEnvelopeResultantCorrection(ByVal equations As ICoupledEquationSystem, ByRef coordinates() As Double, _
        ByVal tolerance As Double, ByVal maximumSteps As Long, ByVal maximumCalls As Long, _
        ByRef usedSteps As Long, ByRef usedCalls As Long) As Boolean
    If usedSteps >= maximumSteps Or maximumCalls - usedCalls < 2 Then Exit Function
    Dim matrix() As Double, residual() As Double, field() As Double, load(1 To COMPONENT_COUNT) As Double, Lambda As Double
    Dim force() As Double, forceResidual() As Double, equality() As Double, equalityResidual() As Double, scales() As Double
    Dim physicalStrain() As Double, strain() As Double, correction() As Double, trial() As Double, unused() As Double
    Dim size As Long, i As Long, row As Long, norm As Double, maximum As Double, fraction As Double
    size = mDegreeCount + 1
    usedCalls = usedCalls + 1: mHybridEvaluations = mHybridEvaluations + 1: mHybridMatrices = mHybridMatrices + 1
    If Not equations.TryEvaluate(coordinates, True, residual, matrix) Then Exit Function
    ReadEquationField coordinates, field, Lambda: SetControlledLoad Lambda, load
    For i = 1 To size: norm = GeomMax(norm, Abs(residual(i))): Next i
    norm = GeomMax(norm, mSection.ResultantResidualNorm(mTrialResultants, load))
    If norm > SMALL_STRAIN_MAX_NORM * tolerance Then Exit Function
    If Not PrepareSmallStrainSystem(matrix, residual, load, tolerance, force, forceResidual, equality, equalityResidual, scales) Then Exit Function
    mSection.CopySpatialStrainCoefficients SPATIAL_HALF_STEP, physicalStrain
    ReDim strain(1 To size, 1 To UBound(physicalStrain, 2))
    For row = 1 To UBound(strain, 2)
        For i = 1 To mDegreeCount
            strain(i, row) = physicalStrain(i, row) * mHybridScales(i) / scales(i)
        Next i
    Next row
    usedSteps = usedSteps + 1: mIterations = mIterations + 1: mHybridSteps = mHybridSteps + 1
    Dim optimizer As New CCoupledStepOptimizer
    If Not optimizer.TryMinimizeStrain(force, forceResidual, equality, equalityResidual, strain, _
            SMALL_STRAIN_RADIUS * norm, SMALL_STRAIN_FORCE_FRACTION * tolerance, correction, mWallBudget) Then Exit Function
    ReDim trial(1 To size)
    fraction = 1#
    Do While fraction >= 0.125 And usedCalls < maximumCalls
        For i = 1 To size: trial(i) = coordinates(i) + fraction * correction(i) / scales(i): Next i
        usedCalls = usedCalls + 1: mHybridEvaluations = mHybridEvaluations + 1
        If equations.TryEvaluate(trial, False, residual, unused) Then
            ReadEquationField trial, field, Lambda: SetControlledLoad Lambda, load
            maximum = mSection.ResultantResidualNorm(mTrialResultants, load)
            For i = 1 To size: maximum = GeomMax(maximum, Abs(residual(i))): Next i
            mLastNorm = maximum
            If maximum <= tolerance Then
                coordinates = trial: TryEnvelopeResultantCorrection = True
                mEnvelopeDetails = mEnvelopeDetails & "; силовые интегралы и H уточнены малой деформационной поправкой, невязка " & CStr(maximum) & " МПа"
                Exit Function
            End If
        End If
        fraction = fraction * 0.5
    Loop
End Function


' Выбирает растущую осевую деформацию фактически пластически нагружаемого стержня ASD.
' Проверяет три независимые станции; проекция использует фактическое направление стержня и не принимает материальную историю.
Friend Function SelectPlasticSteelControl(ByRef projection() As Double, ByRef coordinate As Double, _
        ByRef spacing As Double, ByRef name As String) As Boolean
    If Not HasPrincipalBoundaries Or Not mCandidateReady Then Exit Function
    If Not TypeOf mResponse Is CCoupledReinforcedResponse Or Not TypeOf mPlusResponse Is CCoupledReinforcedResponse Or _
            Not TypeOf mMinusResponse Is CCoupledReinforcedResponse Then Exit Function
    Dim response(-1 To 1) As CCoupledReinforcedResponse
    Set response(0) = mResponse: Set response(1) = mPlusResponse: Set response(-1) = mMinusResponse
    Dim point As Long, side As Long, component As Long, degree As Long, Branch As Long
    Dim strain(1 To 6) As Double, gradient(1 To 6) As Double, station(1 To 6) As Double
    Dim axialStrain As Double, axialStress As Double, axialTangent As Double, change As Double
    Dim candidate() As Double, best As Double, chosenPoint As Long, chosenSide As Long, orientation As Double
    For point = mSection.ConcretePointCount + 1 To mSection.pointCount
        mSection.PointStrain point, mCandidate, strain
        mSection.AxialGradientAtPoint point, mCandidate, gradient
        For side = -1 To 1
            For component = 1 To 6: station(component) = strain(component) + side * SPATIAL_HALF_STEP * gradient(component): Next component
            Branch = response(side).ReadSteelBranch(point, station, axialStrain, axialStress, axialTangent)
            If Branch <> 0 Then
                mSection.CopySteelStrainProjection point, candidate, side * SPATIAL_HALF_STEP
                change = 0#
                For degree = 1 To UBound(candidate): change = change + candidate(degree) * (mCandidate(degree) - mAccepted(degree)): Next degree
                If change * Branch > 0# And Abs(change) > best Then
                    best = Abs(change): chosenPoint = point: chosenSide = side: orientation = Sgn(change)
                End If
            End If
        Next side
    Next point
    If chosenPoint = 0 Then Exit Function
    mSection.CopySteelStrainProjection chosenPoint, candidate, chosenSide * SPATIAL_HALF_STEP
    ReDim projection(1 To mDegreeCount)
    coordinate = 0#: spacing = best
    For degree = 1 To UBound(candidate)
        projection(degree) = orientation * candidate(degree)
        coordinate = coordinate + projection(degree) * mCandidate(degree)
    Next degree
    name = "деформация пластически нагружаемой стали; точка " & CStr(chosenPoint) & "; станция " & CStr(chosenSide)
    SelectPlasticSteelControl = (coordinate + 0.5 * spacing > coordinate)
End Function

' Выбирает существующее точное линейное отображение ASD для любой ненулевой фиксированной проекции.
' Та же связь деформации, включая выбранную сталь на продольной станции, исключается до QR-резерва; физический остаток проверяется полностью.
Private Function HasASDGradientControl() As Boolean
    If Not HasPrincipalBoundaries Or Not mControlActive Then Exit Function
    Dim degree As Long, selected As Long
    For degree = 1 To mGaugeStart - 1
        If mControlProjection(degree) <> 0# Then

            selected = degree
        End If
    Next degree
    HasASDGradientControl = (selected <> 0)
End Function

' Ограничивает начальный переменный шаг ASD масштабом внешних уравнений E·HYBRID_STRAIN_SCALE, сохраняя выбранный луч нагрузок.
' Это численный масштаб уравнений, а не фактическая деформация элемента или новый предел материала; заданный начальный шаг остаётся верхней границей.
Friend Function InitialVariableIncrement(ByRef direction() As Double, ByVal requested As Double) As Double
    InitialVariableIncrement = requested
    If Not HasPrincipalBoundaries Or requested <= 0# Then Exit Function
    If LBound(direction) <> 1 Or UBound(direction) <> COMPONENT_COUNT Then Err.Raise 5, "CCoupledNewtonSolver", "Неверный размер направления начального переменного шага."
    Dim external() As Double, largest As Double, degree As Long
    mSection.LoadEquations direction(1), direction(2), direction(3), direction(4), direction(5), direction(6), external
    For degree = 1 To mGaugeStart - 1: largest = GeomMax(largest, Abs(external(degree))): Next degree
    If largest > 0# Then InitialVariableIncrement = GeomMin(requested, mReferenceModulus * HYBRID_STRAIN_SCALE / largest)
End Function

' Сопоставляет входящее пропорциональное и исходящее переменное нагружение в масштабе уравнений равновесия.
Friend Function TargetLoadTurnCosine(ByRef fixed() As Double, ByRef direction() As Double) As Double
    Dim incoming() As Double, outgoing() As Double, degree As Long
    mSection.LoadEquations fixed(1) + direction(1), fixed(2) + direction(2), fixed(3) + direction(3), _
        fixed(4) + direction(4), fixed(5) + direction(5), fixed(6) + direction(6), incoming
    mSection.LoadEquations direction(1), direction(2), direction(3), direction(4), direction(5), direction(6), outgoing
    Dim product As Double, incomingSquare As Double, outgoingSquare As Double
    For degree = 1 To mGaugeStart - 1
        product = product + incoming(degree) * outgoing(degree)
        incomingSquare = incomingSquare + incoming(degree) ^ 2
        outgoingSquare = outgoingSquare + outgoing(degree) ^ 2
    Next degree
    TargetLoadTurnCosine = 1#
    If incomingSquare > 0# And outgoingSquare > 0# Then _
        TargetLoadTurnCosine = product / (Sqr(incomingSquare) * Sqr(outgoingSquare))
End Function


' -------------------- ДЛЯ ТЕСТОВ --------------------
' Восстанавливает только исходную матрицу материального события на явно заданном принятом поле; историю не меняет.
Friend Function TestPreparePrincipalDirection(ByVal point As Long, ByVal side As Long, ByVal principal As Long, _
        ByVal Lambda As Double, ByRef field() As Double, ByRef info() As Double, ByRef correction() As Double, _
        ByRef matrix() As Double, ByRef residual() As Double, ByRef eventRow() As Double) As Boolean
    ResetSolveState
    mControlActive = False: mArcLoadProjection = 0#: mConsistentControl = False
    ReDim mControlProjection(1 To mDegreeCount)
    Dim base(1 To 6) As Double, direction(1 To 6) As Double, load(1 To 6) As Double
    direction(3) = 1000000#: ConfigureControlledLoad base, direction: SetControlledLoad Lambda, load
    If Not Evaluate(field, True, recordTrial:=False) Then Exit Function
    Dim station As TYieldStation, value As Double, unused() As Double
    station.point = point: station.side = side: station.principalIndex = principal
    If Not YieldDirections(station, field, 0#, value, eventRow, correction, unused) Then Exit Function
    ReDim info(1 To 6)
    info(1) = value: info(2) = Lambda: info(3) = EquilibriumNorm(load, field)
    info(4) = mSystem.MinimumPivot: info(5) = PRINCIPAL_EVENT_TOLERANCE: info(6) = mAcceptedRevision
    matrix = mMatrix: residual = mResidual: TestPreparePrincipalDirection = True
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает силовую невязку и все три станции от неизменной принятой истории; поле не принимается.
Friend Function TestReadPrincipalProbe(ByVal point As Long, ByVal side As Long, ByVal principal As Long, _
        ByRef field() As Double, ByVal Lambda As Double, ByRef origin() As Double, ByRef info() As Double, _
        ByRef residual() As Double, ByRef net() As Double) As Boolean
    Dim load(1 To 6) As Double: SetControlledLoad Lambda, load
    If Not Evaluate(field, False, recordTrial:=False) Then Exit Function
    residual = mResidual
    Dim station As TYieldStation, strain(1 To 6) As Double, gradient(1 To 6) As Double, value As Double
    station.point = point: station.side = side: station.principalIndex = principal
    YieldStrain point, side, field, strain
    If Not ReadTransitionValue(station, strain, value, gradient, False) Then Exit Function
    ReDim info(1 To 5)
    info(1) = Lambda: info(2) = value: info(3) = EquilibriumNorm(load, field)
    info(4) = SpatialFieldDistance(origin, field)
    Dim degree As Long
    For degree = mGaugeStart To mDegreeCount: info(5) = GeomMax(info(5), Abs(mResidual(degree) * mReferenceModulus)): Next degree
    ReDim net(1 To 3 * mPointCount * 6)
    Dim response As ICoupledPointResponse, position As Long, item As Long, component As Long, cursor As Long
    Dim stress(1 To 6) As Double, tangent(1 To 6, 1 To 6) As Double
    For position = -1 To 1
        Set response = YieldResponse(position)
        For item = 1 To mPointCount
            YieldStrain item, position, field, strain
            If response.EvaluatePoint(item, strain, stress, tangent, ctmStressOnly, False) <> sfcNone Then Exit Function
            For component = 1 To 6: cursor = cursor + 1: net(cursor) = stress(component): Next component
        Next item
    Next position
    TestReadPrincipalProbe = True
End Function








' Сохраняет независимую копию поля только после принятия всех материальных станций.
Private Sub RememberAcceptedHistory(ByRef field() As Double)
    Dim saved() As Double: saved = field
    mCommittedFields.Add saved
End Sub

' Проверяет все поля и длину текущего принятого пути в пределах одной подготовки решателя.
' Initialize и ResetHistory очищают разрешение; совпадения только конечного поля недостаточно.
Friend Function MatchesAcceptedHistory(ByVal history As Collection, ByVal lastField As Long) As Boolean
    On Error GoTo Mismatch
    If history Is Nothing Then Exit Function
    If mCommittedFields Is Nothing Then Exit Function
    If lastField < 0 Or lastField > history.count Then Exit Function
    If lastField <> mCommittedFields.count Then Exit Function
    Dim index As Long, degree As Long, expected() As Double, saved() As Double
    For index = 1 To lastField
        expected = history(index): saved = mCommittedFields(index)
        If LBound(expected) <> 1 Or UBound(expected) <> mDegreeCount Then Exit Function
        For degree = 1 To mDegreeCount
            If expected(degree) <> saved(degree) Then Exit Function
        Next degree
    Next index
    MatchesAcceptedHistory = True
    Exit Function
Mismatch:
    Err.Clear ' Непригодный путь проверяется штатным полным восстановлением с его исходной диагностикой.
End Function

' Возвращает материалы для чтения только для того же экземпляра операторов и всей принятой истории.
Friend Function TryUseAcceptedOutput(ByVal operators As CCoupledElasticState, ByVal history As Collection, _
        ByRef concrete As CCoupledConcreteResponse, ByRef reinforcement As CCoupledReinforcedResponse) As Boolean
    If Not (operators Is mSection) Or history Is Nothing Then Exit Function
    If Not (TypeOf mResponse Is CCoupledReinforcedResponse) Then Exit Function
    If Not MatchesAcceptedHistory(history, history.Count) Then Exit Function
    Dim candidate As CCoupledReinforcedResponse, candidateConcrete As CCoupledConcreteResponse
    Set candidate = mResponse: Set candidateConcrete = candidate.OutputConcrete
    If candidateConcrete Is Nothing Then Exit Function
    DiscardStep
    Set concrete = candidateConcrete: Set reinforcement = candidate
    TryUseAcceptedOutput = True
End Function

' Готовит материал для вывода: уже принятый точный путь не обновляется повторно.
' Метод не заменяет ReplayAcceptedFields при продолжении ветви; подготовленные операторы и модели неизменны в пределах вызова расчёта.
Friend Function EnsureAcceptedFields(ByVal history As Collection, ByVal lastField As Long) As Boolean
    If MatchesAcceptedHistory(history, lastField) Then
        DiscardStep
        mReplayReuseCount = mReplayReuseCount + 1
        EnsureAcceptedFields = True
    Else
        EnsureAcceptedFields = ReplayAcceptedFields(history, lastField)
    End If
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Включает прямое воспроизведение для независимой сверки снимка с полной историей.
Friend Sub TestSkipReplayCheckpoint(ByVal skip As Boolean)
    mTestSkipReplayCheckpoint = skip
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает число исключённых повторов пути без изменения рабочей диагностики.
Friend Property Get TestAcceptedReplayReuseCount() As Long
    TestAcceptedReplayReuseCount = mReplayReuseCount
End Property




' Подключает общий срок всей операции без изменения ньютоновских допусков или состояния материалов.
Friend Sub SetWallBudget(ByVal budget As CCoupledWallBudget)
    Set mWallBudget = budget
End Sub

' Возвращает срок операции для выделения дочерней пробы без изменения общего бюджета.
Friend Property Get WallBudget() As CCoupledWallBudget
    Set WallBudget = mWallBudget
End Property






' Подключает подсказки только при точном совпадении координат поля; принятые материалы не меняет.
Friend Sub SetFieldPredictor(ByVal predictor As CCoupledFieldPredictor)
    Set mFieldPredictor = Nothing
    If predictor Is Nothing Then Exit Sub
    If predictor.IsCompatible(mSection) Then Set mFieldPredictor = predictor
End Sub












' На трёх продольных станциях находит наибольшие отношения деформаций к активным ограничениям.
' Возвращает точку и вид определяющего ограничения и отдельно наибольшее использование стали.
Friend Sub ReadSpatialMaterialUtilization(ByRef material As Double, ByRef steel As Double, ByRef criticalPoint As Long, ByRef criticalKind As Long)
    RequireCandidate
    Dim kind As ECoupledPhysicalLimitKind
    material = GoverningMaterialUse(False, criticalPoint, kind, steel)
    criticalKind = CLng(kind)
End Sub

' Готовит физическую координату указанного механизма без изменения истории материалов.
' Знак предела стали относится к переданному полю; без него используется принятое поле.
Friend Function CreateFieldMaterialControl(ByVal point As Long, ByVal side As Long, _
        ByVal kind As ECoupledPhysicalLimitKind, Optional ByRef physicalField As Variant) As CCoupledFieldMaterialControl
    Dim response As CCoupledReinforcedResponse: Set response = ReinforcedResponseAtStation(side)
    If response Is Nothing Then Exit Function
    If point < 1 Or point > mPointCount Then Err.Raise 5, "CCoupledNewtonSolver", "Материальная точка находится вне подготовленного сечения."
    Dim limit As Double, strain As Double, control As New CCoupledFieldMaterialControl
    Select Case kind
        Case cplSteel
            If point <= mSection.ConcretePointCount Then Err.Raise 5, "CCoupledNewtonSolver", "Для ограничения стали выбрана бетонная точка."
            Dim materialField() As Double
            If IsMissing(physicalField) Then materialField = mAccepted Else materialField = physicalField
            If LBound(materialField) <> 1 Or UBound(materialField) <> mDegreeCount Then _
                Err.Raise 5, "CCoupledNewtonSolver", "Размер поля материальной координаты не совпадает с решателем."
            response.ReadSteelStrain mSection, point, materialField, strain, limit, side * SPATIAL_HALF_STEP
        Case cplConcreteCompression, cplConcreteTension
            limit = response.ConcreteStrainLimit(kind = cplConcreteCompression)
        Case Else
            Err.Raise 5, "CCoupledNewtonSolver", "Не задан вид физического ограничения материала."
    End Select
    If limit = 0# Then Exit Function
    control.Initialize Me, mSection, response, point, side, side * SPATIAL_HALF_STEP, kind, limit
    Set CreateFieldMaterialControl = control
End Function

' Выбирает определяющую точку, станцию и знак по принятым физическим ограничениям.
Friend Function CreateGoverningFieldControl() As CCoupledFieldMaterialControl
    Dim point As Long, side As Long, kind As ECoupledPhysicalLimitKind, use As Double
    use = GoverningMaterialUse(True, point, kind, criticalStation:=side)
    If point = 0 Or kind = cplNone Then Exit Function
    Set CreateGoverningFieldControl = CreateFieldMaterialControl(point, side, kind)
End Function

' Возвращает максимальное использование физического ограничения по всем станциям, участвующим в равновесии.
' Принятая история и пробная история читаются независимо. Для одномерной истории учитывается центральная станция.
Friend Function GoverningMaterialUse(ByVal accepted As Boolean, Optional ByRef criticalPoint As Long, _
        Optional ByRef criticalKind As ECoupledPhysicalLimitKind, Optional ByRef steel As Double, _
        Optional ByRef criticalStation As Long) As Double
    Dim extent As Long, station As Long, response As CCoupledReinforcedResponse, ratio As Double
    If mUseSpatialHistory Then extent = 1
    criticalPoint = 0: criticalKind = 0: steel = 0#: criticalStation = 0
    For station = -extent To extent
        Set response = YieldResponse(station)
        If accepted Then
            ratio = response.AcceptedMaterialUtilization
            steel = GeomMax(steel, response.AcceptedSteelUtilization)
        Else
            ratio = response.TrialMaterialUtilization
            steel = GeomMax(steel, response.TrialSteelUtilization)
        End If
        If ratio > GoverningMaterialUse Then
            GoverningMaterialUse = ratio: criticalStation = station
            If accepted Then
                criticalPoint = response.AcceptedMaterialPoint: criticalKind = response.AcceptedMaterialKind
            Else
                criticalPoint = response.TrialMaterialPoint: criticalKind = response.TrialMaterialKind
            End If
        End If
    Next station
End Function

' Максимум выбранной группы стали. При указании конкретного стержня сравниваются его три значения.
Friend Function AcceptedSteelControl(ByVal transverse As Boolean, ByRef point As Long, ByRef side As Long, _
        Optional ByVal requiredPoint As Long = 0) As Double
    Dim extent As Long, station As Long, candidate As Long, utilization As Double, strain As Double, limit As Double
    Dim response As CCoupledReinforcedResponse
    If mUseSpatialHistory Then extent = 1
    point = 0: side = 0
    For station = -extent To extent
        Set response = YieldResponse(station)
        If requiredPoint <> 0 Then
            candidate = requiredPoint
            response.ReadSteelStrain mSection, candidate, mAccepted, strain, limit, station * SPATIAL_HALF_STEP
            utilization = strain / limit
        ElseIf transverse Then
            candidate = response.AcceptedTransverseCriticalPoint: utilization = response.AcceptedTransverseSteelUtilization
        Else
            candidate = response.AcceptedLongitudinalPoint: utilization = response.AcceptedLongitudinalUtilization
        End If
        If candidate <> 0 And (point = 0 Or utilization > AcceptedSteelControl Or (utilization = AcceptedSteelControl And station = 0)) Then
            point = candidate: side = station: AcceptedSteelControl = utilization
        End If
    Next station
End Function

' Считывает деформацию, знаковый предел и фактическое напряжение из истории одной станции.
Friend Sub ReadAcceptedSteelAt(ByVal point As Long, ByVal side As Long, ByRef strain As Double, _
        ByRef limit As Double, ByRef stress As Double)
    Dim response As CCoupledReinforcedResponse: Set response = YieldResponse(side)
    response.ReadSteelStrain mSection, point, mAccepted, strain, limit, side * SPATIAL_HALF_STEP
    stress = response.AcceptedSteelStress(point)
End Sub

' Возвращает строку осевой деформации участка и знаковый предел на принятой станции.
Friend Sub ReadAcceptedSteelProjection(ByVal point As Long, ByVal side As Long, ByRef projection() As Double, _
        ByRef strain As Double, ByRef limit As Double)
    Dim response As CCoupledReinforcedResponse: Set response = YieldResponse(side)
    response.ReadSteelStrain mSection, point, mAccepted, strain, limit, side * SPATIAL_HALF_STEP
    mSection.CopySteelStrainProjection point, projection, side * SPATIAL_HALF_STEP
    ReDim Preserve projection(1 To mDegreeCount)
End Sub




' -------------------- ДЛЯ ТЕСТОВ --------------------
' Включает накопление независимых копий лучших полей гибридного резерва для одной замороженной пробы.
Friend Sub TestBeginHybridGateCapture()
    mTestHybridGateCapture = True: Set mTestHybridGateRecords = New Collection
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает копии диагностических пакетов; материал и численные координаты решателя не изменяются.
Friend Function TestCopyHybridGateRecords() As Collection
    Dim result As New Collection, item As Variant
    If mTestHybridGateRecords Is Nothing Then Err.Raise 5, "TestCopyHybridGateRecords", "Захват гибридной пробы не был включён."
    For Each item In mTestHybridGateRecords: result.Add item: Next item
    Set TestCopyHybridGateRecords = result
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет уже вычисленную лучшую пробу до восстановления отказа, без новых вызовов материала или принятия истории.
Private Sub TestRememberHybridGate(ByVal hybrid As CCoupledHybridSolver, ByRef field() As Double, ByRef load() As Double, _
        ByVal Lambda As Double, ByVal hybridTolerance As Double, ByVal physicalTolerance As Double, ByVal physicalNorm As Double)
    If Not mTestHybridGateCapture Then Exit Sub
    Dim gauge As Double, degree As Long
    For degree = mGaugeStart To mDegreeCount: gauge = GeomMax(gauge, Abs(mResidual(degree)) * mReferenceModulus): Next degree
    Dim item(0 To 4) As Variant
    item(0) = Array(Lambda, hybrid.BestResidual, hybridTolerance, physicalTolerance, physicalNorm, _
        mSection.ResultantResidualNorm(mTrialResultants, load), Abs(ControlResidual(field)), gauge, mAcceptedRevision, _
        hybrid.StopCode, hybrid.steps, hybrid.FunctionCalls)
    item(1) = field: item(2) = mResidual: item(3) = mTrialResultants: item(4) = load
    mTestHybridGateRecords.Add item
End Sub




' Проверяет все уравнения, шесть усилий, управляющую меру и связи непосредственно по последнему читающему отклику этой точки.
' Чтение поля не пересчитывает и не принимает материалы; текущий допуск использует фактически найденную нагрузку.
Private Function ICoupledEquationAcceptance_IsConverged(ByRef coordinates() As Double) As Boolean
    Dim field() As Double, Lambda As Double, load(1 To COMPONENT_COUNT) As Double, component As Long
    ReadEquationField coordinates, field, Lambda
    For component = 1 To COMPONENT_COUNT: load(component) = mBaseLoad(component) + Lambda * mLoadDirection(component): Next component
    Dim tolerance As Double: tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    If Not mNearArcHybrid Is Nothing Then
        If mNearArcIterationOffset + mNearArcHybrid.steps >= mNearArcStrictSteps Then _
            tolerance = EquilibriumTolerance(mNearArcAbsoluteTolerance, mNearArcRelativeTolerance)
    End If
    ICoupledEquationAcceptance_IsConverged = (EquilibriumNorm(load, field) <= tolerance And GaugesVerified(tolerance))
    If ICoupledEquationAcceptance_IsConverged And Not mScalarControl Is Nothing Then
        Dim scalarValue As Double, unused() As Double
        ICoupledEquationAcceptance_IsConverged = mScalarControl.TryEvaluate(coordinates, False, scalarValue, unused)
        If ICoupledEquationAcceptance_IsConverged Then _
            ICoupledEquationAcceptance_IsConverged = (Abs(scalarValue) <= mHybridAbsoluteTolerance)
    End If
End Function





' Передаёт причину прерывания без изменения текущего бюджета или принятых материалов.
Friend Property Get WallTimeExpired() As Boolean
    If Not mWallBudget Is Nothing Then WallTimeExpired = mWallBudget.IsExpired
End Property

' Прерывает текущую пробу до записи истории. Вызовы без расчётного срока проходят сразу.
Private Sub RequireWallTime()
    If Not mWallBudget Is Nothing Then mWallBudget.RequireAvailable
End Sub

' Передаёт фактический срок текущей расчётной операции для диагностики остановки.
Friend Property Get WallTimeLimitComment() As String
    If Not mWallBudget Is Nothing Then WallTimeLimitComment = mWallBudget.LimitComment
End Property






' Считает время отдельной операции с учётом перехода через полночь.
Private Function PerformanceElapsedSeconds(ByVal started As Double) As Double
    PerformanceElapsedSeconds = CDbl(Timer) - started
    If PerformanceElapsedSeconds < 0# Then PerformanceElapsedSeconds = PerformanceElapsedSeconds + 86400#
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает накопленные длительности этой секции; пересекающиеся категории нельзя складывать в общее время.
Friend Property Get TestPerformanceDetails() As String
    TestPerformanceDetails = "TEST_PROFILE: matrix_s=" & CStr(mTestProfileMatrixSeconds) & "; matrix_calls=" & CStr(mTestProfileMatrices) & _
        "; residual_s=" & CStr(mTestProfileResidualSeconds) & "; residual_calls=" & CStr(mTestProfileResiduals) & _
        "; replay_s=" & CStr(mTestProfileReplayAcceptedFieldsSeconds) & "; replay_calls=" & CStr(mTestProfileReplays) & _
        "; correction_s=" & CStr(mTestProfileSolveCorrectionSeconds) & "; uncertainty_s=" & CStr(mTestProfileTrialLambdaUncertaintySeconds) & _
        "; tangent_reused=" & CStr(mTestTangentReused) & "; tangent_fallbacks=" & CStr(mTestTangentFallbacks) & _
        "; replay_checkpoint_hits=" & CStr(mReplayCheckpointHits) & "; replay_checkpoint_fields=" & CStr(mReplayCheckpointFields) & _
        "; force_tangent_hits=" & CStr(mTestForceHits) & "; force_tangent_reads=" & CStr(mTestForceReads)
End Property





' Проверяет уже пересчитанный лучший кандидат после отказа строгой приёмки; новой материальной истории не создаёт.
' Дополнительный допуск задаётся вызывающим пространственным контроллером и действует только внутри текущей пробы.
Private Function TryPublishNearArcCandidate(ByRef field() As Double, ByVal Lambda As Double, _
        ByRef load() As Double, ByVal unresolved As Boolean, ByVal ResidualNorm As Double, ByVal details As String) As Boolean
    If mNearArcAbsoluteTolerance = 0# And mNearArcRelativeTolerance = 0# Then Exit Function
    If unresolved Or Lambda <= 0# Or Not HasASDGradientControl() Then Exit Function
    If mAcceptedRevision <> mHybridOriginRevision Then Exit Function
    Dim tolerance As Double: tolerance = EquilibriumTolerance(mNearArcAbsoluteTolerance, mNearArcRelativeTolerance)
    If ResidualNorm > tolerance Or Not GaugesVerified(tolerance) Then Exit Function
    mCandidate = field: PublishCandidate Lambda
    mNearArcRecoveryUsed = True
    mMeta.diagnosticDetails = mMeta.diagnosticDetails & "; близкая пространственная проба принята после строгого численного отказа" & _
        "; фактическая невязка, МПа: " & CStr(ResidualNorm) & "; дополнительный допуск, МПа: " & CStr(tolerance) & _
        " | Исходная численная проба: " & details
    TryPublishNearArcCandidate = True
End Function

' Показывает применение дополнительной приёмки в последней управляемой пробе; новая проба сбрасывает признак.
Friend Property Get NearArcRecoveryUsed() As Boolean
    NearArcRecoveryUsed = mNearArcRecoveryUsed
End Property









' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает фактическую личность выхода и текущие счётчики без материальной пробы и изменения владельца.
Friend Function TestPrincipalDepartureDiagnostic(ByVal transition As CCoupledPrincipalTransition, ByVal Lambda As Double) As String
    Dim ownerMatches As Boolean
    If Not transition Is Nothing And Not mPrincipalDeparture Is Nothing Then ownerMatches = (transition Is mPrincipalDeparture)
    TestPrincipalDepartureDiagnostic = "owner_matches=" & CStr(ownerMatches) & "; revision_matches=" & _
        CStr(mDepartureRevision = mAcceptedRevision) & "; lambda_matches=" & CStr(Lambda = mTrialLambda) & vbCrLf & DiagnosticSummary()
End Function



' -------------------- ДЛЯ ТЕСТОВ --------------------
' Включает запись непринятых материальных итераций; расчётные значения и история не изменяются.
Friend Sub TestBeginPrincipalEventCapture()
    Set mTestPrincipalEventRecords = New Collection
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает независимые записи состояний, скопированные в момент наблюдения.
Friend Function TestCopyPrincipalEventCapture() As Collection
    Set TestCopyPrincipalEventCapture = mTestPrincipalEventRecords
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет уже вычисленные величины без дополнительных материальных проб и принятия состояния.
Private Sub TestRememberPrincipalEvent(ByRef station As TYieldStation, ByRef field() As Double, _
        ByRef anchor() As Double, ByVal stage As Long, ByVal target As Double, ByVal Lambda As Double, _
        ByVal value As Double, ByVal eventTolerance As Double, ByVal forceTolerance As Double, _
        ByVal forceNorm As Double, ByVal radius As Double)
    If mTestPrincipalEventRecords Is Nothing Then Exit Sub
    Dim saved() As Double, origin() As Double, packet As Variant
    saved = field: origin = anchor
    packet = Array(stage, station.point, station.side, station.principalIndex, target, Lambda, value, _
        eventTolerance, forceTolerance, forceNorm, mIterations, mEvaluations, radius, mAcceptedRevision, mDegreeCount)
    mTestPrincipalEventRecords.Add Array(packet, saved, origin)
End Sub







' Проверяет направление изменения выбранного главного напряжения по фактической принятой секущей.
' Пересечение на обратной численной поправке не получает приоритет перед границами впереди механической ветви.
Private Function PrincipalStationApproachesSecant(ByRef previous() As Double, ByRef station As TYieldStation) As Boolean
    Dim movement() As Double, degree As Long
    ReDim movement(1 To mDegreeCount)
    For degree = 1 To mGaugeStart - 1: movement(degree) = mAccepted(degree) - previous(degree): Next degree
    Dim strain(1 To COMPONENT_COUNT) As Double, increment(1 To COMPONENT_COUNT) As Double
    Dim gradient(1 To COMPONENT_COUNT) As Double, value As Double, rate As Double
    YieldStrain station.point, station.side, mAccepted, strain
    YieldStrain station.point, station.side, movement, increment
    If Not ReadTransitionValue(station, strain, value, gradient) Then Exit Function
    For degree = 1 To COMPONENT_COUNT: rate = rate + gradient(degree) * increment(degree): Next degree
    PrincipalStationApproachesSecant = (value * rate < 0#)
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Копирует уже собранную управляемую систему и точный принятый префикс без новых материальных проб или принятия поля.
Friend Sub TestCopyControlledLinearization(ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByRef packet As Variant, ByRef projection() As Double, ByRef field() As Double, _
        ByRef flatMatrix() As Double, ByRef residual() As Double, ByRef prefix() As Double)
    RequireCandidate
    If Not mControlActive Then Err.Raise 5, "TestCopyControlledLinearization", "Для снимка нужен активный деформационный контроль."
    Dim matrix() As Double, size As Long, col As Long, row As Long, index As Long, count As Long
    size = mDegreeCount + 1: BuildControlledMatrix matrix, size, mCandidate
    ReDim flatMatrix(1 To size * size): ReDim residual(1 To size)
    For col = 1 To size
        For row = 1 To size
            index = index + 1: flatMatrix(index) = matrix(col, row) ' В матрице VBA первый индекс является столбцом.
        Next row
    Next col
    For row = 1 To mDegreeCount: residual(row) = mResidual(row): Next row
    residual(size) = ControlResidual(mCandidate)
    projection = mControlProjection: field = mCandidate
    count = mCommittedFields.Count
    ReDim prefix(1 To count * mDegreeCount)
    Dim accepted() As Double
    index = 0
    For col = 1 To count
        accepted = mCommittedFields(col)
        For row = 1 To mDegreeCount
            index = index + 1: prefix(index) = accepted(row)
        Next row
    Next col
    packet = Array(mDegreeCount, mGaugeStart, mReferenceModulus, mTrialLambda, _
        EquilibriumTolerance(absoluteTolerance, relativeTolerance), residual(size), mAcceptedRevision, _
        mArcLoadProjection, mTargetControl, absoluteTolerance, relativeTolerance, _
        Abs(CLng(mConsistentControl)), Abs(CLng(mRefinedControlTangent)), Abs(CLng(mEnvelopeControl)), count)
End Sub

' Подтверждает локальное равновесие пространственной пробы с допуском 0.000001 МПа по уравнениям и шести усилиям.
' Проверяет условие управления, кинематические связи и допустимость материалов на трёх станциях.
Friend Function SpatialPeakStrictState(ByRef baseLoad() As Double, ByRef direction() As Double, ByVal factor As Double, _
        ByRef row() As Double, ByVal target As Double) As Boolean
    RequireCandidate
    Dim load(1 To 6) As Double, i As Long, value As Double, material As Double, steel As Double, critical As Long, kind As Long
    For i = 1 To 6: load(i) = baseLoad(i) + factor * direction(i): Next i
    For i = 1 To mGaugeStart - 1: value = value + row(i) * mCandidate(i): Next i
    ReadSpatialMaterialUtilization material, steel, critical, kind
    SpatialPeakStrictState = EquilibriumNorm(load, mCandidate) <= 0.000001 And GaugesVerified(0.000001) And _
        Abs(value - target) * mReferenceModulus <= 0.000001 And material <= 1# And steel <= 1#
End Function

' Подготавливает управляющее уравнение для растянутого бетона и определяет начало трещинообразования.
Friend Sub PrepareMeanTensionEquation(ByVal concrete As CCoupledConcreteResponse, ByVal modulus As Double)
    Set mTensionEquation = New CCoupledASDMeanTension
    mTensionEquation.Initialize concrete, mSection
    mTensionEquation.ReadCrackingCoordinate modulus
End Sub

' Предоставляет уравнение для управления поиском по средней деформации растянутого бетона ASD.
Friend Property Get MeanTensionEquation() As CCoupledASDMeanTension
    Set MeanTensionEquation = mTensionEquation
End Property

' Масштабирует строку эквивалентной деформации относительно невязки и физического шага целевой координаты.
Friend Function MeanTensionRowScale(ByRef offset() As Double, ByRef direction() As Double, ByVal factor As Double, _
        ByVal increment As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double) As Double
    Dim load(1 To 6) As Double, external() As Double, maximum As Double, i As Long
    For i = 1 To 6: load(i) = offset(i) + factor * direction(i): Next i
    mSection.LoadEquations load(1), load(2), load(3), load(4), load(5), load(6), external
    For i = 1 To UBound(external): maximum = GeomMax(maximum, Abs(external(i))): Next i
    MeanTensionRowScale = GeomMax(1#, (absoluteTolerance + relativeTolerance * maximum) / (mReferenceModulus * 0.00025 * increment))
End Function

' Решает систему равновесия и знаковое уравнение активации от неизменной предыстории.
Private Function SolveTensionActivation(ByRef zero() As Double, ByRef solution() As Double, ByVal tolerance As Double, ByVal maxIterations As Long) As Boolean
    Dim x() As Double, r() As Double, jac() As Double, dx() As Double, y() As Double, rr() As Double, unused() As Double
    Dim size As Long, i As Long, it As Long, back As Long, base As Double, value As Double, alpha As Double
    Dim linear As New CCoupledLinearSystem
    x = zero: size = UBound(zero)
    Dim accepted() As Double, gradient() As Double, startResidual As Double, seedResidual As Double, ratio As Double
    ReDim accepted(1 To size)
    For i = 1 To size - 1
        accepted(i) = (mAccepted(i) - mHybridSeed(i)) / mHybridScales(i)
    Next i
    If mScalarControl.TryEvaluate(accepted, False, startResidual, gradient) Then
        If mScalarControl.TryEvaluate(zero, False, seedResidual, gradient) Then
            If Abs(seedResidual - startResidual) > 32# * 2.22044604925031E-16 * GeomMax(Abs(startResidual), Abs(seedResidual)) Then
                ratio = -startResidual / (seedResidual - startResidual)
                For i = 1 To size - 1: x(i) = accepted(i) * (1# - ratio): Next i
            End If
        End If
    End If
    For it = 1 To GeomMin(16, maxIterations)
        If WallTimeExpired Then Exit Function
        If Not ReadEquationSystem(x, True, r, jac, True, centeredProbe:=True) Then Exit Function
        base = 0#
        For i = 1 To size: base = GeomMax(base, Abs(r(i))): r(i) = -r(i): Next i
        If base <= tolerance Then solution = x: SolveTensionActivation = True: Exit Function
        If Not linear.Solve(jac, r, size) Then Exit Function
        dx = r: alpha = 1#
        For back = 0 To 8
            y = x
            For i = 1 To size: y(i) = x(i) + alpha * dx(i): Next i
            If ReadEquationSystem(y, False, rr, unused, False) Then
                value = 0#
                For i = 1 To size: value = GeomMax(value, Abs(rr(i))): Next i
                If value < base Then Exit For
            End If
            alpha = 0.5 * alpha
        Next back
        If back > 8 Then Exit Function
        x = y
    Next it
End Function

' Читает знаковое расстояние до растягивающей поверхности для одной точки при неизменной предыстории.
Friend Function ReadTensionDrive(ByRef field() As Double, ByVal point As Long, ByVal side As Long, _
        ByRef value As Double) As Boolean
    Dim strain(1 To COMPONENT_COUNT) As Double, unused(1 To COMPONENT_COUNT) As Double
    Dim response As CCoupledReinforcedResponse: Set response = ReinforcedResponseAtStation(side)
    If response Is Nothing Then Exit Function
    YieldStrain point, side, field, strain
    ReadTensionDrive = response.TryReadASDCompressionDrive(point, strain, value, unused, False, True)
End Function

' Ищет активацию на отрезке секущего прогноза по ненулевым весам и трём станциям.
Friend Function FindNextTensionActivation(ByRef predicted() As Double, ByRef point As Long, _
        ByRef side As Long, ByRef fraction As Double, ByRef candidates As Long) As Boolean
    Const noise As Double = 0.00000000000001421
    Dim i As Long, j As Long, station As Long, degree As Long, probe() As Double, tied As Boolean
    Dim x As Double, y As Double, area As Double, lo As Double, hi As Double, mid As Double
    Dim left As Double, right As Double, value As Double
    If Not mUseSpatialHistory Or UBound(predicted) <> mDegreeCount Then Exit Function
    point = 0: side = 0: candidates = 0: fraction = 2#: probe = predicted
    For i = 1 To mSection.ConcretePointCount
        mSection.point i, x, y, area
        If area > 0# Then
            For station = -1 To 1
                If Not ReadTensionDrive(mAccepted, i, station, left) Then Exit Function
                If Not ReadTensionDrive(predicted, i, station, right) Then Exit Function
                If left < -noise And right > noise Then
                    candidates = candidates + 1: lo = 0#: hi = 1#
                    For j = 1 To 32
                        mid = 0.5 * (lo + hi)
                        For degree = 1 To mDegreeCount
                            probe(degree) = mAccepted(degree) + mid * (predicted(degree) - mAccepted(degree))
                        Next degree
                        If Not ReadTensionDrive(probe, i, station, value) Then Exit Function
                        If value < 0# Then lo = mid Else hi = mid
                    Next j
                    If Abs(hi - fraction) <= 0.000000001 Then
                        tied = True
                    ElseIf hi < fraction Then
                        fraction = hi: side = station: point = i: tied = False
                    End If
                End If
            Next station
        End If
    Next i
    FindNextTensionActivation = point > 0 And Not tied
End Function

' Корректирует пробу на заданной плоскости или нелинейной материальной координате. Приёмка проверяет полное равновесие.
' Прогноз сокращения невязки относится к одной исходной пробе и позволяет продолжению уменьшить шаг.
' Положительный радиус относительно принятого поля ограничивает минимакс-поправки внутри локальной окрестности.
' Положительный trustOnlyCalls ограничивает доверительный этап прямоугольной поправки без перехода к минимаксу.
Friend Function TryGuidedEquilibrium(ByRef base() As Double, ByRef direction() As Double, _
        ByRef projection() As Double, ByVal coordinate As Double, ByVal guess As Double, _
        ByRef factor As Double, ByRef prediction() As Double, ByVal increment As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal maxIterations As Long, Optional ByVal constraint As ICoupledFieldConstraint, Optional ByVal checkSeed As Boolean = False, Optional ByVal refinedControl As Boolean = False, Optional ByVal fullSectionCorrection As Boolean = False, Optional ByVal useStrainMetric As Boolean = False, _
        Optional ByVal allowDifferenceTangent As Boolean = False, Optional ByVal scaledTrustRegion As Boolean = False, _
        Optional ByVal useShearChordCorrection As Boolean = False, Optional ByVal reuseMinimaxBasis As Boolean = False, _
        Optional ByVal loadProjection As Double = 0#, Optional ByVal forecastWideProbe As Boolean = False, _
        Optional ByVal acceptedFieldRadius As Double = 0#, Optional ByVal acceptedLambda As Double = 0#, _
        Optional ByVal affineFieldForecast As Boolean = False, Optional ByVal maximumFieldCalls As Long = 0, _
        Optional ByVal rectangularFieldCorrection As Boolean = False, Optional ByVal requireNondecreasingLoad As Boolean = False, _
        Optional ByVal balanceLinearPhase As Boolean = False, _
        Optional ByVal windowCorrector As CCoupledWindowCorrector = Nothing, Optional ByVal trustOnlyCalls As Long = 0, _
        Optional ByVal exactLinearPhase As Boolean = False, Optional ByVal exactMaterialPhase As Boolean = False, _
        Optional ByVal forecastCorrection As ECoupledForecastCorrection = cfcNone, _
        Optional ByVal quadraticPhaseShare As Double = 0#) As Boolean
    If mHybridActive Then Err.Raise 5, , "Внутренняя проба уже активна."
    If rectangularFieldCorrection Then
        If fullSectionCorrection Or checkSeed Or constraint Is Nothing Or acceptedFieldRadius <= 0# Or acceptedLambda <= 0# Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Прямоугольной полевой поправке нужны ограничение, положительный радиус и принятый множитель."
    End If
    If Not windowCorrector Is Nothing Then
        If Not rectangularFieldCorrection Or requireNondecreasingLoad Or loadProjection <> 0# Or _
                Not TypeOf constraint Is CCoupledFieldPhaseControl Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Оконной поправке нужны пространственная фаза и свободный множитель нагрузки."
    End If
    If trustOnlyCalls < 0 Or (trustOnlyCalls > 0 And _
            (Not rectangularFieldCorrection Or requireNondecreasingLoad Or Not windowCorrector Is Nothing)) Then _
        Err.Raise 5, , "Доверительная проба применяется к прямоугольной поправке со свободным множителем."
    If exactLinearPhase Then
        If trustOnlyCalls <= 0 Or Not TypeOf constraint Is CCoupledFieldPhaseControl Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Для точного исключения фазы нужна ограниченная доверительная проба на линейной плоскости."
    End If
    If quadraticPhaseShare < 0# Or (quadraticPhaseShare > 0# And Not exactLinearPhase) Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Квадратичная поправка требует точной линейной фазы."
    If exactMaterialPhase Then
        If exactLinearPhase Or trustOnlyCalls <= 0 Or Not TypeOf constraint Is CCoupledFieldMaterialControl Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Для фиксированной материальной фазы нужна ограниченная доверительная проба."
    End If
    If forecastCorrection <> cfcNone Then
        If exactLinearPhase Or exactMaterialPhase Or trustOnlyCalls <= 0 Or Not TypeOf constraint Is CCoupledFieldMaterialControl Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Для поправки прогноза нужны ограниченная проба и материальная цель."
    End If
    If loadProjection <> 0# Then
        If Not fullSectionCorrection Or useStrainMetric Or Not constraint Is Nothing Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Совместная дуга требует линейной плоскости полного корректора."
    End If
    If balanceLinearPhase Then
        If Not fullSectionCorrection Or Not useStrainMetric Or useShearChordCorrection Or _
                loadProjection <> 0# Or Not constraint Is Nothing Then _
            Err.Raise 5, "CCoupledNewtonSolver", "Исключение линейных неизвестных требует пространственной фазовой плоскости."
    End If
    ResetSolveState
    On Error GoTo Failed
    ConfigureControlledLoad base, direction
    mControlActive = True: mConsistentControl = False: mArcLoadProjection = loadProjection: mSpatialArcRadius = 0#
    mControlProjection = projection: mTargetControl = coordinate: Set mFieldConstraint = constraint
    If Not PrepareHybridScales() Then GoTo Finished
    Dim i As Long, field() As Double, solution() As Double, load(1 To 6) As Double
    ReDim mHybridSeed(1 To mDegreeCount + 1)
    For i = 1 To mDegreeCount: mHybridSeed(i) = prediction(i): Next i
    mHybridSeed(mDegreeCount + 1) = guess: mHybridOriginRevision = mAcceptedRevision
    mHybridAbsoluteTolerance = absoluteTolerance: mHybridRelativeTolerance = relativeTolerance
    ActivateHybridContext
    If fullSectionCorrection Then
        If useStrainMetric Then
            If useShearChordCorrection Then
                If Not TryShearChordCorrection(solution, maxIterations, increment) Then GoTo Finished
            Else
                If Not TryStrainMetricCorrection(solution, maxIterations, increment, balanceLinearPhase, acceptedFieldRadius) Then GoTo Finished
            End If
        Else
            If Not TryProjectedSectionCorrection(solution, maxIterations, increment, allowDifferenceTangent, scaledTrustRegion) Then GoTo Finished
        End If
    Else
        mCacheMaterialTrial = True
        If Not checkSeed And Not mFieldConstraint Is Nothing And acceptedFieldRadius > 0# And acceptedLambda > 0# Then
            If Not TryReducedFieldCorrection(increment, maxIterations, solution, acceptedFieldRadius, acceptedLambda, _
                    affineFieldForecast, maximumFieldCalls, rectangularFieldCorrection, requireNondecreasingLoad, _
                    windowCorrector, trustOnlyCalls, exactLinearPhase, exactMaterialPhase, forecastCorrection, quadraticPhaseShare) Then GoTo Finished
        Else
            If Not TryBoundedCompressionStep(increment, maxIterations, solution, 0, fieldRadius:=acceptedFieldRadius, _
                    centerRadiusAtAccepted:=(acceptedFieldRadius > 0#), checkSeed:=checkSeed, _
                    refinedControl:=refinedControl, reuseMinimaxBasis:=reuseMinimaxBasis, forecastWideProbe:=forecastWideProbe) Then GoTo Finished
        End If
    End If
    mCacheMaterialTrial = False
    ReadEquationField solution, field, factor
    If factor <= 0# Then GoTo Finished
    SetControlledLoad factor, load
    If Abs(ControlResidual(field)) > mHybridAbsoluteTolerance Then GoTo Finished
    Dim tolerance As Double: tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    If MatchesMaterialTrial(field, factor) Then
        If Not CompleteMaterialTrial(field) Then GoTo Finished
    Else
        If Not Evaluate(field, False) Then GoTo Finished
    End If
    If EquilibriumNorm(load, field) > tolerance Or Not GaugesVerified(tolerance) Then GoTo Finished
    mCandidate = field: PublishCandidate factor
    TryGuidedEquilibrium = True
Finished:
    mCacheMaterialTrial = False: mCompletionReady = False
    If TryGuidedEquilibrium And Not mFieldConstraint Is Nothing Then RetainFieldConstraintLinearization
    mHybridActive = False: Set mFieldConstraint = Nothing
    If Not TryGuidedEquilibrium Then RecordFailure sfcNumericalFailure, "Минимакс-поправка не подтвердила линейный шаг."
    Exit Function
Failed:
    Dim number As Long, origin As String, problem As String
    number = Err.Number: origin = Err.Source: problem = Err.Description
    mHybridActive = False: Set mFieldConstraint = Nothing
    mCacheMaterialTrial = False: mCompletionReady = False
    Err.Raise number, origin, problem
End Function

' Читает силовую невязку принятого поля с уже обновлённой историей.
' Граница равновесия та же, что при приёмке поля. Пробная история отбрасывается.
Friend Function AcceptedFieldNeedsBalance(ByRef offset() As Double, ByRef direction() As Double, ByVal factor As Double, _
        ByRef field() As Double, ByVal absolute As Double, ByVal relative As Double) As Boolean
    If WallTimeExpired Then Exit Function
    Dim load(1 To COMPONENT_COUNT) As Double
    ConfigureControlledLoad offset, direction
    SetControlledLoad factor, load
    If Evaluate(field, False) Then
        AcceptedFieldNeedsBalance = (EquilibriumNorm(load, field, includeControl:=False) > EquilibriumTolerance(absolute, relative))
    End If
    DiscardStep
End Function

' Проецирует распределённый рост координаты ASD в кинематически допустимую тензорную метрику.
Friend Function TryDistributedTensionDirection(ByRef previous() As Double, ByRef anchor() As Double, _
        ByRef movement() As Double, ByRef phase() As Double, _
        ByRef origin As Double, ByRef last As Double) As Boolean
    If Not mUseSpatialHistory Or WallTimeExpired Then Exit Function
    Dim physical As Long: physical = mGaugeStart - 1
    Dim forward() As Double, sample() As Double, gradient() As Double, projected() As Double
    Dim i As Long, j As Long, coefficient As Double, cross As Double, length As Double, unused As Double
    ReDim forward(1 To mDegreeCount), gradient(1 To mDegreeCount), movement(1 To mDegreeCount)
    last = SpatialFieldDistance(previous, anchor)
    If last <= 0# Then Exit Function
    sample = anchor
    For i = 1 To physical
        forward(i) = (anchor(i) - previous(i)) / last
        sample(i) = anchor(i) + 0.35 * (anchor(i) - previous(i))
    Next i
    If Not ReadDistributedTensionGradient(sample, gradient) Then Exit Function
    If Not PrepareDistributedFieldProjection(anchor, projected) Then Exit Function
    For j = 1 To UBound(projected, 2) - 1
        coefficient = 0#
        For i = 1 To physical: coefficient = coefficient + projected(i, j) * gradient(i): Next i
        For i = 1 To physical: movement(i) = movement(i) + coefficient * projected(i, j): Next i
    Next j
    For i = 1 To physical: cross = cross + gradient(i) * forward(i): Next i
    For i = 1 To physical: movement(i) = movement(i) - cross * forward(i): Next i
    length = ArcPhysicalSquare(movement, phase)
    If length <= 0# Then Exit Function
    length = Sqr(length)
    If length * last < 1E-14 Then Exit Function
    For i = 1 To physical: movement(i) = 0.7071067811865475 * (forward(i) + movement(i) / length): Next i
    TryDistributedTensionDirection = SelectSpatialDirectionControl(previous, anchor, movement, phase, origin, unused)
End Function

' Суммирует производные из активных участков в пробном поле; принятая история не изменяется.
Private Function ReadDistributedTensionGradient(ByRef field() As Double, _
        ByRef gradient() As Double) As Boolean
    Dim side As Long, point As Long, component As Long, limits As Long
    Dim response As CCoupledReinforcedResponse, concrete As CCoupledConcreteResponse
    Dim x As Double, y As Double, area As Double, current As Double, lower As Double, upper As Double
    Dim past As Double, unusedCompression As Double, gain As Double, weight As Double
    Dim strain(1 To 6) As Double, derivative(1 To 6) As Double
    Dim active As Boolean
    For side = -1 To 1
        Set response = ReinforcedResponseAtStation(side)
        If response Is Nothing Then Exit Function
        Set concrete = response.OutputConcrete
        If concrete Is Nothing Then Exit Function
        If Not concrete.SupportsASDCompressionDrive Then Exit Function
        For point = 1 To mSection.ConcretePointCount
            mSection.point point, x, y, area
            If area > 0# Then
                If Not concrete.TryReadAcceptedASDStrains(point, past, unusedCompression) Then Exit Function
                YieldStrain point, side, field, strain
                If Not concrete.TryReadASDBackboneCoordinate(point, strain, False, current, derivative, _
                    lower, upper, limits, needGradient:=False, readLimits:=False) Then Exit Function
                gain = current - past
                If gain > 0# Then
                    If Not concrete.TryReadASDBackboneCoordinate(point, strain, False, current, derivative, _
                        lower, upper, limits, needGradient:=True, readLimits:=False) Then Exit Function
                    weight = area * gain
                    For component = 1 To 6: derivative(component) = weight * derivative(component): Next component
                    mSection.AddStationStrainGradient point, side * SPATIAL_HALF_STEP, derivative, gradient
                    active = True
                End If
            End If
        Next point
    Next side
    ReadDistributedTensionGradient = active
End Function

' Подготавливает кинематическое ядро. Масштабная версия задаёт координаты поправки по коэффициентам деформаций.
Private Function PrepareDistributedFieldProjection(ByRef anchor() As Double, ByRef projection() As Double, _
        Optional ByVal strainScaled As Boolean = False) As Boolean
    Dim physical As Long: physical = mGaugeStart - 1
    Dim matrix() As Double, residual() As Double, zero() As Double, scales() As Double
    Dim i As Long, j As Long, basis As New CCoupledMinimaxBasis
    ReDim zero(1 To mDegreeCount), scales(1 To mDegreeCount)
    If strainScaled Then
        If Not PrepareHybridScales Then Exit Function
        scales = mHybridScales
    Else
        For i = 1 To physical: scales(i) = 1#: Next i
    End If
    mSection.StartEquations anchor, zero, residual, matrix, True
    PrepareSpatialArcMetric
    If Not basis.Prepare(physical, GAUGE_COUNT, matrix, mSpatialArcMetric, scales, scaleGaugeColumns:=strainScaled) Then Exit Function
    basis.CopyFieldLoadProjection 1#, projection
    If strainScaled Then
        For j = 1 To UBound(projection, 2) - 1
            For i = 1 To physical: projection(i, j) = projection(i, j) * scales(i): Next i
        Next j
    End If
    PrepareDistributedFieldProjection = True
End Function

' Корректирует поле в точной фазе и оставляет реакции связей в исходной минимаксной задаче.
Friend Function TryDistributedPhaseCorrection(ByRef offset() As Double, ByRef direction() As Double, _
        ByRef previous() As Double, ByRef anchor() As Double, ByRef phase() As Double, ByVal width As Double, _
        ByRef field() As Double, ByRef factor As Double, ByVal absolute As Double, ByVal relative As Double) As Boolean
    If Not mUseSpatialHistory Or width <= 0# Or WallTimeExpired Then Exit Function
    Dim physical As Long, n As Long, free As Long, size As Long, i As Long, j As Long, k As Long, stepIndex As Long
    physical = mGaugeStart - 1: n = mDegreeCount
    Dim chart() As Double, resultant() As Double, seedMotion() As Double, incoming() As Double
    If Not PrepareDistributedPhasePlane(anchor, phase, width, chart, free) Then Exit Function
    size = UBound(chart, 2): seedMotion = anchor
    For i = 1 To n: seedMotion(i) = anchor(i) - previous(i): Next i
    Dim coordinate As Double, length As Double
    If Not SelectSpatialDirectionControl(previous, anchor, seedMotion, incoming, coordinate, length) Then Exit Function
    mSection.CopyResultantResidualProjection resultant
    Dim residual() As Double, matrix() As Double, widths() As Double, planes() As Double, bounds(1 To 2) As Double
    Dim load(1 To 6) As Double, trial() As Double, correction() As Double, measure() As Double, dual() As Double
    Dim initial As Double, observed As Double, tolerance As Double, slope As Double, delta As Double, score As Double
    Dim used As Double, advanced As Double, radius As Double, trialFactor As Double, amount As Double, value As Double, rate As Double
    Dim best As Boolean, trust As Double, trialTime As Double, optimizer As CCoupledMinimaxStep
    ReDim widths(1 To size), planes(1 To size, 1 To 2), measure(1 To n), matrix(1 To size, 1 To physical + 6)
    ConfigureControlledLoad offset, direction
    mControlActive = False: mSpatialArcRadius = 0#: mArcLoadProjection = 0#: Set mFieldConstraint = Nothing
    trust = 0.2: trialTime = Timer
    For stepIndex = 1 To 48
        If WallTimeExpired Or PerformanceElapsedSeconds(trialTime) > 12# Or trust < 0.000001 Then Exit For
        If Not ReadDistributedPhaseResidual(field, factor, absolute, relative, resultant, True, residual, tolerance, initial) Then Exit For
        If initial <= 0.995 Then Exit For
        delta = 0.00001 * GeomMax(1#, Abs(factor))
        SetControlledLoad factor + delta, load: slope = EquilibriumTolerance(absolute, relative)
        SetControlledLoad factor - delta, load: slope = (slope - EquilibriumTolerance(absolute, relative)) / (2# * delta)
        SetControlledLoad factor, load
        For i = 1 To physical: measure(i) = field(i) - anchor(i): Next i
        radius = Sqr(ArcPhysicalSquare(measure, dual, True))
        If radius <= 0# Then Exit For
        advanced = 0#
        For i = 1 To physical: advanced = advanced + incoming(i) * measure(i): Next i
        bounds(1) = GeomMax(0#, 2# * width - radius): bounds(2) = GeomMax(0#, advanced - 0.5 * radius)
        For j = 1 To size
            widths(j) = -1#: planes(j, 1) = 0#: planes(j, 2) = 0#
            If j <= free Then
                widths(j) = trust
                For i = 1 To physical
                    rate = dual(i) * chart(i, j) / radius
                    planes(j, 1) = planes(j, 1) + rate
                    planes(j, 2) = planes(j, 2) + 0.5 * rate - incoming(i) * chart(i, j)
                Next i
            End If
            For i = 1 To physical
                If j <= free Then
                    value = 0#
                    For k = 1 To physical: value = value + mMatrix(k, i) * chart(k, j): Next k
                ElseIf j < size Then
                    value = mMatrix(physical + j - free, i)
                Else
                    value = -mDirectionEquations(i) - residual(i) * slope
                End If
                matrix(j, i) = value / tolerance
            Next i
            For k = 1 To 6
                value = 0#
                For i = 1 To physical
                    value = value + resultant(i, k) * matrix(j, i)
                Next i
                matrix(j, physical + k) = value
            Next k
        Next j
        Set optimizer = New CCoupledMinimaxStep
        best = False
        If optimizer.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, 2, correction, score) Then
            Dim cut As Long
            amount = 1#
            For cut = 0 To 6
                If WallTimeExpired Or PerformanceElapsedSeconds(trialTime) > 12# Then Exit For
                trial = field
                For i = 1 To physical
                    value = 0#
                    For j = 1 To free: value = value + chart(i, j) * correction(j): Next j
                    trial(i) = trial(i) + amount * value
                Next i
                For i = physical + 1 To n: trial(i) = trial(i) + amount * correction(free + i - physical): Next i
                trialFactor = factor + amount * correction(size)
                used = SpatialFieldDistance(anchor, trial)
                If trialFactor > 0# And used <= 2# * width Then
                    If SpatialIncrementAdvances(previous, anchor, trial, advanced, length) And advanced >= 0.5 * used Then
                        If ReadDistributedPhaseResidual(trial, trialFactor, absolute, relative, resultant, False, residual, tolerance, observed) Then
                            If observed < initial - 0.00000001 Then
                                field = trial: factor = trialFactor: best = True
                                If amount >= 0.5 Then trust = GeomMin(0.4, 1.35 * trust)
                                Exit For
                            End If
                        End If
                    End If
                End If
                amount = 0.5 * amount
            Next cut
        End If
        If Not best Then trust = 0.35 * trust
    Next stepIndex
    If WallTimeExpired Then Exit Function
    SetControlledLoad factor, load
    TryDistributedPhaseCorrection = TryCheckForceField(load, field, absolute, relative)
End Function

' Одним отражением исключает фазовую координату из ортонормированных допустимых приращений поля.
Private Function PrepareDistributedPhasePlane(ByRef anchor() As Double, ByRef phase() As Double, _
        ByVal width As Double, ByRef chart() As Double, ByRef free As Long) As Boolean
    Dim right() As Double, reflector() As Double, vector() As Double, magnitude As Double, denominator As Double
    Dim physical As Long, basisSize As Long, i As Long, j As Long
    If Not PrepareDistributedFieldProjection(anchor, right, strainScaled:=True) Then Exit Function
    physical = mGaugeStart - 1: basisSize = UBound(right, 2) - 1: free = basisSize - 1
    ReDim reflector(1 To basisSize), vector(1 To physical), chart(1 To physical, 1 To free + GAUGE_COUNT + 1)
    For j = 1 To basisSize
        For i = 1 To physical: reflector(j) = reflector(j) + phase(i) * right(i, j): Next i
        magnitude = magnitude + reflector(j) * reflector(j)
    Next j
    If magnitude <= 0# Then Exit Function
    magnitude = Sqr(magnitude)
    If reflector(1) < 0# Then magnitude = -magnitude
    reflector(1) = reflector(1) + magnitude
    denominator = magnitude * reflector(1)
    For j = 1 To basisSize
        For i = 1 To physical: vector(i) = vector(i) + reflector(j) * right(i, j): Next i
    Next j
    For j = 1 To free
        For i = 1 To physical: chart(i, j) = width * (right(i, j + 1) - reflector(j + 1) * vector(i) / denominator): Next i
    Next j
    PrepareDistributedPhasePlane = True
End Function

' Собирает те же силовые строки и норму на фактической пробной нагрузке без записи истории.
Private Function ReadDistributedPhaseResidual(ByRef field() As Double, ByVal factor As Double, _
        ByVal absolute As Double, ByVal relative As Double, ByRef resultant() As Double, ByVal tangent As Boolean, _
        ByRef residual() As Double, ByRef tolerance As Double, ByRef maximum As Double) As Boolean
    Dim load(1 To 6) As Double, physical As Long, i As Long, j As Long
    SetControlledLoad factor, load
    If Not Evaluate(field, tangent, recordTrial:=False, consistentBranch:=True, refinedBranch:=True, forceEquationsOnly:=True) Then Exit Function
    tolerance = EquilibriumTolerance(absolute, relative)
    physical = mGaugeStart - 1
    ReDim residual(1 To physical + 6)
    maximum = 0#
    For i = 1 To physical: residual(i) = mResidual(i) / tolerance: Next i
    For j = 1 To 6
        For i = 1 To physical: residual(physical + j) = residual(physical + j) + resultant(i, j) * residual(i): Next i
    Next j
    For i = 1 To UBound(residual): maximum = GeomMax(maximum, Abs(residual(i))): Next i
    ReadDistributedPhaseResidual = True
End Function

' Исправляет прогноз на точной линейной фазе и подбирает реакции связей по максимальной невязке.
' Подбор действует только внутри этого вызова. Переданное поле сохраняется как проба до проверки продолжением.
Friend Function TryFixedPhaseCorrection(ByRef offset() As Double, ByRef direction() As Double, ByRef phase() As Double, _
        ByVal target As Double, ByVal anchorFactor As Double, ByVal width As Double, ByRef seed() As Double, _
        ByVal guess As Double, ByRef reached As Double, ByVal absolute As Double, ByVal relative As Double, _
        ByVal iterations As Long, ByVal trustCalls As Long, Optional ByVal quadraticPhaseShare As Double = 0#) As Boolean
    Dim plane As New CCoupledFieldPhaseControl, recoveryWasEnabled As Boolean
    plane.Initialize phase, target
    recoveryWasEnabled = mRecoverPostPeakReactions
    On Error GoTo Failed
    mRecoverPostPeakReactions = True
    TryFixedPhaseCorrection = TryGuidedEquilibrium(offset, direction, phase, target, guess, reached, seed, width, _
        absolute, relative, iterations, constraint:=plane, refinedControl:=True, _
        acceptedFieldRadius:=width, acceptedLambda:=anchorFactor, rectangularFieldCorrection:=True, _
        maximumFieldCalls:=2 * trustCalls, trustOnlyCalls:=trustCalls, exactLinearPhase:=True, quadraticPhaseShare:=quadraticPhaseShare)
    mRecoverPostPeakReactions = recoveryWasEnabled
    Exit Function
Failed:
    Dim number As Long, source As String, description As String
    number = Err.number: source = Err.source: description = Err.description
    mRecoverPostPeakReactions = recoveryWasEnabled
    Err.Raise number, source, description
End Function

' Проверяет силы, связи и радиус последней читающей пробы; не пересчитывает отклик и не принимает материал.
Friend Function ReadProjectedEquilibriumBounds(ByRef coordinates() As Double, ByVal maximumRadius As Double, ByRef tolerance As Double) As Boolean
    If Not mHybridActive Or mAcceptedRevision <> mHybridOriginRevision Then Exit Function
    If WallTimeExpired Then Exit Function
    Dim field() As Double, factor As Double
    ReadEquationField coordinates, field, factor
    If factor <= 0# Then Exit Function
    If maximumRadius > 0# Then
        If SpatialFieldDistance(mAccepted, field) > maximumRadius Then Exit Function
    End If
    tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    If Not GaugesVerified(tolerance) Then Exit Function
    ReadProjectedEquilibriumBounds = LastResultantsWithinTolerance(factor, tolerance)
End Function

' Проверяет необходимое равновесие по тем же шести интегралам при новой нагрузке без повторного чтения материала.
Friend Function CanBalanceLastResultants(ByVal loadCoordinate As Double) As Boolean
    CanBalanceLastResultants = True ' Недоступную оценку передаём штатной проверке, включая проверку часов.
    If Not mHybridActive Or mAcceptedRevision <> mHybridOriginRevision Or mFixedForceEquations Then Exit Function
    If WallTimeExpired Then Exit Function
    Dim size As Long, factor As Double, loadStress As Double, degree As Long
    size = mDegreeCount + 1
    factor = mHybridSeed(size) + mHybridScales(size) * loadCoordinate
    If factor <= 0# Then Exit Function
    For degree = 1 To mGaugeStart - 1
        loadStress = GeomMax(loadStress, Abs(mBaseEquations(degree) + factor * mDirectionEquations(degree)))
    Next degree
    CanBalanceLastResultants = LastResultantsWithinTolerance(factor, mHybridAbsoluteTolerance + mHybridRelativeTolerance * loadStress)
End Function

' Сопоставляет сохранённые интегралы с усилиями текущего пути при заданном множителе.
Private Function LastResultantsWithinTolerance(ByVal factor As Double, ByVal tolerance As Double) As Boolean
    Dim load(1 To COMPONENT_COUNT) As Double, component As Long
    For component = 1 To COMPONENT_COUNT
        load(component) = mBaseLoad(component) + factor * mLoadDirection(component)
    Next component
    LastResultantsWithinTolerance = (mSection.ResultantResidualNorm(mTrialResultants, load) <= tolerance)
End Function

' Копирует физическую проекцию и градиент продвижения. Столбец нагрузки и реакции связей исключаются.
Friend Sub CopyPhaseWindowProjection(ByRef right() As Double, ByRef physical() As Double, ByRef forward() As Double)
    Dim column As Long, degree As Long, count As Long
    count = UBound(right, 2) - 1
    ReDim physical(1 To mGaugeStart - 1, 1 To count), forward(1 To count)
    For column = 1 To count
        For degree = 1 To mGaugeStart - 1
            physical(degree, column) = right(degree, column) * mHybridScales(degree)
            forward(column) = forward(column) + mControlProjection(degree) * physical(degree, column)
        Next degree
    Next column
End Sub

' Читает скалярное продвижение, длину и метрическую производную от принятого поля без оценки материалов.
Friend Function TryReadPhaseWindowMotion(ByVal system As CCoupledProjectedEquations, ByRef reduced() As Double, _
        ByRef advance As Double, ByRef length As Double, ByRef dual() As Double) As Boolean
    If Not mHybridActive Or WallTimeExpired Then Exit Function
    Dim mapped() As Double, field() As Double, motion() As Double, factor As Double, i As Long
    If Not system.TryMap(reduced, mapped) Then Exit Function
    ReadEquationField mapped, field, factor
    If factor <= 0# Then Exit Function
    ReDim motion(1 To mDegreeCount): advance = 0#
    For i = 1 To mGaugeStart - 1
        motion(i) = field(i) - mAccepted(i)
        advance = advance + mControlProjection(i) * motion(i)
    Next i
    length = Sqr(GeomMax(0#, ArcPhysicalSquare(motion, dual, True)))
    TryReadPhaseWindowMotion = True
End Function

' Переносит фиксированную плоскость на фактическую координату поля, найденного внутри окна.
Private Sub RetainPhaseWindowPosition(ByRef field() As Double)
    Dim phase As New CCoupledFieldPhaseControl, i As Long, coordinate As Double
    For i = 1 To UBound(field): coordinate = coordinate + mControlProjection(i) * field(i): Next i
    phase.Initialize mControlProjection, coordinate
    mTargetControl = coordinate: Set mFieldConstraint = phase
End Sub

' Готовит распределённую меру сжатия только для пространственного закона ASD.
Friend Function CreateDistributedCompression() As CCoupledDistributedCompression
    If Not mUseSpatialHistory Or Not HasPrincipalBoundaries Then Exit Function
    Dim material As New CCoupledDistributedCompression
    material.Initialize Me, mSection, ReinforcedResponseAtStation(-1), ReinforcedResponseAtStation(0), _
        ReinforcedResponseAtStation(1), SPATIAL_HALF_STEP
    Set CreateDistributedCompression = material
End Function

' Создаёт материальную координату по тем же операторам и станциям, что и уравнения равновесия.
Friend Function CreateMaterialArc() As CCoupledASDMaterialArc
    Dim arc As New CCoupledASDMaterialArc
    arc.Initialize mSection, ReinforcedResponseAtStation(-1), ReinforcedResponseAtStation(0), ReinforcedResponseAtStation(1), SPATIAL_HALF_STEP
    Set CreateMaterialArc = arc
End Function

' Устанавливает два материальных подшага для всех станций отдельного прогнозирующего решателя.
Friend Sub EnableGuideIntegration()
    Dim side As Long, station As CCoupledReinforcedResponse
    For side = -1 To 1
        Set station = ReinforcedResponseAtStation(side): station.EnableGuideIntegration
    Next side
End Sub

Private Function BracketPrincipalSeed(ByRef station As TYieldStation, ByRef first() As Double, _
        ByRef last() As Double, ByVal firstLambda As Double, ByVal lastLambda As Double, _
        ByVal target As Double, ByRef seed() As Double, ByRef seedLambda As Double) As Boolean
    Dim endpoint As TYieldStation: endpoint = station
    Dim strain(1 To COMPONENT_COUNT) As Double, unused() As Double, fraction As Double, i As Long
    YieldStrain endpoint.point, endpoint.side, first, strain
    If Not ReadTransitionValue(endpoint, strain, endpoint.FromValue, unused, False) Then Exit Function
    YieldStrain endpoint.point, endpoint.side, last, strain
    If Not ReadTransitionValue(endpoint, strain, endpoint.ToValue, unused, False) Then Exit Function
    If (endpoint.FromValue - target) * (endpoint.ToValue - target) > 0# Then Exit Function
    If Not LocateYieldCoordinate(endpoint, first, last, target, fraction) Then Exit Function
    seed = first
    For i = 1 To UBound(seed)
        seed(i) = first(i) + fraction * (last(i) - first(i))
    Next i
    seedLambda = firstLambda + fraction * (lastLambda - firstLambda)
    BracketPrincipalSeed = (seedLambda > 0#)
End Function

Friend Function CompressionTrialCrossesPrincipal() As Boolean
    If Not mCandidateReady Or Not HasPrincipalBoundaries Then Exit Function
    Dim station As TYieldStation
    CompressionTrialCrossesPrincipal = FirstYieldCrossing(mAccepted, mCandidate, station)
End Function

' Уточняет пробную вершину при неизменных материалах и выбранной мере сжатия.
' Геометрический радиус ограничивает поправку длиной последнего подтверждённого шага.
Friend Function TryPolishASDCompressionPeak(ByRef base() As Double, ByRef direction() As Double, _
        ByVal point As Long, ByVal side As Long, ByRef incoming() As Double, ByVal maximumLambda As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal maxIterations As Long, _
        ByRef factor As Double) As Boolean
    RequireCandidate
    Dim origin() As Double, best() As Double, trial() As Double, movement() As Double, projection() As Double, correction() As Double
    Dim phase As Double, spacing As Double, radius As Double, distance As Double, fraction As Double, advance As Double
    Dim target As Double, trialMeasure As Double, trialLambda As Double, checkedLambda As Double, unused As Double
    Dim norm As Double, nextNorm As Double, stepIndex As Long, cut As Long, degree As Long, improved As Boolean
    Dim load(1 To COMPONENT_COUNT) As Double
    origin = mCandidate: best = origin: movement = mAccepted
    For degree = 1 To mDegreeCount: movement(degree) = mAccepted(degree) - incoming(degree): Next degree
    If Not SelectSpatialDirectionControl(incoming, mAccepted, movement, projection, phase, spacing) Then Exit Function
    If Not ReadTrialCompressionControl(point, side, target) Then Exit Function
    radius = SpatialFieldDistance(mAccepted, origin)
    If radius <= 0# Or target <= 0# Then Exit Function
    SetControlledLoad factor, load: norm = EquilibriumNorm(load, best)
    For stepIndex = 1 To GeomMin(maxIterations, 12)
        If WallTimeExpired Or norm <= absoluteTolerance Then Exit For
        If Not PeakResidualDirection(point, side, target, correction, unused) Then Exit For
        trial = best
        For degree = 1 To mDegreeCount: trial(degree) = best(degree) + correction(degree): Next degree
        distance = SpatialFieldDistance(best, trial)
        fraction = 1#: If distance > radius Then fraction = radius / distance
        improved = False
        For cut = 0 To 11
            If WallTimeExpired Then Exit For
            advance = 0#
            For degree = 1 To mDegreeCount
                trial(degree) = best(degree) + fraction * correction(degree)
                advance = advance + projection(degree) * (trial(degree) - mAccepted(degree))
            Next degree
            trialLambda = factor + fraction * correction(mDegreeCount + 1)
            If trialLambda > 0# And trialLambda <= maximumLambda And advance > 0# Then
                If SpatialFieldDistance(origin, trial) <= radius Then
                    If TryASDCompressionDriveStep(base, direction, point, side, target, trialLambda, checkedLambda, _
                            absoluteTolerance, relativeTolerance, maxIterations, initialField:=trial, checkSeed:=True) Then
                        SetControlledLoad checkedLambda, load: nextNorm = EquilibriumNorm(load, mCandidate)
                        If nextNorm < norm And ReadTrialCompressionControl(point, side, trialMeasure) Then
                            If Abs(trialMeasure - target) * mReferenceModulus <= absoluteTolerance And GoverningMaterialUse(False) <= 1# Then
                                best = trial: factor = checkedLambda: norm = nextNorm: improved = True
                                Exit For
                            End If
                        End If
                    End If
                End If
            End If
            fraction = 0.5 * fraction
        Next cut
        If Not improved Then Exit For
    Next stepIndex
    If WallTimeExpired Then Exit Function
    ' Повторно готовим именно принятое пробное поле после последнего отброшенного подшага.
    TryPolishASDCompressionPeak = TryASDCompressionDriveStep(base, direction, point, side, target, factor, checkedLambda, _
        absoluteTolerance, relativeTolerance, maxIterations, initialField:=best, checkSeed:=True)
End Function

Friend Function PeakResidualDirection(ByVal point As Long, ByVal side As Long, ByVal target As Double, _
        ByRef correction() As Double, ByRef norm As Double) As Boolean
    RequireCandidate
    If Not mControlActive Or Not mUseSpatialHistory Then Exit Function
    If Not Evaluate(mCandidate, True, True, recordTrial:=False, consistentBranch:=mConsistentControl, _
            refinedBranch:=(mEnvelopeControl Or mRefinedControlTangent)) Then Exit Function
    Dim strain(1 To COMPONENT_COUNT) As Double, unused() As Double, measure As Double
    YieldStrain point, side, mCandidate, strain
    If Not TryReadASDCompressionDriveAtStation(point, side, strain, measure, unused, False) Then Exit Function
    Dim matrix() As Double, size As Long, i As Long, entry As Double
    size = mDegreeCount + 1
    norm = 0#
    BuildControlledMatrix matrix, size, mCandidate
    ReDim correction(1 To size)
    For i = 1 To mDegreeCount
        correction(i) = -mResidual(i)
        entry = Abs(correction(i))
        If i >= mGaugeStart Then entry = entry * mReferenceModulus
        norm = GeomMax(norm, entry)
    Next i
    correction(size) = -(measure - target) * mReferenceModulus
    norm = GeomMax(norm, Abs(correction(size)))
    PeakResidualDirection = mSystem.Solve(matrix, correction, size)
End Function

' Читает текущую меру сжатия пробного поля от принятой истории.
Friend Function ReadTrialCompressionControl(ByVal point As Long, ByVal side As Long, ByRef value As Double) As Boolean
    RequireCandidate
    ReadTrialCompressionControl = ReadFieldCompressionControl(mCandidate, point, side, value)
End Function

' Оценивает ошибку нагрузки на той же координате сжатия с учётом невязок всех шести усилий.
Friend Function CompressionPeakUncertainty(ByVal absoluteTolerance As Double, ByRef uncertainty As Double) As Boolean
    RequireCandidate
    Dim load(1 To COMPONENT_COUNT) As Double
    SetControlledLoad mTrialLambda, load
    If Not Evaluate(mCandidate, True, True, recordTrial:=False) Then Exit Function
    Dim floor As Double: floor = GeomMax(absoluteTolerance, EquilibriumNorm(load, mCandidate))
    CompressionPeakUncertainty = TryEstimateFromTrialEquations(floor, 0#, uncertainty)
End Function

' Читает текущую меру сжатия принятого поля для локализации пересечения ограничения.
Friend Function ReadAcceptedCompressionControl(ByVal point As Long, ByVal side As Long, ByRef value As Double) As Boolean
    ReadAcceptedCompressionControl = ReadFieldCompressionControl(mAccepted, point, side, value)
End Function

' Вычисляет текущую меру в заданной точке без изменения отклика или принятой истории.
Private Function ReadFieldCompressionControl(ByRef field() As Double, ByVal point As Long, ByVal side As Long, ByRef value As Double) As Boolean
    Dim strain(1 To COMPONENT_COUNT) As Double, gradient() As Double
    YieldStrain point, side, field, strain
    ReadFieldCompressionControl = TryReadASDCompressionDriveAtStation(point, side, strain, value, gradient, False)
End Function

' Оценивает погрешность множителя по строке обратной системы и остаткам в одинаковых единицах.
' Покомпонентная оценка сохраняет абсолютный допуск как нижнюю границу каждого остатка.
Private Function TryEstimateFromTrialEquations(ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByRef uncertainty As Double, Optional ByRef singular As Boolean = False, Optional ByVal componentwise As Boolean = False, _
        Optional ByVal signedMaterialWidth As Double = -1#, Optional ByVal resolutionThreshold As Double = -1#, _
        Optional ByRef resolutionLower As Double = -1#, Optional ByVal projectedAllowance As Double = -1#) As Boolean
    Dim matrix() As Double, weights() As Double, i As Long, j As Long, size As Long
    size = mDegreeCount + 1
    BuildControlledMatrix matrix, size, mCandidate
    For i = mGaugeStart To mDegreeCount
        For j = 1 To size: matrix(j, i) = matrix(j, i) * mReferenceModulus: Next j
    Next i
    Dim temp As Double
    For i = 1 To size
        For j = i + 1 To size
            temp = matrix(j, i): matrix(j, i) = matrix(i, j): matrix(i, j) = temp
        Next j
    Next i
    ReDim weights(1 To size)
    weights(size) = 1#
    Dim adjoint As New CCoupledLinearSystem
    If Not adjoint.Solve(matrix, weights, size) Then singular = True: Exit Function
    If signedMaterialWidth >= 0# Then
        TryEstimateFromTrialEquations = TrySignedEstimate(absoluteTolerance, signedMaterialWidth, weights, uncertainty, _
            resolutionThreshold, resolutionLower)
        Exit Function
    End If
    Dim norm As Double, residual As Double
    norm = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    For i = 1 To mDegreeCount
        residual = Abs(mResidual(i))
        If i >= mGaugeStart Then residual = residual * mReferenceModulus
        If residual > norm Then norm = residual
    Next i
    residual = Abs(ControlResidual(mCandidate))
    If mEnvelopeControl Then
        Dim coordinate As Double
        If Not mEnvelope.TryCoordinate(mCandidate, coordinate) Then Exit Function
        residual = Abs(coordinate - mEnvelopeTarget) * mEnvelope.RowScale
    End If
    If componentwise Then
        Dim controlRowResidual As Double: controlRowResidual = residual
        uncertainty = Abs(weights(size)) * GeomMax(absoluteTolerance, residual)
        For i = 1 To mDegreeCount
            residual = Abs(mResidual(i))
            If i >= mGaugeStart Then residual = residual * mReferenceModulus
            uncertainty = uncertainty + Abs(weights(i)) * GeomMax(absoluteTolerance, residual)
        Next i
        uncertainty = uncertainty + LAMBDA_BOUND_ROUNDOFF * (1# + Abs(mTrialLambda))
        If absoluteTolerance > 0# And projectedAllowance > 0# And uncertainty > projectedAllowance Then
            Dim projected As Double
            If TryCenteredResultantEstimate(absoluteTolerance, controlRowResidual, weights, projected) Then
                If projected <= projectedAllowance Then uncertainty = projected
            End If
        End If
        TryEstimateFromTrialEquations = True
        Exit Function
    End If
    If residual > norm Then norm = residual
    uncertainty = 0#
    For i = 1 To size: uncertainty = uncertainty + Abs(weights(i)): Next i
    uncertainty = uncertainty * norm + 0.000000000002 * (1# + Abs(mTrialLambda))
    TryEstimateFromTrialEquations = True
End Function

' Уточняет покомпонентную оценку той же касательной по исходному равновесию шести усилий.
Private Function TryCenteredResultantEstimate(ByVal floor As Double, ByVal controlRowResidual As Double, _
        ByRef weights() As Double, ByRef uncertainty As Double) As Boolean
    RequireWallTime
    Dim residual() As Double, projection() As Double, resultants(1 To COMPONENT_COUNT) As Double
    If Not ReadTerminalResultantResiduals(resultants, projection) Then Exit Function
    ReDim residual(1 To UBound(weights))
    Dim i As Long
    For i = 1 To mDegreeCount
        residual(i) = mResidual(i)
        If i >= mGaugeStart Then residual(i) = residual(i) * mReferenceModulus
    Next i
    residual(UBound(weights)) = controlRowResidual
    Dim evaluator As New CCoupledSignedTerminalBound
    If Not evaluator.TryCenteredUpper(floor, residual, weights, resultants, projection, uncertainty) Then Exit Function
    RequireWallTime
    uncertainty = uncertainty + LAMBDA_BOUND_ROUNDOFF * (1# + Abs(mTrialLambda))
    TryCenteredResultantEstimate = True
End Function

' Даёт проекцию слабых строк и непосредственно измеренные остатки усилий в одних единицах.
Private Function ReadTerminalResultantResiduals(ByRef resultants() As Double, ByRef projection() As Double) As Boolean
    Dim area As Double, length As Double, i As Long
    mSection.CopyResultantResidualProjection projection
    mSection.CopyResultantResidualScales area, length
    If area <= 0# Or length <= 0# Then Exit Function
    For i = 1 To COMPONENT_COUNT
        resultants(i) = (mTrialResultants(i) - (mBaseLoad(i) + mTrialLambda * mLoadDirection(i))) / area
        If i >= 2 And i <= 4 Then resultants(i) = resultants(i) / length
    Next i
    ReadTerminalResultantResiduals = True
End Function

' Передаёт шесть усилий и слабые строки одной касательной в компактную линейную проверку.
Private Function TrySignedEstimate(ByVal absoluteTolerance As Double, ByVal materialWidth As Double, _
        ByRef weights() As Double, ByRef uncertainty As Double, ByVal resolutionThreshold As Double, _
        ByRef resolutionLower As Double) As Boolean
    Dim residual() As Double, projection() As Double, resultants(1 To COMPONENT_COUNT) As Double
    Dim i As Long, lower As Double, upper As Double
    If Not ReadTerminalResultantResiduals(resultants, projection) Then Exit Function
    ReDim residual(1 To UBound(weights))
    For i = 1 To mDegreeCount
        residual(i) = mResidual(i)
        If i >= mGaugeStart Then residual(i) = residual(i) * mReferenceModulus
    Next i
    residual(UBound(weights)) = ControlResidual(mCandidate)
    Dim evaluator As New CCoupledSignedTerminalBound
    If Not evaluator.TryEvaluate(absoluteTolerance, residual, weights, resultants, projection, materialWidth, lower, upper) Then Exit Function
    uncertainty = GeomMax(Abs(lower), Abs(upper))
    If resolutionThreshold >= 0# And uncertainty > resolutionThreshold Then
        ' Одна дополнительная оптимизация использует уже собранную касательную и сопряжённую строку.
        If evaluator.TryResolutionFloor(absoluteTolerance, weights, projection, lower, upper) Then resolutionLower = lower
    End If
    TrySignedEstimate = True
End Function

Friend Function TryPeakSecantUncertainty(ByRef previous() As Double, ByRef current() As Double, _
        ByVal absoluteTolerance As Double, ByRef uncertainty As Double, _
        Optional ByRef originalUncertainty As Variant, Optional ByVal componentwise As Boolean = False) As Boolean
    RequireCandidate
    If Not mControlActive Or mSpatialArcRadius > 0# Or mArcLoadProjection <> 0# Then Exit Function
    If Not mFieldConstraint Is Nothing Then Exit Function
    Dim movement() As Double, phase() As Double, width As Double, coordinate As Double, i As Long
    ReDim movement(1 To mDegreeCount)
    For i = 1 To mGaugeStart - 1: movement(i) = current(i) - previous(i): Next i
    If Not SelectSpatialDirectionControl(previous, current, movement, phase, coordinate, width) Then Exit Function
    Dim reuse As Boolean
    If Not IsMissing(originalUncertainty) Then
        Dim estimate As Double
        originalUncertainty = -1#
        If Not TrialLambdaUncertainty(absoluteTolerance, 0#, estimate, componentwise:=componentwise) Then Exit Function
        originalUncertainty = estimate
        ' Разностный резерв нелинейной строки использует иной контекст сборки.
        reuse = Not mEnvelopeControl And mUseSpatialHistory
    End If
    Dim control() As Double, target As Double
    control = mControlProjection: target = mTargetControl
    mControlProjection = phase: mTargetControl = 0#
    For i = 1 To mGaugeStart - 1: mTargetControl = mTargetControl + phase(i) * mCandidate(i): Next i
    On Error GoTo Failed
    If reuse Then
        TryPeakSecantUncertainty = TryEstimateFromTrialEquations(absoluteTolerance, 0#, uncertainty, componentwise:=componentwise)
    Else
        TryPeakSecantUncertainty = TrialLambdaUncertainty(absoluteTolerance, 0#, uncertainty, componentwise:=componentwise)
    End If
    mControlProjection = control: mTargetControl = target
    Exit Function
Failed:
    Dim number As Long, origin As String, description As String
    number = Err.number: origin = Err.source: description = Err.description
    mControlProjection = control: mTargetControl = target
    Err.Raise number, origin, description
End Function

Private Function TryPrincipalPeakTrial(ByRef station As TYieldStation, ByRef origin() As Double, ByRef previous() As Double, _
        ByRef older() As Double, ByVal at As Double, ByVal last As Double, ByVal target As Double, ByVal radius As Double, _
        ByVal forceTolerance As Double, ByVal absoluteTolerance As Double, ByVal lambdaAllowance As Double, _
        ByVal maxIterations As Long, ByRef found As Double, ByRef uncertainty As Double, _
        Optional ByRef eventSeed As Variant, Optional ByVal eventLambda As Double = 0#) As Boolean
    If Not PrepareHybridScales() Then Exit Function
    Dim originalPhase As Double: originalPhase = mTargetControl
    Dim i As Long, field() As Double, solution() As Double, load(1 To COMPONENT_COUNT) As Double
    ReDim mHybridSeed(1 To mDegreeCount + 1)
    For i = 1 To mDegreeCount: mHybridSeed(i) = origin(i): Next i
    mHybridSeed(mDegreeCount + 1) = at: mHybridOriginRevision = mAcceptedRevision
    Dim seeded As Boolean: seeded = IsArray(eventSeed)
    If seeded Then
        For i = 1 To mDegreeCount: mHybridSeed(i) = eventSeed(i): Next i
        mHybridSeed(mDegreeCount + 1) = eventLambda
    End If
    mHybridAbsoluteTolerance = forceTolerance: mHybridRelativeTolerance = 0#
    ActivateHybridContext
    On Error GoTo Failed
    Set mScalarControl = CreateMaterialConstraint(station.point, station.side, station.principalIndex, target)
    If mScalarControl Is Nothing Then GoTo Finished
    If Not TryBoundedCompressionStep(radius, maxIterations, solution, 0, forceTolerance, PRINCIPAL_EVENT_TOLERANCE, radius, _
            checkSeed:=seeded) Then GoTo Finished
    ReadEquationField solution, field, found
    mHybridActive = False: Set mScalarControl = Nothing
    If found <= last Or Abs(found - at) >= lambdaAllowance Then GoTo Finished
    Dim advance As Double, reference As Double
    If Not SpatialIncrementAdvances(older, previous, field, advance, reference) Then GoTo Finished
    Dim strain(1 To COMPONENT_COUNT) As Double, unused(1 To COMPONENT_COUNT) As Double, value As Double
    YieldStrain station.point, station.side, field, strain
    If Not ReadTransitionValue(station, strain, value, unused, False) Then GoTo Finished
    If Abs(value - target) > PRINCIPAL_EVENT_TOLERANCE Then GoTo Finished
    If Not PublishPrincipalCandidate(field, found, mControlProjection, forceTolerance) Then GoTo Finished
    If GoverningMaterialUse(False) > 1# Then GoTo Finished
    If seeded Then
        If Not TryPrincipalPeakUncertainty(station, field, absoluteTolerance, uncertainty) Then GoTo Finished
    ElseIf Not TrialLambdaUncertainty(absoluteTolerance, 0#, uncertainty) Then
        GoTo Finished
    End If
    If uncertainty + Abs(found - at) > lambdaAllowance Then GoTo Finished
    mMeta.diagnosticDetails = DiagnosticSummary() & "; знаковое уточнение пика ASD, точка " & CStr(station.point) & _
        "; станция " & CStr(station.side) & "; координата " & CStr(station.principalIndex) & _
        "; напряжение, МПа " & CStr(value) & "; оценка lambda " & CStr(uncertainty)
    TryPrincipalPeakTrial = True
    Exit Function
Finished:
    mHybridActive = False: Set mScalarControl = Nothing
    mCandidateReady = False: mTargetControl = originalPhase
    Exit Function
Failed:
    Dim number As Long, source As String, description As String
    number = Err.number: source = Err.source: description = Err.description
    mHybridActive = False: Set mScalarControl = Nothing
    mCandidateReady = False: mTargetControl = originalPhase
    If number <> 6 And number <> 11 Then Err.Raise number, source, description
End Function

' Уточняет знак в окрестности вершины, включая переходы без смены знака на концах поправки.
Friend Function TryRefineASDPrincipalPeak(ByRef base() As Double, ByRef direction() As Double, _
        ByRef older() As Double, ByRef previous() As Double, ByRef origin() As Double, _
        ByVal last As Double, ByVal at As Double, ByVal lambdaAllowance As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal maxIterations As Long, ByRef found As Double, ByRef uncertainty As Double, _
        Optional ByVal preferredSign As Long = 0) As Boolean
    Dim correction() As Double, extent() As Double, radius As Double, fraction As Double
    If Not PreparePrincipalPeak(base, direction, older, previous, origin, last, at, lambdaAllowance, maxIterations, _
            correction, extent, radius, fraction) Then Exit Function
    Dim station As TYieldStation, offset As Double, face As Long, tolerance As Double
    If FirstYieldCrossing(origin, extent, station) Then
        If station.principalIndex > 0 Then
            offset = GeomMin(10# * PRINCIPAL_EVENT_TOLERANCE, 0.125 * GeomMax(Abs(station.FromValue), Abs(station.ToValue)))
            If offset > 2# * PRINCIPAL_EVENT_TOLERANCE Then
                tolerance = 0.1 * EquilibriumTolerance(absoluteTolerance, relativeTolerance)
                face = Sgn(station.FromValue)
                If preferredSign <> 0 Then face = Sgn(preferredSign)
                If TryPrincipalPeakTrial(station, origin, previous, older, at, last, face * offset, radius, _
                        tolerance, absoluteTolerance, lambdaAllowance, maxIterations, found, uncertainty) Then
                    TryRefineASDPrincipalPeak = True
                    Exit Function
                End If
                If preferredSign = 0 And Not WallTimeExpired Then
                    If TryPrincipalPeakTrial(station, origin, previous, older, at, last, -face * offset, radius, _
                            tolerance, absoluteTolerance, lambdaAllowance, maxIterations, found, uncertainty) Then
                        TryRefineASDPrincipalPeak = True
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    Dim originalError As Double
    TryRefineASDPrincipalPeak = TryInteriorPeakTrial(origin, previous, older, at, last, extent, correction, radius, fraction, _
        absoluteTolerance, relativeTolerance, lambdaAllowance, maxIterations, preferredSign, found, uncertainty, originalError)
End Function

' Уточняет исходный максимум через внутренние спектральные переходы и возвращает обе оценки его неопределённости.
Friend Function TryRefineASDInteriorPeak(ByRef base() As Double, ByRef direction() As Double, _
        ByRef older() As Double, ByRef previous() As Double, ByRef origin() As Double, _
        ByVal last As Double, ByVal at As Double, ByVal lambdaAllowance As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal maxIterations As Long, ByRef found As Double, ByRef uncertainty As Double, _
        ByRef originalError As Double) As Boolean
    Dim correction() As Double, extent() As Double, radius As Double, fraction As Double
    If Not PreparePrincipalPeak(base, direction, older, previous, origin, last, at, lambdaAllowance, maxIterations, _
            correction, extent, radius, fraction) Then Exit Function
    TryRefineASDInteriorPeak = TryInteriorPeakTrial(origin, previous, older, at, last, extent, correction, radius, fraction, _
        absoluteTolerance, relativeTolerance, lambdaAllowance, maxIterations, 0, found, uncertainty, originalError)
End Function

' Строит ограниченную пробную поправку на плоскости вершины по входящему плечу.
Private Function PreparePrincipalPeak(ByRef base() As Double, ByRef direction() As Double, _
        ByRef older() As Double, ByRef previous() As Double, ByRef origin() As Double, _
        ByVal last As Double, ByVal at As Double, ByVal lambdaAllowance As Double, ByVal maxIterations As Long, _
        ByRef correction() As Double, ByRef extent() As Double, ByRef radius As Double, ByRef fraction As Double) As Boolean
    If Not mUseSpatialHistory Or Not HasPrincipalBoundaries Or mHybridActive Then Exit Function
    If at <= last Or lambdaAllowance <= 0# Or maxIterations < 2 Or WallTimeExpired Then Exit Function
    radius = 0.5 * SpatialFieldDistance(previous, origin)
    If radius <= 0# Then Exit Function
    Dim phase() As Double, directionField() As Double, phaseTarget As Double, width As Double, i As Long
    ReDim directionField(1 To mDegreeCount)
    For i = 1 To mDegreeCount: directionField(i) = previous(i) - older(i): Next i
    If Not SelectSpatialDirectionControl(older, previous, directionField, phase, phaseTarget, width) Then Exit Function
    phaseTarget = 0#
    For i = 1 To mGaugeStart - 1: phaseTarget = phaseTarget + phase(i) * origin(i): Next i

    ResetSolveState
    ConfigureControlledLoad base, direction
    mControlActive = True: mSpatialArcRadius = 0#: mArcLoadProjection = 0#: mConsistentControl = False
    Set mFieldConstraint = Nothing
    mControlProjection = phase: mTargetControl = phaseTarget
    Dim load(1 To COMPONENT_COUNT) As Double
    SetControlledLoad at, load
    If Not Evaluate(origin, True, recordTrial:=False, consistentBranch:=True, refinedBranch:=True) Then Exit Function
    If Not SolveCorrection(origin, correction) Then Exit Function
    Dim updateSize As Double
    extent = origin
    For i = 1 To mDegreeCount: extent(i) = extent(i) + correction(i): Next i
    updateSize = SpatialFieldDistance(origin, extent)
    fraction = 1#
    If updateSize > radius Then
        fraction = radius / updateSize
        For i = 1 To mDegreeCount: extent(i) = origin(i) + correction(i) * fraction: Next i
    End If
    PreparePrincipalPeak = True
End Function

' Сверяет нули определителя со знаками главных напряжений по обе стороны каждого корня.
Private Sub CollectPeakSpectralEvents(ByRef origin() As Double, ByRef extent() As Double, ByRef events() As TPeakSpectralEvent)
    Dim point As Long, side As Long, component As Long, rootIndex As Long, count As Long, slot As Long, principal As Long
    Dim leftStrain(1 To COMPONENT_COUNT) As Double, rightStrain(1 To COMPONENT_COUNT) As Double
    Dim stress(1 To COMPONENT_COUNT) As Double, change(1 To COMPONENT_COUNT) As Double, roots(1 To 3) As Double
    Dim values(1 To COMPONENT_COUNT) As Double, left(1 To 3) As Double, right(1 To 3) As Double
    Dim lower As Double, upper As Double, trace As Double, intensity As Double
    Dim response As CCoupledReinforcedResponse
    For slot = 1 To PEAK_SPECTRAL_CANDIDATES: events(slot).fraction = 2#: Next slot
    For side = -1 To 1
        Set response = YieldResponse(side)
        For point = 1 To mPointCount
            If WallTimeExpired Then Exit Sub
            YieldStrain point, side, origin, leftStrain
            YieldStrain point, side, extent, rightStrain
            If response.TryReadASDEffectiveStress(point, leftStrain, stress) And _
                    response.TryReadASDEffectiveStress(point, rightStrain, change) Then
                For component = 1 To COMPONENT_COUNT: change(component) = change(component) - stress(component): Next component
                count = CoupledPrincipalRootFractions(stress, change, roots)
                For rootIndex = 1 To count
                    If roots(rootIndex) >= events(PEAK_SPECTRAL_CANDIDATES).fraction Then Exit For
                    lower = 0#: upper = 1#
                    If rootIndex > 1 Then lower = roots(rootIndex - 1)
                    If rootIndex < count Then upper = roots(rootIndex + 1)
                    lower = 0.5 * (lower + roots(rootIndex)): upper = 0.5 * (roots(rootIndex) + upper)
                    For component = 1 To COMPONENT_COUNT: values(component) = stress(component) + lower * change(component): Next component
                    CoupledStressInvariants values, trace, intensity, left(1), left(2), left(3)
                    For component = 1 To COMPONENT_COUNT: values(component) = stress(component) + upper * change(component): Next component
                    CoupledStressInvariants values, trace, intensity, right(1), right(2), right(3)
                    For principal = 1 To 3
                        If (left(principal) < 0#) <> (right(principal) < 0#) Then
                            slot = PEAK_SPECTRAL_CANDIDATES
                            If roots(rootIndex) >= events(slot).fraction Then Exit For
                            Do While slot > 1
                                If events(slot - 1).fraction <= roots(rootIndex) Then Exit Do
                                events(slot) = events(slot - 1): slot = slot - 1
                            Loop
                            With events(slot)
                                .fraction = roots(rootIndex): .lowerFraction = lower: .upperFraction = upper
                                .station.point = point: .station.side = side: .station.principalIndex = principal
                                .station.FromValue = left(principal): .station.ToValue = right(principal)
                            End With
                        End If
                    Next principal
                Next rootIndex
            End If
        Next point
    Next side
End Sub

' Оценивает чувствительность lambda на секущей выбранного главного напряжения.
Private Function TryPrincipalPeakUncertainty(ByRef station As TYieldStation, ByRef field() As Double, _
        ByVal tolerance As Double, ByRef uncertainty As Double, Optional ByVal reuseMatrix As Boolean = False) As Boolean
    Dim unit() As Double, strain(1 To COMPONENT_COUNT) As Double, gradient(1 To COMPONENT_COUNT) As Double
    Dim projection() As Double, saved() As Double, previousTarget As Double, target As Double, value As Double, i As Long, component As Long
    YieldStrain station.point, station.side, field, strain
    If Not ReadTransitionValue(station, strain, value, gradient) Then Exit Function
    ReDim unit(1 To mDegreeCount), projection(1 To mDegreeCount)
    For i = 1 To mGaugeStart - 1
        unit(i) = 1#
        YieldStrain station.point, station.side, unit, strain
        unit(i) = 0#
        For component = 1 To COMPONENT_COUNT: projection(i) = projection(i) + gradient(component) * strain(component): Next component
        projection(i) = projection(i) / mReferenceModulus
        target = target + projection(i) * field(i)
    Next i
    saved = mControlProjection: previousTarget = mTargetControl
    mControlProjection = projection: mTargetControl = target
    On Error GoTo Failed
    If reuseMatrix Then
        TryPrincipalPeakUncertainty = TryEstimateFromTrialEquations(tolerance, 0#, uncertainty, componentwise:=True)
    Else
        TryPrincipalPeakUncertainty = TrialLambdaUncertainty(tolerance, 0#, uncertainty, componentwise:=True)
    End If
    mControlProjection = saved: mTargetControl = previousTarget
    Exit Function
Failed:
    Dim number As Long, source As String, description As String
    number = Err.number: source = Err.source: description = Err.description
    mControlProjection = saved: mTargetControl = previousTarget
    Err.Raise number, source, description
End Function

' Сохраняет касательную и силовой остаток вершины для проверки после решения правого плеча.
Friend Function CapturePeakEquations(ByRef matrix() As Double, ByRef residual() As Double) As Boolean
    RequireCandidate
    If Not Evaluate(mCandidate, True, True, recordTrial:=False, consistentBranch:=mConsistentControl, _
            refinedBranch:=mRefinedControlTangent) Then Exit Function
    Dim dimension As Long, i As Long, j As Long
    dimension = mDegreeCount + 1
    BuildControlledMatrix matrix, dimension, mCandidate
    residual = mResidual
    For i = mGaugeStart To mDegreeCount
        residual(i) = residual(i) * mReferenceModulus
        For j = 1 To dimension: matrix(j, i) = matrix(j, i) * mReferenceModulus: Next j
    Next i
    CapturePeakEquations = True
End Function

' Оценивает погрешность вершины по сохранённой касательной и секущей двух плеч.
Friend Function TryEstimatePeakAtSecant(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef first() As Double, ByRef last() As Double, ByVal tolerance As Double, ByRef uncertainty As Double) As Boolean
    Dim movement() As Double, phase() As Double, coordinate As Double, width As Double, i As Long, j As Long
    movement = last
    For i = 1 To mDegreeCount: movement(i) = last(i) - first(i): Next i
    If Not SelectSpatialDirectionControl(first, last, movement, phase, coordinate, width) Then Exit Function
    Dim dimension As Long, transpose() As Double, dual() As Double
    dimension = mDegreeCount + 1
    ReDim transpose(1 To dimension, 1 To dimension), dual(1 To dimension)
    dual(dimension) = 1#
    For i = 1 To mDegreeCount
        For j = 1 To dimension: transpose(i, j) = matrix(j, i): Next j
        transpose(dimension, i) = phase(i) * mReferenceModulus
    Next i
    Dim system As New CCoupledLinearSystem
    If Not system.Solve(transpose, dual, dimension) Then Exit Function
    uncertainty = Abs(dual(dimension)) * tolerance
    For i = 1 To mDegreeCount
        uncertainty = uncertainty + Abs(dual(i)) * GeomMax(tolerance, Abs(residual(i)))
    Next i
    uncertainty = uncertainty + 0.000000000002
    TryEstimatePeakAtSecant = True
End Function

' Выбирает ближайшую спектральную область по оценке погрешности и решает полное равновесие около границы.
Private Function TryInteriorPeakTrial(ByRef origin() As Double, ByRef previous() As Double, ByRef older() As Double, _
        ByVal at As Double, ByVal last As Double, ByRef extent() As Double, ByRef correction() As Double, _
        ByVal radius As Double, ByVal correctionFraction As Double, ByVal absoluteTolerance As Double, _
        ByVal relativeTolerance As Double, ByVal allowance As Double, ByVal iterations As Long, ByVal requestedSign As Long, _
        ByRef found As Double, ByRef uncertainty As Double, ByRef originalError As Double) As Boolean
    If WallTimeExpired Then Exit Function
    originalError = 0#
    Dim events(1 To PEAK_SPECTRAL_CANDIDATES) As TPeakSpectralEvent
    CollectPeakSpectralEvents origin, extent, events
    If events(1).fraction >= 1# Or WallTimeExpired Then Exit Function
    Dim tolerance As Double: tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    If Not PublishPrincipalCandidate(origin, at, mControlProjection, tolerance) Then Exit Function
    Dim built As Boolean: built = Evaluate(origin, True, True, recordTrial:=False)
    Dim rank As Long, i As Long, estimate As Double, bestEstimate As Double
    If built Then
        bestEstimate = allowance
        For i = 1 To PEAK_SPECTRAL_CANDIDATES
            If events(i).fraction >= 1# Or WallTimeExpired Then Exit For
            If TryPrincipalPeakUncertainty(events(i).station, origin, absoluteTolerance, estimate, reuseMatrix:=True) Then
                If estimate > 0# And estimate < bestEstimate Then rank = i: bestEstimate = estimate
            End If
        Next i
    End If
    mCandidateReady = False
    If rank = 0 Or WallTimeExpired Then Exit Function

    Dim selectedEvent As TPeakSpectralEvent: selectedEvent = events(rank)
    Dim target As Double, face As Long, position As Double, adjustedPosition As Double
    face = requestedSign
    If face = 0 Then face = Sgn(selectedEvent.station.ToValue)
    If face = 0 Then Exit Function
    target = face * 10# * PRINCIPAL_EVENT_TOLERANCE
    position = selectedEvent.fraction
    If (selectedEvent.station.FromValue < target) <> (selectedEvent.station.ToValue < target) Then
        If LocateYieldCoordinate(selectedEvent.station, origin, extent, target, adjustedPosition, _
                selectedEvent.lowerFraction, selectedEvent.upperFraction, 0.1 * PRINCIPAL_EVENT_TOLERANCE) Then position = adjustedPosition
    End If
    Dim field() As Double, seed As Variant, seedLambda As Double
    field = origin
    For i = 1 To mDegreeCount: field(i) = origin(i) + position * (extent(i) - origin(i)): Next i
    seed = field: seedLambda = at + position * correctionFraction * correction(mDegreeCount + 1)
    If seedLambda <= 0# Then seedLambda = at
    If TryPrincipalPeakTrial(selectedEvent.station, origin, previous, older, at, last, target, radius, _
            tolerance, absoluteTolerance, allowance, iterations, found, uncertainty, eventSeed:=seed, eventLambda:=seedLambda) Then
        originalError = bestEstimate
        TryInteriorPeakTrial = True
    End If
End Function

' Разрешает резерв коррекции знаковой границы при полном поиске ASD.
Friend Sub EnableLocalPrincipalSeedRecovery()
    mAllowLocalPrincipalSeedRecovery = True
End Sub

' Повторная попытка начинает численное уточнение знаковой границы с равновесных полей.
Friend Sub UseAcceptedPrincipalSeeds()
    mUseAcceptedPrincipalSeeds = True
End Sub

' Выбирает секущий прогноз для первой попытки, учитывая вес точки при поиске первого пика.
Private Function UsePrincipalSecant(ByVal point As Long) As Boolean
    If mUseAcceptedPrincipalSeeds Then Exit Function
    If mTensionEquation Is Nothing Then UsePrincipalSecant = True: Exit Function
    Dim x As Double, y As Double, area As Double
    mSection.Point point, x, y, area
    UsePrincipalSecant = (area > 0#)
End Function

' Строит касательную пробу от восстановленного поля без обновления истории материалов.
Friend Function TryLinearGuidedPredictor(ByVal coordinate As Double, ByVal factor As Double, _
        ByRef field() As Double, ByRef estimate As Double) As Boolean
    RequireCandidate
    If Not mControlActive Or WallTimeExpired Then Exit Function
    Dim load(1 To COMPONENT_COUNT) As Double, change() As Double, i As Long
    SetControlledLoad factor, load
    field = mCandidate
    If Not Evaluate(field, True, recordTrial:=False, consistentBranch:=True, refinedBranch:=True) Then Exit Function
    Dim prior As Double: prior = mTargetControl
    On Error GoTo Failed
    mTargetControl = coordinate
    If SolveCorrectionCore(field, change) Then
        For i = 1 To mDegreeCount: field(i) = field(i) + change(i): Next i
        estimate = factor + change(mDegreeCount + 1)
        TryLinearGuidedPredictor = (estimate > 0#)
    End If
    mTargetControl = prior
    Exit Function
Failed:
    Dim number As Long, origin As String, description As String
    number = Err.Number: origin = Err.Source: description = Err.Description
    mTargetControl = prior
    Err.Raise number, origin, description
End Function

' Решает равновесие на заданной плоскости с шестью интегральными усилиями и доверительным радиусом.
Private Function TryProjectedSectionCorrection(ByRef solution() As Double, ByVal iterations As Long, ByVal width As Double, _
        Optional ByVal allowDifferenceTangent As Boolean = False, Optional ByVal scaledTrustRegion As Boolean = False) As Boolean
    Dim spectralOnly As Boolean: spectralOnly = UsesMixedASDRecovery(mBaseLoad, mLoadDirection)
    If allowDifferenceTangent Then spectralOnly = False
    Dim physical As Long, size As Long, count As Long, pivot As Long, i As Long, j As Long
    physical = mGaugeStart - 1: size = mDegreeCount + 1: count = mDegreeCount + COMPONENT_COUNT
    Dim plane() As Double, largest As Double, offset As Double
    ReDim plane(1 To size), solution(1 To size)
    offset = -mTargetControl
    For j = 1 To physical
        plane(j) = mControlProjection(j) * mHybridScales(j)
        offset = offset + mControlProjection(j) * mHybridSeed(j)
        If Abs(plane(j)) > largest Then pivot = j: largest = Abs(plane(j))
    Next j
    If mArcLoadProjection <> 0# Then
        plane(size) = mArcLoadProjection * mHybridScales(size)
        offset = offset + mArcLoadProjection * mHybridSeed(size)
        If Abs(plane(size)) > largest Then pivot = size
    End If
    If pivot = 0 Or width <= 0# Then Exit Function
    Dim area As Double, length As Double
    mSection.CopyResultantResidualScales area, length
    Dim radius As Double, ratio As Double, norm As Double, trialNorm As Double, predictedNorm As Double
    Dim centered() As Double, acceptedField() As Double, good As Boolean
    Dim residual() As Double, probe() As Double, changed() As Double, diagonal() As Double, row() As Double
    Dim matrix() As Double, plus() As Double, minus() As Double, movement() As Double, trial() As Double
    Dim pass As Long, cut As Long, adjust As Long, damping As Double, increment As Double, value As Double
    ReDim row(1 To count), diagonal(1 To size), matrix(1 To count, 1 To count)
    centered = mHybridSeed: ReDim Preserve centered(1 To mDegreeCount)
    Dim qr As New CCoupledHybridFactorization
    radius = 0#: norm = 0#
    Dim restoredRadius As Double, usedAnalytic As Boolean
    Dim acceptedScale() As Double, columnScale As Double, stepNorm As Double
    If scaledTrustRegion Then ReDim acceptedScale(1 To size)
    For pass = 1 To GeomMin(iterations + 6, 24)
        If WallTimeExpired Then Exit Function
        If pass = 1 Or Not scaledTrustRegion Then
            If Not ReadProjectedSectionEquations(solution, plane, pivot, offset, area, length, residual, good, acceptedField) Then Exit Function
            If good Then TryProjectedSectionCorrection = True: Exit Function
            norm = qr.VectorNorm(residual, 1, count)
        End If
        Dim tryAnalytic As Boolean
        tryAnalytic = (pass = 1 Or spectralOnly Or scaledTrustRegion)
RetryDifferences:
        usedAnalytic = False
        If tryAnalytic Then usedAnalytic = TryProjectedSectionTangent(solution, plane, pivot, residual, matrix, diagonal, qr, spectralOnly)
        If Not usedAnalytic Then
            If spectralOnly Then Exit Function ' Следующая пространственная проба меняет шаг без разностной сборки всей матрицы.
        For j = 1 To size
            If j <> pivot Then
                increment = 0.00002 * (1# + Abs(solution(j)))
                probe = solution: probe(j) = solution(j) + increment
                If Not ReadProjectedSectionEquations(probe, plane, pivot, offset, area, length, plus, good, acceptedField) Then Exit Function
                probe(j) = solution(j) - increment
                If Not ReadProjectedSectionEquations(probe, plane, pivot, offset, area, length, minus, good, acceptedField) Then Exit Function
                For i = 1 To count: row(i) = (plus(i) - minus(i)) / (2# * increment): Next i
                diagonal(j) = qr.VectorNorm(row, 1, count)
                If diagonal(j) <= 0# Then Exit Function
                For i = 1 To count: matrix(j, i) = row(i) / diagonal(j): Next i
            End If
        Next j
        End If
        If scaledTrustRegion Then
            ' Радиус имеет единый масштаб на всех поправках от принятой истории.
            For j = 1 To size
                If j <> pivot Then
                    columnScale = GeomMax(acceptedScale(j), diagonal(j))
                    For i = 1 To count: matrix(j, i) = matrix(j, i) * diagonal(j) / columnScale: Next i
                    diagonal(j) = columnScale: acceptedScale(j) = columnScale
                End If
            Next j
        End If
        qr.Factor matrix, residual, count, True
        If radius = 0# Then
            If scaledTrustRegion Then radius = 1# Else radius = GeomMax(norm, 0.00000001)
        End If
        restoredRadius = radius
        For cut = 0 To 7
            If WallTimeExpired Then Exit Function
            If Not qr.TryLeastSquaresRadius(radius, damping, movement, adjust) Then Exit Function
            changed = solution
            For j = 1 To size
                If j <> pivot Then changed(j) = solution(j) + movement(j) / diagonal(j)
            Next j
            If ReadProjectedSectionEquations(changed, plane, pivot, offset, area, length, trial, good, acceptedField) Then
                trialNorm = qr.VectorNorm(trial, 1, count)
                If SpatialFieldDistance(centered, acceptedField) <= 3# * width Then
                    If good Then solution = changed: TryProjectedSectionCorrection = True: Exit Function
                    If trialNorm < norm Then
                        For i = 1 To count
                            value = residual(i)
                            For j = 1 To size: value = value + matrix(j, i) * movement(j): Next j
                            row(i) = value
                        Next i
                        predictedNorm = qr.VectorNorm(row, 1, count)
                        solution = changed
                        If scaledTrustRegion Then
                            ratio = (norm - trialNorm) * (norm + trialNorm) / _
                                GeomMax((norm - predictedNorm) * (norm + predictedNorm), 0.000000000000000001)
                            stepNorm = qr.VectorNorm(movement, 1, size)
                            If ratio > 0.75 And stepNorm > 0.95 * radius Then radius = 2# * radius
                            If ratio < 0.25 Then radius = 0.25 * stepNorm
                            ' Точная невязка принятой пробы соответствует тем же координатам следующей итерации.
                            residual = trial: norm = trialNorm
                        Else
                            ratio = (norm - trialNorm) / GeomMax(norm - predictedNorm, 0.000000000001)
                            If ratio > 0.75 Then radius = 2# * radius
                            If ratio < 0.25 Then radius = 0.5 * radius
                        End If
                        Exit For
                    End If
                End If
            End If
            If scaledTrustRegion Then
                radius = 0.25 * qr.VectorNorm(movement, 1, size)
                If radius <= 0.000000000000000001 Then Exit Function
                If usedAnalytic And cut >= 5 And Not spectralOnly Then
                    tryAnalytic = False: radius = restoredRadius
                    GoTo RetryDifferences
                End If
            Else
                radius = 0.5 * radius
                If usedAnalytic And cut >= 2 Then
                    If spectralOnly Then Exit Function
                    tryAnalytic = False: radius = restoredRadius
                    GoTo RetryDifferences
                End If
            End If
        Next cut
        If cut > 7 Then Exit Function
    Next pass
End Function

' Отображает пробу на заданную плоскость и измеряет фактические силовые интегралы в масштабе МПа.
Private Function ReadProjectedSectionEquations(ByRef coordinates() As Double, ByRef plane() As Double, ByVal pivot As Long, _
        ByVal offset As Double, ByVal area As Double, ByVal length As Double, ByRef residual() As Double, _
        ByRef good As Boolean, ByRef field() As Double) As Boolean
    If WallTimeExpired Then Exit Function
    Dim v As Double, i As Long, raw() As Double, ignored() As Double, factor As Double, tolerance As Double
    v = offset
    For i = 1 To mGaugeStart - 1
        If i <> pivot Then v = v + plane(i) * coordinates(i)
    Next i
    If mArcLoadProjection <> 0# And pivot <> mDegreeCount + 1 Then _
        v = v + plane(mDegreeCount + 1) * coordinates(mDegreeCount + 1)
    coordinates(pivot) = -v / plane(pivot)
    ReadEquationField coordinates, field, factor
    If factor <= 0# Then Exit Function
    If Not ReadEquationSystem(coordinates, False, raw, ignored, True) Then Exit Function
    Dim load(1 To COMPONENT_COUNT) As Double
    ReDim residual(1 To mDegreeCount + COMPONENT_COUNT)
    For i = 1 To mDegreeCount: residual(i) = raw(i): Next i
    For i = 1 To COMPONENT_COUNT
        load(i) = mBaseLoad(i) + factor * mLoadDirection(i)
        residual(mDegreeCount + i) = (mTrialResultants(i) - load(i)) / area
        If i >= 2 And i <= 4 Then residual(mDegreeCount + i) = residual(mDegreeCount + i) / length
    Next i
    tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    good = (EquilibriumNorm(load, field) <= tolerance And GaugesVerified(tolerance))
    ReadProjectedSectionEquations = True
End Function

' Проецирует аналитическую касательную на ту же фиксированную плоскость и проверяет замыкание шести усилий.
Private Function TryProjectedSectionTangent(ByRef coordinates() As Double, ByRef plane() As Double, ByVal pivot As Long, _
        ByRef residual() As Double, ByRef matrix() As Double, ByRef diagonal() As Double, _
        ByVal qr As CCoupledHybridFactorization, ByVal spectralOnly As Boolean) As Boolean
    Dim tangent() As Double, raw() As Double, projection() As Double
    If Not ReadEquationSystem(coordinates, True, raw, tangent, Not spectralOnly, _
            centeredProbe:=Not spectralOnly) Then Exit Function
    mSection.CopyResultantResidualProjection projection
    Dim physical As Long, size As Long, rows As Long, i As Long, j As Long, k As Long, row() As Double
    Dim projected As Double, tolerance As Double, multiplier As Double
    physical = mGaugeStart - 1: size = mDegreeCount + 1: rows = mDegreeCount + COMPONENT_COUNT
    tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    For k = 1 To COMPONENT_COUNT
        projected = 0#
        For i = 1 To physical: projected = projected + projection(i, k) * raw(i): Next i
        If Abs(projected - residual(mDegreeCount + k)) > 0.001 * tolerance Then Exit Function
    Next k
    ReDim row(1 To rows)
    For j = 1 To size
        If j <> pivot Then
            multiplier = plane(j) / plane(pivot)
            For i = 1 To mDegreeCount: row(i) = tangent(j, i) - multiplier * tangent(pivot, i): Next i
            For k = 1 To COMPONENT_COUNT
                projected = 0#
                For i = 1 To physical: projected = projected + projection(i, k) * row(i): Next i
                row(mDegreeCount + k) = projected
            Next k
            diagonal(j) = qr.VectorNorm(row, 1, rows)
            If diagonal(j) <= 0# Then Exit Function
            For i = 1 To rows: matrix(j, i) = row(i) / diagonal(j): Next i
        End If
    Next j
    TryProjectedSectionTangent = True
End Function

' Указывает, что текущий экземпляр строит только опорную историю для другой квадратуры.
Friend Sub BuildCapacityGuide(Optional ByVal confirmFirstPeak As Boolean = False)
    mBuildCapacityGuide = True: mConfirmFirstGuidePeak = confirmFirstPeak
End Sub

' Подтверждение локальных максимумов опорной истории откладывается до решения на целевой квадратуре.
Friend Property Get BuildsCapacityGuide() As Boolean
    BuildsCapacityGuide = mBuildCapacityGuide
End Property

' Разрешает однократное повторение касательной в пределах одной принятой истории.
Friend Sub UseQuadratureGuideCorrector(Optional ByVal ordinaryTurn As Boolean = False)
    mReuseGuideTangent = True: mReuseOrdinaryTurnTangent = ordinaryTurn
End Sub

' Восстанавливает пробу по растягивающей координате. Приёмка использует полную силовую невязку.
Friend Function TryMeanTensionPowellCorrection(ByRef base() As Double, ByRef direction() As Double, _
        ByVal constraint As ICoupledFieldConstraint, ByRef prediction() As Double, ByVal guess As Double, _
        ByRef factor As Double, ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, _
        ByVal iterations As Long, ByVal coordinateTolerance As Double) As Boolean
    If mHybridActive Then Err.Raise 5, , "Внутренняя проба уже активна."
    ResetSolveState
    On Error GoTo Failed
    ConfigureControlledLoad base, direction
    mControlActive = True: mConsistentControl = False: mArcLoadProjection = 0#: mSpatialArcRadius = 0#
    ReDim mControlProjection(1 To mDegreeCount): mTargetControl = 0#
    Set mFieldConstraint = constraint
    If Not PrepareHybridScales() Then GoTo Finished
    Dim degree As Long, count As Long: count = mDegreeCount + 1
    Dim coordinates() As Double, solution() As Double, field() As Double, load(1 To 6) As Double
    ReDim coordinates(1 To count): ReDim mHybridSeed(1 To count)
    For degree = 1 To mDegreeCount: mHybridSeed(degree) = prediction(degree): Next degree
    mHybridSeed(count) = guess: mHybridOriginRevision = mAcceptedRevision
    SetControlledLoad guess, load: ActivateHybridContext
    Dim hybrid As New CCoupledHybridSolver, equations As ICoupledEquationSystem
    Set equations = Me
    Dim tolerance As Double: tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    Call hybrid.TrySolve(equations, coordinates, iterations + 1, iterations, _
        GeomMin(tolerance, coordinateTolerance), 0.0000000001, 100#, solution, relativeDifferenceStep:=0#, automaticScaling:=True, reuseExactJacobian:=True)
    mIterations = hybrid.steps: mHybridSteps = hybrid.steps
    mHybridEvaluations = hybrid.FunctionCalls: mHybridMatrices = hybrid.JacobianCalls
    If Not hybrid.HasBestPoint Or WallTimeExpired Then GoTo Finished
    ReadEquationField solution, field, factor
    If factor <= 0# Or Abs(ControlResidual(field)) > coordinateTolerance Then GoTo Finished
    SetControlledLoad factor, load
    tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    If Not Evaluate(field, False) Then GoTo Finished
    If EquilibriumNorm(load, field) > tolerance Or Not GaugesVerified(tolerance) Then GoTo Finished
    mCandidate = field: PublishCandidate factor
    RetainFieldConstraintLinearization
    TryMeanTensionPowellCorrection = True
Finished:
    mHybridActive = False: Set mFieldConstraint = Nothing
    If Not TryMeanTensionPowellCorrection Then RecordFailure sfcNumericalFailure, "Поправка Пауэлла не подтвердила шаг от прогноза."
    If Not hybrid Is Nothing Then mMeta.DiagnosticDetails = mMeta.DiagnosticDetails & _
        " | Powell stop=" & CStr(hybrid.StopCode) & "; best=" & CStr(hybrid.BestResidual)
    Exit Function
Failed:
    Dim number As Long, origin As String, problem As String
    number = Err.Number: origin = Err.Source: problem = Err.Description
    mHybridActive = False: Set mFieldConstraint = Nothing
    Err.Raise number, origin, problem
End Function


' Переводит существующий масштаб строки деформации в МПа для проверки заданной точности.
Friend Function MeanTensionStressScale(ByVal rowScale As Double) As Double
    MeanTensionStressScale = rowScale * mReferenceModulus
End Function

' Использует подготовленное ядро кинематических связей, ортонормированное по полю деформаций.
' Корректирует все слабые уравнения, связи и шесть интегральных усилий на фиксированной плоскости.
' При точном исключении линейные неизвестные подбираются снова после каждого нелинейного шага.
Private Function TryStrainMetricCorrection(ByRef solution() As Double, ByVal iterations As Long, ByVal width As Double, _
        ByVal balanceLinear As Boolean, ByVal acceptedFieldRadius As Double) As Boolean
    Const MAX_RADIUS As Double = 0.7
    Dim goal As Double, passes As Long
    goal = 0.25: passes = GeomMin(iterations, 14)
    If balanceLinear Then goal = 0.95: passes = GeomMin(iterations, 24)
    Dim physical As Long, size As Long, count As Long, pivot As Long, i As Long, j As Long, k As Long
    physical = mGaugeStart - 1: size = mDegreeCount + 1: count = mDegreeCount + COMPONENT_COUNT
    Dim plane() As Double, planeMatrix() As Double, largest As Double, offset As Double
    ReDim plane(1 To size), planeMatrix(1 To size, 1 To 1), solution(1 To size)
    offset = -mTargetControl
    For j = 1 To physical
        plane(j) = mControlProjection(j) * mHybridScales(j): planeMatrix(j, 1) = plane(j)
        offset = offset + mControlProjection(j) * mHybridSeed(j)
        If Abs(plane(j)) > largest Then pivot = j: largest = Abs(plane(j))
    Next j
    If pivot = 0 Or width <= 0# Then Exit Function
    Dim area As Double, length As Double, tolerance As Double, initialLoad(1 To COMPONENT_COUNT) As Double
    mSection.CopyResultantResidualScales area, length
    SetControlledLoad mHybridSeed(size), initialLoad
    tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)

    ' Одноточечная линейная плоскость и связи остаются точными при последующих поправках.
    Dim field() As Double, residual() As Double, raw() As Double, tangent() As Double, good As Boolean, score As Double
    If Not ReadProjectedSectionEquations(solution, plane, pivot, offset, area, length, residual, good, field) Then Exit Function
    If good Then
        For i = 1 To count: score = GeomMax(score, Abs(residual(i)) / tolerance): Next i
        If score <= GOAL Then TryStrainMetricCorrection = True: Exit Function
    End If
    If Not ReadEquationSystem(solution, True, raw, tangent, balanceLinear, centeredProbe:=balanceLinear) Then Exit Function
    mIterations = mIterations + 1
    PrepareSpatialArcMetric
    Dim basis As New CCoupledMinimaxBasis, controlSpace As New CCoupledNullSpace
    Dim reducedPlane() As Double, normal() As Double, directions() As Double, free As Long
    If Not basis.Prepare(physical, GAUGE_COUNT, tangent, mSpatialArcMetric, mHybridScales) Then Exit Function
    basis.Reduce planeMatrix, width, reducedPlane
    free = physical - GAUGE_COUNT
    ReDim normal(1 To 1, 1 To free)
    For i = 1 To free: normal(1, i) = reducedPlane(i, 1): Next i
    If Not controlSpace.Prepare(normal, free, 1) Then Exit Function
    controlSpace.CopyNullBasis directions

    Dim projection() As Double, allRows() As Double, weighted() As Double
    Dim delta() As Double, shifted() As Double, rebuilt() As Double, trial() As Double, candidate() As Double
    Dim centered() As Double, best() As Double, valid As Boolean, candidateOK As Boolean, improved As Boolean
    Dim pass As Long, cut As Long, radius As Double, factor As Double, candidateScore As Double
    Dim sumSquares As Double, candidateSquares As Double, entry As Double, bestScore As Double
    Dim refresh As Boolean, qr As New CCoupledHybridFactorization, residualFit() As Double, fitted() As Double
    Dim gradients() As Double, projectionValue As Double
    Dim prepared As Boolean
    mSection.CopyResultantResidualProjection projection
    Dim linearFit As CCoupledNullSpace, linearColumns() As Double, readOK As Boolean, reducesResidual As Boolean
    If balanceLinear Then
        Set linearFit = New CCoupledNullSpace
        If Not PreparePhaseLinearColumns(tangent, projection, linearColumns, linearFit) Then Exit Function
        If Not ReadBalancedPhaseEquations(solution, plane, pivot, offset, area, length, residual, good, field, linearColumns, linearFit) Then Exit Function
    End If
    ReDim allRows(1 To size, 1 To count), weighted(1 To count)
    centered = mHybridSeed: ReDim Preserve centered(1 To mDegreeCount)
    radius = 0.35: bestScore = 1E+100: refresh = True
    For pass = 1 To passes
        If WallTimeExpired Then Exit Function
        score = 0#: sumSquares = 0#
        For i = 1 To count
            entry = residual(i) / tolerance: score = GeomMax(score, Abs(entry)): sumSquares = sumSquares + entry * entry
        Next i
        If good And score < bestScore Then best = solution: bestScore = score: valid = True
        If good And score <= GOAL Then Exit For
        If refresh Then
            ReDim gradients(1 To size, 1 To COMPONENT_COUNT)
            For i = 1 To COMPONENT_COUNT
                For k = 1 To physical
                    projectionValue = projection(k, i)
                    If projectionValue <> 0# Then
                        For j = 1 To size: gradients(j, i) = gradients(j, i) + projectionValue * tangent(j, k): Next j
                    End If
                Next k
            Next i
            For i = 1 To count
                weighted(i) = residual(i) / tolerance
                If i <= mDegreeCount Then
                    For j = 1 To size: allRows(j, i) = tangent(j, i) / tolerance: Next j
                Else
                    For j = 1 To size: allRows(j, i) = gradients(j, i - mDegreeCount) / tolerance: Next j
                End If
            Next i
            basis.Reduce allRows, width, rebuilt
            prepared = PrepareMetricReducedStep(rebuilt, weighted, directions, free, qr, residualFit, fitted)
            If Not prepared Then GoTo FailedMetricStep
        End If
        prepared = TryMetricReducedStep(qr, residualFit, fitted, directions, free, radius, delta)
        If Not prepared Then GoTo FailedMetricStep
        basis.Expand delta, width, shifted
        factor = 1#: improved = False
        For cut = 0 To 3
            If WallTimeExpired Then Exit Function
            trial = solution
            For j = 1 To size: trial(j) = trial(j) + factor * shifted(j): Next j
            If balanceLinear Then
                readOK = ReadBalancedPhaseEquations(trial, plane, pivot, offset, area, length, candidate, candidateOK, field, linearColumns, linearFit)
            Else
                readOK = ReadProjectedSectionEquations(trial, plane, pivot, offset, area, length, candidate, candidateOK, field)
            End If
            If readOK Then
                Dim insidePhaseRadius As Boolean
                If balanceLinear And acceptedFieldRadius > 0# Then
                    insidePhaseRadius = (SpatialFieldDistance(mAccepted, field) <= acceptedFieldRadius)
                Else
                    insidePhaseRadius = (SpatialFieldDistance(centered, field) <= width)
                End If
                If insidePhaseRadius Then
                    candidateScore = 0#: candidateSquares = 0#
                    For i = 1 To count
                        entry = candidate(i) / tolerance
                        candidateScore = GeomMax(candidateScore, Abs(entry)): candidateSquares = candidateSquares + entry * entry
                    Next i
                    If candidateOK And candidateScore < bestScore Then best = trial: bestScore = candidateScore: valid = True
                    If balanceLinear Then
                        reducesResidual = (candidateSquares < sumSquares)
                    Else
                        reducesResidual = (candidateScore < score Or (score > 1# And candidateScore <= 1.02 * score And candidateSquares < 0.64 * sumSquares))
                    End If
                    If reducesResidual Then
                        solution = trial: residual = candidate: good = candidateOK: improved = True
                        Exit For
                    End If
                End If
            End If
            factor = 0.5 * factor
        Next cut
        If improved And good And candidateScore <= GOAL Then Exit For
        If Not improved Then GoTo FailedMetricStep
        If cut = 0 Then radius = GeomMin(MAX_RADIUS, 1.35 * radius)
        If pass < passes Then
            If Not ReadEquationSystem(solution, True, raw, tangent, balanceLinear, centeredProbe:=balanceLinear) Then Exit For
            mIterations = mIterations + 1
        End If
        refresh = True
        GoTo NextMetricPass
FailedMetricStep:
        If prepared Then
            radius = 0.5 * radius
            If radius < 0.002 Then Exit For
            refresh = False
        Else
            Exit For
        End If
NextMetricPass:
    Next pass
    If valid Then solution = best: TryStrainMetricCorrection = True
End Function

' Формирует постоянные столбцы реакций и множителя в слабых и шести интегральных уравнениях.
Private Function PreparePhaseLinearColumns(ByRef tangent() As Double, ByRef projection() As Double, _
        ByRef columns() As Double, ByVal linearFit As CCoupledNullSpace) As Boolean
    Dim size As Long, rows As Long, first As Long, count As Long, j As Long, i As Long, k As Long, value As Double
    size = mDegreeCount + 1: rows = mDegreeCount + COMPONENT_COUNT: first = mGaugeStart
    count = size - first + 1
    ReDim columns(1 To count, 1 To rows)
    For j = first To size
        For i = 1 To mDegreeCount: columns(j - first + 1, i) = tangent(j, i): Next i
        For k = 1 To COMPONENT_COUNT
            value = 0#
            For i = 1 To first - 1: value = value + projection(i, k) * tangent(j, i): Next i
            columns(j - first + 1, mDegreeCount + k) = value
        Next k
    Next j
    PreparePhaseLinearColumns = linearFit.Prepare(columns, rows, count)
End Function

' Подбирает реакции и множитель на неизменном поле; проверяет исходный остаток перед приёмкой.
Private Function ReadBalancedPhaseEquations(ByRef coordinates() As Double, ByRef plane() As Double, ByVal pivot As Long, _
        ByVal offset As Double, ByVal area As Double, ByVal length As Double, ByRef residual() As Double, _
        ByRef good As Boolean, ByRef field() As Double, ByRef columns() As Double, ByVal linearFit As CCoupledNullSpace) As Boolean
    If Not ReadProjectedSectionEquations(coordinates, plane, pivot, offset, area, length, residual, good, field) Then Exit Function
    Dim fit() As Double, expected() As Double, i As Long, j As Long, norm As Double, difference As Double
    Dim factor As Double, load(1 To COMPONENT_COUNT) As Double, tolerance As Double
    linearFit.FitColumns residual, fit
    For j = 1 To UBound(fit): coordinates(mGaugeStart + j - 1) = coordinates(mGaugeStart + j - 1) - fit(j): Next j
    For i = 1 To UBound(residual)
        For j = 1 To UBound(fit): residual(i) = residual(i) - columns(j, i) * fit(j): Next j
        norm = GeomMax(norm, Abs(residual(i)))
    Next i
    ReadEquationField coordinates, field, factor
    If factor <= 0# Then Exit Function
    SetControlledLoad factor, load
    tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    good = False
    If norm <= 1.001 * tolerance Then
        expected = residual
        If Not ReadProjectedSectionEquations(coordinates, plane, pivot, offset, area, length, residual, good, field) Then Exit Function
        For i = 1 To UBound(residual): difference = GeomMax(difference, Abs(expected(i) - residual(i))): Next i
        If difference > 0.00001 * tolerance Then Exit Function
    End If
    ReadBalancedPhaseEquations = True
End Function

' Корректирует слабые уравнения, связи и шесть усилий на промежуточной плоскости хорды.
Private Function TryShearChordCorrection(ByRef solution() As Double, ByVal iterations As Long, ByVal width As Double, _
        Optional ByVal goal As Double = 0.96, Optional ByVal fixedLoad As Boolean = False) As Boolean
    Const MAX_PLANES As Long = 8, USE_DIFFERENCES As Boolean = False
    Dim physical As Long, size As Long, count As Long, pivot As Long, i As Long, j As Long, k As Long
    physical = mGaugeStart - 1: size = mDegreeCount + 1: count = mDegreeCount + COMPONENT_COUNT
    Dim plane() As Double, planeMatrix() As Double, largest As Double, offset As Double
    ReDim plane(1 To size), planeMatrix(1 To size, 1 To 1), solution(1 To size)
    offset = -mTargetControl
    For j = 1 To physical
        plane(j) = mControlProjection(j) * mHybridScales(j): planeMatrix(j, 1) = plane(j)
        offset = offset + mControlProjection(j) * mHybridSeed(j)
        If Abs(plane(j)) > largest Then pivot = j: largest = Abs(plane(j))
    Next j
    If pivot = 0 Or width <= 0# Then Exit Function
    Dim area As Double, length As Double, currentLoad(1 To COMPONENT_COUNT) As Double, tolerance As Double
    mSection.CopyResultantResidualScales area, length
    Dim field() As Double, residual() As Double, raw() As Double, tangent() As Double, good As Boolean, score As Double
    If Not ReadProjectedSectionEquations(solution, plane, pivot, offset, area, length, residual, good, field) Then Exit Function
    SetControlledLoad mHybridSeed(size), currentLoad
    tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    For i = 1 To count: score = GeomMax(score, Abs(residual(i)) / tolerance): Next i
    If good And score <= GOAL Then TryShearChordCorrection = True: Exit Function
    If Not ReadEquationSystem(solution, True, raw, tangent, True, centeredProbe:=True) Then Exit Function
    PrepareSpatialArcMetric
    Dim basis As New CCoupledMinimaxBasis, controlSpace As New CCoupledNullSpace
    Dim reducedPlane() As Double, normal() As Double, directions() As Double, free As Long, actual As Long, columns As Long
    If Not basis.Prepare(physical, GAUGE_COUNT, tangent, mSpatialArcMetric, mHybridScales) Then Exit Function
    basis.Reduce planeMatrix, width, reducedPlane
    free = physical - GAUGE_COUNT: actual = free - 1: columns = size - GAUGE_COUNT - 1
    If fixedLoad Then columns = columns - 1
    If actual < 1 Then Exit Function
    ReDim normal(1 To 1, 1 To free)
    For i = 1 To free: normal(1, i) = reducedPlane(i, 1): Next i
    If Not controlSpace.Prepare(normal, free, 1) Then Exit Function
    controlSpace.CopyNullBasis directions

    Dim projection() As Double, allRows() As Double, reduced() As Double, matrix() As Double
    Dim deltas() As Double, change() As Double, trial() As Double, candidate() As Double, centered() As Double
    Dim best() As Double, bestScore As Double, candidateScore As Double, fraction As Double, stepSize As Double
    Dim optimizer As New CCoupledMinimaxStep, widths() As Double, constraints() As Double, bounds() As Double, position() As Double
    Dim plus() As Double, minus() As Double, column() As Double, fullColumn() As Double, ignored() As Double
    Dim pass As Long, cut As Long, extra As Long, magnitude As Double, gap As Double, value As Double, work As Double
    Dim advanced As Boolean, feasible As Boolean, candidateOK As Boolean, defined As Boolean, predicted As Double
    mSection.CopyResultantResidualProjection projection
    ReDim allRows(1 To size, 1 To count), matrix(1 To columns, 1 To count)
    ReDim widths(1 To columns), position(1 To actual), column(1 To columns)
    For j = 1 To actual: widths(j) = 2.00001: Next j
    For j = actual + 1 To columns: widths(j) = -1#: Next j
    centered = field: bestScore = 1E+100
    For pass = 1 To GeomMin(iterations, 14)
        If WallTimeExpired Then Exit For
        If good And score < bestScore Then best = solution: bestScore = score: defined = True
        If good And score <= GOAL Then Exit For
        For i = 1 To mDegreeCount
            For j = 1 To size: allRows(j, i) = tangent(j, i): Next j
        Next i
        For i = 1 To COMPONENT_COUNT
            For j = 1 To size
                work = 0#
                For k = 1 To physical: work = work + projection(k, i) * tangent(j, k): Next k
                allRows(j, mDegreeCount + i) = work
            Next j
        Next i
        basis.Reduce allRows, width, reduced
        For i = 1 To count
            For j = 1 To actual
                work = 0#
                For k = 1 To free: work = work + reduced(k, i) * directions(j, k): Next k
                matrix(j, i) = work
            Next j
            For j = actual + 1 To columns: matrix(j, i) = reduced(j + 1, i): Next j
        Next i
        If USE_DIFFERENCES Then
            stepSize = GeomMin(0.01, 0.0000000002 / width)
            For j = 1 To actual
                If WallTimeExpired Then GoTo FinishedMinimax
                column(j) = stepSize
                ExpandShearChordPlane basis, directions, actual, free, column, width, fullColumn
                column(j) = 0#
                trial = solution
                For k = 1 To size: trial(k) = solution(k) + fullColumn(k): Next k
                If Not ReadProjectedSectionEquations(trial, plane, pivot, offset, area, length, plus, candidateOK, ignored) Then GoTo FinishedMinimax
                For k = 1 To size: trial(k) = solution(k) - fullColumn(k): Next k
                If Not ReadProjectedSectionEquations(trial, plane, pivot, offset, area, length, minus, candidateOK, ignored) Then GoTo FinishedMinimax
                For i = 1 To count: matrix(j, i) = (plus(i) - minus(i)) / (2# * stepSize): Next i
            Next j
        End If
        ReDim constraints(1 To columns, 1 To MAX_PLANES), bounds(1 To MAX_PLANES)
        feasible = False
        For extra = 0 To MAX_PLANES
            If WallTimeExpired Then GoTo FinishedMinimax
            If Not optimizer.TryMinimizeConstrained(matrix, residual, widths, constraints, bounds, extra, deltas, predicted) Then Exit For
            magnitude = 0#
            For j = 1 To actual: magnitude = magnitude + (position(j) + deltas(j)) ^ 2: Next j
            magnitude = Sqr(magnitude)
            If magnitude <= 1.000000001 Then feasible = True: Exit For
            If extra < MAX_PLANES Then
                gap = 1#
                For j = 1 To actual
                    value = (position(j) + deltas(j)) / magnitude
                    constraints(j, extra + 1) = value
                    gap = gap - position(j) * value
                Next j
                bounds(extra + 1) = GeomMax(0#, gap)
            End If
        Next extra
        If Not feasible Then
            If magnitude = 0# Then Exit For
            If extra <= MAX_PLANES Then Exit For
        End If
        ExpandShearChordPlane basis, directions, actual, free, deltas, width, change
        fraction = 1#: advanced = False
        mIterations = mIterations + 1
        For cut = 0 To 7
            If WallTimeExpired Then GoTo FinishedMinimax
            trial = solution
            For j = 1 To size: trial(j) = solution(j) + fraction * change(j): Next j
            If ReadProjectedSectionEquations(trial, plane, pivot, offset, area, length, candidate, candidateOK, field) Then
                If SpatialFieldDistance(centered, field) <= 1.000000001 * width Then
                    tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
                    candidateScore = 0#
                    For i = 1 To count: candidateScore = GeomMax(candidateScore, Abs(candidate(i)) / tolerance): Next i
                    If candidateScore < score Then
                        solution = trial: residual = candidate: good = candidateOK: score = candidateScore: advanced = True
                        For j = 1 To actual: position(j) = position(j) + fraction * deltas(j): Next j
                        If good And score < bestScore Then best = solution: bestScore = score: defined = True
                        Exit For
                    End If
                End If
            End If
            fraction = 0.5 * fraction
        Next cut
        If Not advanced Or (good And score <= GOAL) Then Exit For
        If Not ReadEquationSystem(solution, True, raw, tangent, True, centeredProbe:=True) Then Exit For
    Next pass
FinishedMinimax:
    If defined Then solution = best: TryShearChordCorrection = True
End Function

' Разворачивает координаты точной плоскости в кинематически допустимое приращение и реакции связей.
Private Sub ExpandShearChordPlane(ByVal basis As CCoupledMinimaxBasis, ByRef directions() As Double, ByVal actual As Long, _
        ByVal free As Long, ByRef column() As Double, ByVal width As Double, ByRef full() As Double)
    Dim movement() As Double, j As Long, k As Long
    ReDim movement(1 To free + GAUGE_COUNT + 1)
    For j = 1 To actual
        For k = 1 To free: movement(k) = movement(k) + directions(j, k) * column(j): Next k
    Next j
    For j = actual + 1 To UBound(column): movement(j + 1) = column(j): Next j
    basis.Expand movement, width, full
End Sub


' Исключает реакции и множитель нагрузки из линейной задачи. Радиус ограничивает физическую часть поправки.
Private Function PrepareMetricReducedStep(ByRef matrix() As Double, ByRef residual() As Double, ByRef directions() As Double, _
        ByVal free As Long, ByVal qr As CCoupledHybridFactorization, ByRef residualFit() As Double, ByRef fitted() As Double) As Boolean
    Dim rows As Long, size As Long, actual As Long, auxiliary As Long, i As Long, j As Long, k As Long
    rows = UBound(residual): size = UBound(matrix, 1): actual = free - 1: auxiliary = size - free
    Dim columns() As Double, row() As Double
    ReDim columns(1 To auxiliary, 1 To rows), fitted(1 To auxiliary, 1 To actual), row(1 To rows)
    For i = 1 To rows
        For k = 1 To auxiliary: columns(k, i) = matrix(free + k, i): Next k
    Next i
    Dim reactions As New CCoupledNullSpace
    If Not reactions.Prepare(columns, rows, auxiliary) Then Exit Function
    reactions.FitColumns residual, residualFit

    Dim padded() As Double, projectedResidual() As Double, coefficient() As Double, value As Double
    ReDim padded(1 To rows, 1 To rows), projectedResidual(1 To rows)
    For i = 1 To rows
        value = residual(i)
        For k = 1 To auxiliary: value = value - columns(k, i) * residualFit(k): Next k
        projectedResidual(i) = value
    Next i
    For j = 1 To actual
        For i = 1 To rows
            value = 0#
            For k = 1 To free: value = value + matrix(k, i) * directions(j, k): Next k
            row(i) = value
        Next i
        reactions.FitColumns row, coefficient
        For k = 1 To auxiliary: fitted(k, j) = coefficient(k): Next k
        For i = 1 To rows
            value = row(i)
            For k = 1 To auxiliary: value = value - columns(k, i) * coefficient(k): Next k
            padded(j, i) = value
        Next i
    Next j
    qr.Factor padded, projectedResidual, rows, True
    PrepareMetricReducedStep = True
End Function

' Повторяет пробу на новом радиусе при сохранённых уравнениях и направлении плоскости.
Private Function TryMetricReducedStep(ByVal qr As CCoupledHybridFactorization, ByRef residualFit() As Double, _
        ByRef fitted() As Double, ByRef directions() As Double, ByVal free As Long, ByVal radius As Double, ByRef delta() As Double) As Boolean
    Dim move() As Double, damping As Double, count As Long, j As Long, k As Long, value As Double, auxiliary As Long
    If Not qr.TryLeastSquaresRadius(radius, damping, move, count) Then Exit Function
    auxiliary = UBound(residualFit)
    ReDim delta(1 To free + auxiliary)
    For j = 1 To free - 1
        For k = 1 To free: delta(k) = delta(k) + directions(j, k) * move(j): Next k
    Next j
    For k = 1 To auxiliary
        value = -residualFit(k)
        For j = 1 To free - 1: value = value - fitted(k, j) * move(j): Next j
        delta(free + k) = value
    Next k
    TryMetricReducedStep = True
End Function

' Ориентирует касательную полным балансом и предыдущим фактическим направлением поля.
Friend Function TryPredictSpatialContinuation(ByRef offset() As Double, ByRef direction() As Double, _
        ByRef previous() As Double, ByRef current() As Double, ByVal factor As Double, ByVal requested As Double, _
        ByRef field() As Double, ByRef estimate As Double, ByRef row() As Double, ByRef target As Double, _
        Optional ByVal inspectCondition As Boolean = False, Optional ByRef reciprocalCondition As Double = 0#, _
        Optional ByVal atAccepted As Boolean = False, Optional ByVal correctAnchor As Boolean = False, _
        Optional ByVal absoluteTolerance As Double = 0.0001, Optional ByVal relativeTolerance As Double = 0.001, _
        Optional ByVal orientSteel As Boolean = False) As Boolean
    Dim movement() As Double, forward() As Double, width As Double, origin As Double, degree As Long, size As Long
    Dim matrix() As Double, tangent() As Double, load(1 To COMPONENT_COUNT) As Double, response As Double
    reciprocalCondition = 0#
    movement = current
    For degree = 1 To mDegreeCount: movement(degree) = current(degree) - previous(degree): Next degree
    If Not SelectSpatialDirectionControl(previous, current, movement, row, origin, width) Then Exit Function
    forward = current
    If Not atAccepted Then
        For degree = 1 To mDegreeCount: forward(degree) = current(degree) + 0.25 * requested / width * movement(degree): Next degree
    End If
    ResetSolveState
    ConfigureControlledLoad offset, direction
    mControlActive = True: mControlProjection = row: mTargetControl = origin
    mArcLoadProjection = 0#: mSpatialArcRadius = 0#: Set mFieldConstraint = Nothing
    SetControlledLoad factor, load
    If Not Evaluate(forward, True, recordTrial:=False, forceEquationsOnly:=True, centeredProbe:=True) Then Exit Function
    size = mDegreeCount + 1: BuildControlledMatrix matrix, size, forward
    ReDim tangent(1 To size): tangent(size) = requested * mReferenceModulus
    If Not mSystem.Factor(matrix, size) Then Exit Function
    If Not mSystem.SolveFactored(tangent) Then Exit Function
    If orientSteel And atAccepted And Not mSteelCorrector Is Nothing Then
        Dim augmentedField() As Double, tangentResidual() As Double
        augmentedField = forward: ReDim Preserve augmentedField(1 To size)
        augmentedField(size) = factor
        ReDim tangentResidual(1 To size)
        tangentResidual(size) = -requested * mReferenceModulus
        mSteelBranchBuilds = mSteelBranchBuilds + mSteelCorrector.Refine(augmentedField, matrix, tangentResidual, tangent)
    End If
    Dim center() As Double, centerFactor As Double, corrected As Boolean
    If correctAnchor And atAccepted Then
        Dim forceTolerance As Double: forceTolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
        If EquilibriumNorm(load, current) > forceTolerance Or Not GaugesVerified(forceTolerance) Then
            Dim defect() As Double: ReDim defect(1 To size)
            For degree = 1 To mDegreeCount: defect(degree) = -mResidual(degree): Next degree
            defect(size) = -ControlResidual(current)
            If mSystem.SolveFactored(defect) Then
                center = current: centerFactor = factor + defect(size)
                For degree = 1 To mDegreeCount: center(degree) = center(degree) + defect(degree): Next degree
                corrected = (centerFactor > 0# And SpatialFieldDistance(current, center) <= width)
            End If
        End If
    End If
    field = current
    For degree = 1 To mDegreeCount: field(degree) = current(degree) + tangent(degree): Next degree
    response = SpatialFieldDistance(current, field)
    If response <= 0# Then Exit Function
    response = requested / response
    For degree = 1 To mDegreeCount
        movement(degree) = response * tangent(degree): field(degree) = current(degree) + movement(degree)
    Next degree
    estimate = factor + response * tangent(size)
    If estimate <= 0# Then Exit Function
    If inspectCondition And estimate > factor Then
        reciprocalCondition = ScaledReciprocalCondition(matrix, size)
    End If
    If Not SelectSpatialDirectionControl(current, field, movement, row, target, width) Then Exit Function
    If corrected Then
        Dim along As Double, remaining As Double: remaining = target
        For degree = 1 To mGaugeStart - 1
            along = along + row(degree) * movement(degree)
            remaining = remaining - row(degree) * center(degree)
        Next degree
        If along > 0# And remaining > 0# And remaining <= 2# * along Then
            For degree = 1 To mDegreeCount: field(degree) = center(degree) + remaining / along * movement(degree): Next degree
            estimate = centerFactor + remaining / along * response * tangent(size)
        End If
    End If
    TryPredictSpatialContinuation = (estimate > 0#)
End Function


' Сравнивает принятый пробный силовой остаток с допуском этой же нагрузки.
Friend Function CandidateEquilibriumUse(ByVal absolute As Double, ByVal relative As Double) As Double
    RequireCandidate
    CandidateEquilibriumUse = mLastNorm / EquilibriumTolerance(absolute, relative)
End Function

' Оценивает прогноз на новой плоскости до нелинейной поправки.
Friend Function SpatialForecastNeedsReduction(ByRef field() As Double, ByVal factor As Double, _
        ByRef projection() As Double, ByVal target As Double, ByVal absolute As Double, _
        ByVal relative As Double, ByRef forceUse As Double, ByRef growth As Double) As Boolean
    Dim load(1 To COMPONENT_COUNT) As Double, degree As Long, norm As Double
    mControlProjection = projection: mTargetControl = target
    SetControlledLoad factor, load
    If Not Evaluate(field, False) Then Exit Function
    growth = GoverningMaterialUse(False) - GoverningMaterialUse(True)
    norm = EquilibriumNorm(load, field)
    For degree = mGaugeStart To mDegreeCount
        norm = GeomMax(norm, Abs(mResidual(degree)) * mReferenceModulus)
    Next degree
    forceUse = norm / EquilibriumTolerance(absolute, relative)
    SpatialForecastNeedsReduction = (growth > 0.02 And forceUse > 100#)
End Function


' Использует безразмерные приращения гибридного решателя и единый масштаб силовых строк.
Private Function ScaledReciprocalCondition(ByRef matrix() As Double, ByVal size As Long) As Double
    If Not PrepareHybridScales() Then Exit Function
    Dim scaled() As Double, unit() As Double, i As Long, j As Long, column As Double, norm As Double, inverseNorm As Double
    ReDim scaled(1 To size, 1 To size), unit(1 To size)
    For j = 1 To size
        column = 0#
        For i = 1 To size
            scaled(j, i) = matrix(j, i) * mHybridScales(j)
            If i >= mGaugeStart And i < size Then scaled(j, i) = scaled(j, i) * mReferenceModulus
            column = column + Abs(scaled(j, i))
        Next i
        norm = GeomMax(norm, column)
    Next j
    If norm <= 0# Then Exit Function
    Dim linear As New CCoupledLinearSystem
    If Not linear.Factor(scaled, size) Then Exit Function
    For j = 1 To size
        ReDim unit(1 To size): unit(j) = 1#
        If Not linear.SolveFactored(unit) Then Exit Function
        column = 0#
        For i = 1 To size: column = column + Abs(unit(i)): Next i
        inverseNorm = GeomMax(inverseNorm, column)
    Next j
    If inverseNorm > 0# Then ScaledReciprocalCondition = (1# / norm) / inverseNorm
End Function

' Переносит измеренную силовую невязку на неопределённость множителя.
Friend Function TrialMeasuredLambdaUncertainty(ByRef uncertainty As Double) As Boolean
    TrialMeasuredLambdaUncertainty = TrialLambdaUncertainty(GeomMax(mLastNorm, 0.0000000001), 0#, uncertainty)
End Function


' Управляет разрешением отложить только текущую крупную пробу опорного прогноза.
Friend Sub SetGuideContractionCheck(ByVal enabled As Boolean)
    mGuideContractionCheck = enabled
    mGuideProbeDeferred = False
End Sub

' Возвращает исход прогноза сходимости для восстановления отложенного шага при дроблении.
Friend Property Get GuideProbeDeferred() As Boolean
    GuideProbeDeferred = mGuideProbeDeferred
End Property

' В расчёте опоры разрешает отдельную проверку первого пика до продолжения нисходящей ветви.
Friend Property Get ConfirmsFirstGuidePeak() As Boolean
    ConfirmsFirstGuidePeak = mConfirmFirstGuidePeak
End Property


' Проверяет сохранённое поле на исходной плоскости и под той же нагрузкой после восстановления истории.
Friend Function TryRestoreGuidedEquilibrium(ByRef offset() As Double, ByRef direction() As Double, ByRef projection() As Double, _
        ByVal coordinate As Double, ByVal factor As Double, ByRef field() As Double, ByVal absolute As Double, _
        ByVal relative As Double) As Boolean
    Dim difference As Double, load(1 To COMPONENT_COUNT) As Double, i As Long
    difference = -coordinate
    For i = 1 To mGaugeStart - 1: difference = difference + field(i) * projection(i): Next i
    If Abs(difference) * mReferenceModulus > absolute Then Exit Function
    For i = 1 To COMPONENT_COUNT: load(i) = offset(i) + factor * direction(i): Next i
    TryRestoreGuidedEquilibrium = TryCheckForceField(load, field, absolute, relative)
End Function


' Извлекает полную текущую координату сжатия, не фиксируя историю пробного поля.
Friend Function TryReadFieldCompression(ByVal point As Long, ByVal side As Long, ByRef field() As Double, _
        ByRef value As Double) As Boolean
    Dim strain(1 To COMPONENT_COUNT) As Double, unused() As Double
    YieldStrain point, side, field, strain
    TryReadFieldCompression = TryReadASDCompressionDriveAtStation(point, side, strain, value, unused, False)
End Function




' Разрешает собранную касательную для входящей нулевой поверхности главного напряжения.
Friend Sub UseAssembledShearFace()
    mUseAssembledShearFace = True
End Sub

' Учитывает только штатные счётчики решателя при принятии поля.




' Проверяет, пересекает ли прогноз начало текучести после середины шага.
Private Function SteelTurnsAfterMidpoint(ByRef halfField() As Double, ByRef fullField() As Double) As Boolean
    If Not mUseSpatialHistory Or Not HasPrincipalBoundaries Then Exit Function
    If Not TypeOf mResponse Is CCoupledReinforcedResponse Or Not TypeOf mMinusResponse Is CCoupledReinforcedResponse Or _
            Not TypeOf mPlusResponse Is CCoupledReinforcedResponse Then Exit Function
    Dim response(-1 To 1) As CCoupledReinforcedResponse
    Set response(0) = mResponse: Set response(-1) = mMinusResponse: Set response(1) = mPlusResponse
    Dim point As Long, side As Long, k As Long, changes As Long, middle As Long, beyond As Long
    Dim strain(1 To 6) As Double, gradient(1 To 6) As Double, station(1 To 6) As Double
    Dim lastStrain(1 To 6) As Double, lastGradient(1 To 6) As Double, lastStation(1 To 6) As Double
    Dim axial As Double, stress As Double, tangent As Double
    For point = mSection.ConcretePointCount + 1 To mPointCount
        mSection.PointStrain point, halfField, strain: mSection.AxialGradientAtPoint point, halfField, gradient
        mSection.PointStrain point, fullField, lastStrain: mSection.AxialGradientAtPoint point, fullField, lastGradient
        changes = 0
        For side = -1 To 1
            For k = 1 To 6
                station(k) = strain(k) + side * SPATIAL_HALF_STEP * gradient(k)
                lastStation(k) = lastStrain(k) + side * SPATIAL_HALF_STEP * lastGradient(k)
            Next k
            middle = response(side).ReadSteelBranch(point, station, axial, stress, tangent)
            If middle = 0 Then
                beyond = response(side).ReadSteelBranch(point, lastStation, axial, stress, tangent)
                If beyond <> 0 Then changes = changes + 1
            End If
        Next side
        If changes >= 2 Then SteelTurnsAfterMidpoint = True: Exit Function
    Next point
End Function

' Считает невязку прогноза без записи материала и без предыдущего уравнения управления.
Private Function MidpointScore(ByRef field() As Double, ByVal lambda As Double, _
        ByVal absolute As Double, ByVal relative As Double, ByRef score As Double) As Boolean
    Dim load(1 To COMPONENT_COUNT) As Double, i As Long
    SetControlledLoad lambda, load
    If Not Evaluate(field, False, recordTrial:=False, forceEquationsOnly:=True) Then Exit Function
    score = EquilibriumNorm(load, field)
    For i = mGaugeStart To mDegreeCount: score = GeomMax(score, Abs(mResidual(i)) * mReferenceModulus): Next i
    score = score / EquilibriumTolerance(absolute, relative)
    MidpointScore = True
End Function

' Уравновешивает половину шага на той же предыстории и экстраполирует только прогноз.
Friend Function TryPrepareMidpointPrediction(ByRef offset() As Double, ByRef direction() As Double, _
        ByRef previous() As Double, ByRef current() As Double, ByRef plane() As Double, ByVal target As Double, _
        ByVal width As Double, ByVal currentLoad As Double, ByRef guess As Double, ByRef prediction() As Double, _
        ByVal absolute As Double, ByVal relative As Double) As Boolean
    Dim fullScore As Double, halfScore As Double, middleLoad As Double
    Dim half() As Double, field() As Double, forces() As Double, i As Long, point As Long, kind As Long
    Dim halfLoad As Double, useConcrete As Double, useSteel As Double, ahead As Double, spacing As Double
    half = current: halfLoad = currentLoad + 0.5 * (guess - currentLoad): middleLoad = 0#
    If halfLoad <= 0# Or guess <= 0# Then Exit Function
    For i = 1 To UBound(half): half(i) = current(i) + 0.5 * (prediction(i) - current(i)): Next i
    If Not SteelTurnsAfterMidpoint(half, prediction) Then Exit Function
    ConfigureControlledLoad offset, direction
    mControlActive = False
    If Not MidpointScore(prediction, guess, absolute, relative, fullScore) Then Exit Function
    If Not MidpointScore(half, halfLoad, absolute, relative, halfScore) Then Exit Function
    ' Квадратичная часть гладкой ошибки при делении шага уменьшается в четыре раза.
    If fullScore <= 4# * GeomMax(halfScore, 1#) Then Exit Function
    If Not TryGuidedEquilibrium(offset, direction, plane, target - 0.5 * width, halfLoad, middleLoad, half, _
            0.5 * width, absolute, relative, 6, reuseMinimaxBasis:=True) Then Exit Function
    ReadSpatialMaterialUtilization useConcrete, useSteel, point, kind
    CopyTrial field, forces: DiscardStep
    If GeomMax(useConcrete, useSteel) > 1# Then Exit Function
    If Not SpatialIncrementAdvances(previous, current, field, ahead, spacing) Then Exit Function
    If SpatialFieldDistance(current, field) > width Then Exit Function
    halfLoad = currentLoad + 2# * (middleLoad - currentLoad)
    If halfLoad <= 0# Then Exit Function
    For i = 1 To UBound(field): prediction(i) = current(i) + 2# * (field(i) - current(i)): Next i
    guess = halfLoad: TryPrepareMidpointPrediction = True
End Function


' Запоминает только координаты приближения. Статус не заменяет проверку равновесия.




' Только последняя силовая проба действующего контекста годится для записи материала.
Private Function MatchesMaterialTrial(ByRef field() As Double, ByVal factor As Double) As Boolean
    If Not mCompletionReady Then Exit Function
    If Not MatchesEquationContext(mCompletionContext, mCompletionRevision) Or factor <> mCompletionLambda Then Exit Function
    Dim degree As Long
    For degree = 1 To mDegreeCount
        If field(degree) <> mCompletionField(degree) Then Exit Function
    Next degree
    MatchesMaterialTrial = True
End Function

' Материальные буферы заполняются штатными вызовами и в штатном порядке.
' Уравнения и результирующие усилия уже собраны на том же поле и той же нагрузке.
Private Function CompleteMaterialTrial(ByRef field() As Double) As Boolean
    Dim point As Long, failedSide As Long
    RequireWallTime
    mCompletionReady = False
    mEvaluations = mEvaluations + 1
    Dim preparedKinematics As Boolean
    If mUseSpatialHistory Then preparedKinematics = mSection.PreparePointKinematics(field, False)
    For point = 1 To mPointCount
        If point Mod 32 = 0 Then RequireWallTime
        mMaterialPoint = point
        If preparedKinematics Then
            mSection.PreparedPointStrain point, mPointStrain
        Else
            mSection.PointStrain point, field, mPointStrain
        End If
        mFailureCode = EvaluatePointResponses(point, field, ctmStressOnly, True, failedSide, _
            preparedKinematics:=preparedKinematics)
        If mFailureCode <> sfcNone Then
            mMaterialFailures = mMaterialFailures + 1: mLastFailedPoint = point: mLastFailedSide = failedSide
            Exit Function
        End If
    Next point
    RequireWallTime
    mMaterialPoint = 0
    CompleteMaterialTrial = True
End Function

' После сбоя продолжения строит альтернативные плоскости по слабым направлениям касательной принятого поля.
' Допускает только продвижение по нагрузке и по входящему приращению с проверкой материала.
Friend Function TryRecoverTangentMode(ByRef base() As Double, ByRef direction() As Double, _
        ByRef previous() As Double, ByVal oldLoad As Double, ByVal factor As Double, ByVal maximum As Double, _
        ByVal absolute As Double, ByVal relative As Double, ByRef corrected() As Double, _
        ByRef resultants() As Double, ByRef reached As Double) As Boolean
    Const LAST_MODE As Long = 7
    Const SIZE_CANDIDATES As Long = 72
    Const MAX_PROBES As Long = 2
    Dim physical As Long, free As Long, i As Long, j As Long, k As Long, mode As Long, rotation As Long, stretch As Long
    If Not mUseSpatialHistory Or Not HasPrincipalBoundaries Then Exit Function
    physical = mGaugeStart - 1: free = physical - GAUGE_COUNT
    If free + 1 < LAST_MODE Or WallTimeExpired Then Exit Function
    Dim current() As Double, going() As Double, incoming() As Double, distance As Double, loadScale As Double
    Dim basis As New CCoupledMinimaxBasis, left As New CCoupledNullSpace, projected() As Double, vectors() As Double
    Dim field() As Double, plane() As Double, seed() As Double, dual() As Double, modeCoordinates() As Double
    Dim cosine As Double, length As Double, slope As Double, width As Double, guess As Double, merit As Double
    Dim score As Double, coordinate As Double, side As Long, point As Long
    Dim planes() As Double, seeds() As Double, widths() As Double, levels() As Double, merits() As Double, calls As Long, count As Long
    Dim record As Long, modeCos As Double, modeSin As Double, solved As Boolean
    current = mAccepted: incoming = current: going = current
    For i = 1 To mDegreeCount
        incoming(i) = current(i) - previous(i): going(i) = current(i) + 0.00000001 * incoming(i)
    Next i
    distance = SpatialFieldDistance(current, previous)
    If distance <= 0# Then Exit Function
    loadScale = GeomMax(0.03, Abs(factor - oldLoad)) / distance
    ConfigureControlledLoad base, direction
    If Not BuildLocalModeTangent(going, factor, loadScale, basis, left, projected) Then Exit Function
    If Not FindWeakTangentModes(projected, LAST_MODE, vectors) Then Exit Function
    ReDim modeCoordinates(1 To free + GAUGE_COUNT + 1)
    For j = 1 To free: modeCoordinates(j) = vectors(j, 1): Next j
    basis.Expand modeCoordinates, 1#, field: ReDim Preserve field(1 To mDegreeCount)
    Call ArcPhysicalSquare(incoming, dual, True)
    For j = 1 To physical: cosine = cosine + field(j) * dual(j): Next j
    If cosine < 0# Then
        For j = 1 To free + 1: vectors(j, 1) = -vectors(j, 1): Next j
    End If
    ReDim planes(1 To mDegreeCount, 1 To SIZE_CANDIDATES), seeds(1 To mDegreeCount, 1 To SIZE_CANDIDATES)
    ReDim widths(1 To SIZE_CANDIDATES), levels(1 To SIZE_CANDIDATES), merits(1 To SIZE_CANDIDATES)
    For mode = 2 To LAST_MODE
        For rotation = -3 To 3
            If rotation <> 0 Then
                modeCos = Cos(0.35 * rotation): modeSin = Sin(0.35 * rotation)
                For j = 1 To free: modeCoordinates(j) = modeCos * vectors(j, 1) + modeSin * vectors(j, mode): Next j
                basis.Expand modeCoordinates, 1#, field: ReDim Preserve field(1 To mDegreeCount)
                slope = loadScale * (modeCos * vectors(free + 1, 1) + modeSin * vectors(free + 1, mode))
                length = Sqr(ArcPhysicalSquare(field, plane, True)): cosine = 0#
                If length > 0# And slope > 0# Then
                    For j = 1 To physical: cosine = cosine + field(j) * dual(j): Next j
                    cosine = cosine / (distance * length)
                    If cosine >= 0.25 And cosine <= 0.95 Then
                        For stretch = 3 To 6 Step 3
                            If WallTimeExpired Then GoTo ForecastDone
                            width = distance * stretch: guess = factor + slope * width / length
                            If guess <= maximum Then
                                seed = current
                                For j = 1 To physical: seed(j) = current(j) + width * field(j) / length: Next j
                                For j = mGaugeStart To mDegreeCount: seed(j) = 0#: Next j
                                If BalanceLocalModeForecast(seed, guess, left, absolute, relative, score) Then
                                    merit = (guess - factor) / GeomMax(1#, score)
                                    count = count + 1: widths(count) = width: levels(count) = guess: merits(count) = merit
                                    For j = 1 To mDegreeCount: planes(j, count) = plane(j) / length: seeds(j, count) = seed(j): Next j
                                End If
                            End If
                        Next stretch
                    End If
                End If
            End If
        Next rotation
    Next mode
ForecastDone:
    If count = 0 Or WallTimeExpired Then Exit Function
    Dim norm As Double, stepCosine As Double, reference As Double
    Dim steel As Double, kind As ECoupledPhysicalLimitKind, trialUse As Double
    For k = 1 To MAX_PROBES
        If WallTimeExpired Then Exit For
        merit = 0#: record = 0
        For i = 1 To count
            If merits(i) > merit Then record = i: merit = merits(i)
        Next i
        If record = 0 Then Exit For
        merits(record) = 0#: coordinate = 0#
        For j = 1 To mDegreeCount
            plane(j) = planes(j, record): seed(j) = seeds(j, record): coordinate = coordinate + plane(j) * seed(j)
        Next j
        reached = 0#: norm = -1#: trialUse = -1#: calls = 0
        solved = TryJointArcCorrection(base, direction, plane, coordinate, 0#, seed, levels(record), factor, widths(record), _
            1#, absolute, relative, cjcNormalizedMinimax, reached, calls)
        If solved Then
            norm = CandidateEquilibriumUse(absolute, relative)
            trialUse = GoverningMaterialUse(False, point, kind, steel, side)
            CopyTrial corrected, resultants
            solved = (reached > factor And reached <= maximum And norm <= 1# And trialUse <= 1# And _
                SpatialFieldDistance(current, corrected) <= 2# * widths(record))
            If solved Then solved = SpatialIncrementAdvances(previous, current, corrected, stepCosine, reference)
        End If
        If solved Then TryRecoverTangentMode = True: Exit For
        DiscardStep
    Next k
End Function

' Исключает реакции и связи. Слабые строки и шесть силовых интегралов используют одну касательную.
Private Function BuildLocalModeTangent(ByRef going() As Double, ByVal factor As Double, ByVal loadScale As Double, _
        ByVal basis As CCoupledMinimaxBasis, ByVal left As CCoupledNullSpace, ByRef projected() As Double) As Boolean
    Dim physical As Long, free As Long, i As Long, j As Long, k As Long, size As Long, value As Double, index As Long
    Dim load(1 To COMPONENT_COUNT) As Double, tangent() As Double, scales() As Double, leftCoupling() As Double, leftBasis() As Double
    Dim matrix() As Double, forceProjection() As Double, reduced() As Double
    physical = mGaugeStart - 1: free = physical - GAUGE_COUNT: size = mDegreeCount + 1
    SetControlledLoad factor, load
    If Not Evaluate(going, True, recordTrial:=False, consistentBranch:=True, refinedBranch:=True, forceEquationsOnly:=True) Then Exit Function
    ReDim scales(1 To mDegreeCount), mControlProjection(1 To mDegreeCount), leftCoupling(1 To GAUGE_COUNT, 1 To physical)
    mArcLoadProjection = 0#: mSpatialArcRadius = 0#: Set mFieldConstraint = Nothing
    BuildControlledMatrix tangent, size, going
    For i = 1 To mDegreeCount: scales(i) = 1#: Next i
    For i = 1 To GAUGE_COUNT
        For j = 1 To physical: leftCoupling(i, j) = tangent(physical + i, j): Next j
    Next i
    If Not left.Prepare(leftCoupling, physical, GAUGE_COUNT) Then Exit Function
    left.CopyNullBasis leftBasis
    PrepareSpatialArcMetric
    If Not basis.Prepare(physical, GAUGE_COUNT, tangent, mSpatialArcMetric, scales) Then Exit Function
    mSection.CopyResultantResidualProjection forceProjection
    ReDim matrix(1 To size, 1 To free + COMPONENT_COUNT)
    For i = 1 To physical
        For k = 1 To free + COMPONENT_COUNT
            If k <= free Then value = leftBasis(k, i) Else value = forceProjection(i, k - free)
            For j = 1 To size: matrix(j, k) = matrix(j, k) + value * tangent(j, i): Next j
        Next k
    Next i
    basis.Reduce matrix, 1#, reduced
    ReDim projected(1 To free + COMPONENT_COUNT, 1 To free + 1)
    For i = 1 To free + COMPONENT_COUNT
        For j = 1 To free: projected(i, j) = reduced(j, i): Next j
        index = free + GAUGE_COUNT + 1: projected(i, free + 1) = loadScale * reduced(index, i)
    Next i
    BuildLocalModeTangent = True
End Function

' Нормирует градиент средней растягивающей координаты ASD по последнему движению поля.
' Для прогноза берётся текущая принятая история всех трёх станций.
Friend Function SelectTensilePhase(ByRef previous() As Double, ByRef anchor() As Double, _
        ByVal last As Double, ByVal factor As Double, ByVal stepLength As Double, ByRef motion() As Double, _
        ByRef phase() As Double, ByRef slope As Double) As Boolean
    Const DIRECTIONAL_PERTURBATION As Double = 0.125
    Const RELATIVE_SUM_ROUNDOFF As Double = 0.000000000001
    If Not mUseSpatialHistory Or WallTimeExpired Or stepLength <= 0# Then Exit Function
    If Not TypeOf mResponse Is CCoupledReinforcedResponse Or Not TypeOf mPlusResponse Is CCoupledReinforcedResponse Or _
            Not TypeOf mMinusResponse Is CCoupledReinforcedResponse Then Exit Function

    Dim field() As Double, stationGradient() As Double, derivative As Double, absoluteSum As Double, term As Double
    Dim station As Long, i As Long, response As CCoupledReinforcedResponse, concrete As CCoupledConcreteResponse
    ReDim phase(1 To mDegreeCount), motion(1 To mDegreeCount)
    field = anchor
    For i = 1 To mDegreeCount
        motion(i) = (anchor(i) - previous(i)) / stepLength
        field(i) = anchor(i) + DIRECTIONAL_PERTURBATION * (anchor(i) - previous(i))
    Next i
    For station = -1 To 1
        If WallTimeExpired Then Exit Function
        If mSpatialTensionEquation(station) Is Nothing Then
            Set response = YieldResponse(station): Set concrete = response.OutputConcrete
            If concrete Is Nothing Then Exit Function
            If Not concrete.HasPrincipalBoundaries Then Exit Function
            Set mSpatialTensionEquation(station) = New CCoupledASDMeanTension
            mSpatialTensionEquation(station).Initialize concrete, mSection, station * SPATIAL_HALF_STEP
        End If
        Call mSpatialTensionEquation(station).Measure(field, True, stationGradient)
        For i = 1 To mDegreeCount: phase(i) = phase(i) + stationGradient(i) / 3#: Next i
    Next station
    For i = 1 To mDegreeCount
        term = phase(i) * motion(i): derivative = derivative + term: absoluteSum = absoluteSum + Abs(term)
    Next i
    ' При потере значимых цифр в скалярном произведении такая плоскость непригодна для прогноза.
    If derivative <= RELATIVE_SUM_ROUNDOFF * absoluteSum Then Exit Function
    For i = 1 To mDegreeCount: phase(i) = phase(i) / derivative: Next i
    slope = (factor - last) / stepLength
    SelectTensilePhase = True
End Function

' Строит выходящую касательную, ориентируя слабое направление по принятой секущей.
' Множители связей восстанавливает корректор при неизменных деформациях пробы.
Friend Function SelectOutgoingTangentControl(ByRef base() As Double, ByRef direction() As Double, ByRef earlier() As Double, _
        ByRef current() As Double, ByVal last As Double, ByVal at As Double, _
        ByRef motion() As Double, ByRef plane() As Double, ByRef slope As Double) As Boolean
    Dim physical As Long, free As Long, j As Long, loadScale As Double, distance As Double
    physical = mGaugeStart - 1: free = physical - GAUGE_COUNT
    distance = SpatialFieldDistance(current, earlier)
    If distance <= 0# Or free <= 0 Or WallTimeExpired Then Exit Function
    Dim basis As New CCoupledMinimaxBasis, left As New CCoupledNullSpace, projected() As Double, vectors() As Double
    Dim incoming() As Double, forward() As Double, coordinates() As Double, dual() As Double
    incoming = current: forward = current
    For j = 1 To physical
        incoming(j) = current(j) - earlier(j): forward(j) = current(j) + 0.00000001 * incoming(j)
    Next j
    ConfigureControlledLoad base, direction
    loadScale = GeomMax(0.03, Abs(at - last)) / distance
    If Not BuildLocalModeTangent(forward, at, loadScale, basis, left, projected) Then Exit Function
    If Not FindWeakTangentModes(projected, 1, vectors) Then Exit Function
    Dim length As Double, orientation As Double, alignment As Double
    ReDim coordinates(1 To free + GAUGE_COUNT + 1)
    For j = 1 To free: coordinates(j) = vectors(j, 1): Next j
    basis.Expand coordinates, 1#, motion: ReDim Preserve motion(1 To mDegreeCount)
    Call ArcPhysicalSquare(incoming, dual, True)
    For j = 1 To physical: alignment = alignment + motion(j) * dual(j): Next j
    If alignment = 0# Then Exit Function
    orientation = Sgn(alignment): length = Sqr(ArcPhysicalSquare(motion, plane, True))
    If length <= 0# Then Exit Function
    slope = orientation * loadScale * vectors(free + 1, 1) / length
    For j = 1 To mDegreeCount
        motion(j) = orientation * motion(j) / length: plane(j) = orientation * plane(j) / length
    Next j
    SelectOutgoingTangentControl = True
End Function

' Исключает остаток в направлениях кинематических реакций и оценивает полный прогноз.
Private Function BalanceLocalModeForecast(ByRef seed() As Double, ByVal factor As Double, ByVal left As CCoupledNullSpace, _
        ByVal absolute As Double, ByVal relative As Double, ByRef score As Double) As Boolean
    Dim load(1 To COMPONENT_COUNT) As Double, weak() As Double, fit() As Double, i As Long
    SetControlledLoad factor, load
    If Not Evaluate(seed, False, recordTrial:=False, forceEquationsOnly:=True) Then Exit Function
    ReDim weak(1 To mGaugeStart - 1)
    For i = 1 To UBound(weak): weak(i) = mResidual(i): Next i
    left.FitColumns weak, fit
    For i = 1 To GAUGE_COUNT: seed(mGaugeStart - 1 + i) = -fit(i): Next i
    If Not Evaluate(seed, False, recordTrial:=False, forceEquationsOnly:=True) Then Exit Function
    score = EquilibriumNorm(load, seed) / EquilibriumTolerance(absolute, relative)
    BalanceLocalModeForecast = True
End Function

' Односторонние повороты Якоби без образования матрицы нормальных уравнений.
Private Function FindWeakTangentModes(ByRef columns() As Double, ByVal requested As Long, _
        ByRef modes() As Double) As Boolean
    Const MAX_SWEEPS As Long = 40
    Const THRESHOLD As Double = 0.00000000001
    Dim rows As Long, count As Long, p As Long, q As Long, i As Long, pass As Long, rotations As Long, selected As Long
    Dim axes() As Double, norms() As Double, a As Double, b As Double, dot As Double, delta As Double, ratio As Double
    Dim left As Double, right As Double, c As Double, s As Double, total As Double, largest As Double
    rows = UBound(columns, 1): count = UBound(columns, 2)
    ReDim axes(1 To count, 1 To count), norms(1 To count)
    For p = 1 To count: axes(p, p) = 1#: Next p
    For pass = 1 To MAX_SWEEPS
        If WallTimeExpired Then Exit Function
        rotations = 0
        For p = 1 To count - 1
            For q = p + 1 To count
                a = 0#: b = 0#: dot = 0#
                For i = 1 To rows
                    left = columns(i, p): right = columns(i, q)
                    a = a + left * left: b = b + right * right: dot = dot + left * right
                Next i
                If Abs(dot) > THRESHOLD * Sqr(a) * Sqr(b) Then
                    delta = (b - a) / (2# * dot)
                    ratio = 1# / (Abs(delta) + Sqr(1# + delta * delta))
                    If delta < 0# Then ratio = -ratio
                    c = 1# / Sqr(1# + ratio * ratio): s = c * ratio
                    For i = 1 To rows
                        left = columns(i, p): right = columns(i, q)
                        columns(i, p) = c * left - s * right: columns(i, q) = s * left + c * right
                    Next i
                    For i = 1 To count
                        left = axes(i, p): right = axes(i, q)
                        axes(i, p) = c * left - s * right: axes(i, q) = s * left + c * right
                    Next i
                    rotations = rotations + 1
                End If
            Next q
        Next p
        If rotations = 0 Then Exit For
    Next pass
    If rotations <> 0 Then Exit Function
    For p = 1 To count
        For i = 1 To rows: norms(p) = norms(p) + columns(i, p) * columns(i, p): Next i
        largest = GeomMax(largest, norms(p))
    Next p
    If largest <= 0# Then Exit Function
    ReDim modes(1 To count, 1 To requested)
    For p = 1 To requested
        selected = 0: total = largest
        For q = 1 To count
            If norms(q) <= total Then selected = q: total = norms(q)
        Next q
        If selected = 0 Then Exit Function
        norms(selected) = 2# * largest
        For i = 1 To count: modes(i, p) = axes(i, selected): Next i
    Next p
    FindWeakTangentModes = True
End Function

' Переключает только способ построения касательной на трёх уже подготовленных станциях ASD.
Friend Sub UseJointSpectralTangent(Optional ByVal stationMask As Long = 7)
    Dim side As Long, station As CCoupledReinforcedResponse, flag As Long
    flag = 1
    For side = -1 To 1
        Set station = YieldResponse(side)
        If Not station Is Nothing Then station.UseRefinedSpectralTangent (stationMask And flag) <> 0
        flag = 2 * flag
    Next side
End Sub

' Сохраняет независимый выбор касательной на каждой станции перед пробным продолжением.
Friend Property Get JointSpectralTangentMask() As Long
    Dim side As Long, station As CCoupledReinforcedResponse, flag As Long
    flag = 1
    For side = -1 To 1
        Set station = YieldResponse(side)
        If Not station Is Nothing Then
            If station.UsesRefinedSpectralTangent Then JointSpectralTangentMask = JointSpectralTangentMask Or flag
        End If
        flag = 2 * flag
    Next side
End Property

' Корректирует равновесие на плоскости или в полосе при неизменной предыстории.
' Заключительная проба использует полные исходные силовые уравнения и отдельно проверяет продвижение.
Friend Function TryJointArcCorrection(ByRef base() As Double, ByRef direction() As Double, ByRef projection() As Double, _
        ByVal coordinate As Double, ByVal loadProjection As Double, ByRef seed() As Double, ByVal guess As Double, _
        ByVal previousLambda As Double, ByVal radius As Double, ByVal elasticWeight As Double, _
        ByVal absoluteTolerance As Double, ByVal relativeTolerance As Double, ByVal corrector As ECoupledJointCorrector, _
        ByRef factor As Double, ByRef calls As Long, Optional ByVal maximumPasses As Long = 32, Optional ByVal exactRadius As Boolean = False) As Boolean
    factor = -1#: calls = 0
    If Not mUseSpatialHistory Or Not HasPrincipalBoundaries Then Exit Function
    If radius <= 0# Or elasticWeight < 0# Or WallTimeExpired Then Exit Function
    If corrector = cjcAxialSlab Or corrector = cjcUnprojectedMinimax Then
        If loadProjection <> 0# Or elasticWeight <> 0# Then Err.Raise 5, "CCoupledNewtonSolver", "Для продольной поправки нужна деформационная координата."
    ElseIf elasticWeight = 0# Then
        Exit Function
    End If
    If mHybridActive Then Err.Raise 5, "CCoupledNewtonSolver", "Совместная плоскость требует завершения предыдущей пробы."
    ResetSolveState
    On Error GoTo Failed
    mJointSlabActive = (corrector = cjcAxialSlab)
    If mJointSlabActive Then
        mJointSlabLower = -0.4 * radius: mJointSlabUpper = 0.35 * radius ' Продвижение 60–135 % выбранного шага.
    End If
    ConfigureControlledLoad base, direction
    mControlActive = True: mControlProjection = projection: mTargetControl = coordinate
    mArcLoadProjection = loadProjection: mSpatialArcRadius = 0#: Set mFieldConstraint = Nothing
    mHybridAbsoluteTolerance = absoluteTolerance: mHybridRelativeTolerance = relativeTolerance
    If exactRadius Then
        If Not PrepareJointSphere(seed, guess, previousLambda, radius, elasticWeight) Then GoTo Finished
    Else
        If Not PrepareJointPlane(seed, guess) Then GoTo Finished
    End If

    Dim origin() As Double, reduced() As Double, expanded() As Double, field() As Double
    Dim matrices As Long, found As Boolean, load(1 To COMPONENT_COUNT) As Double
    Dim dimension As Long: dimension = mDegreeCount
    If mJointSlabActive Then
        dimension = dimension + 1
        If Not PrepareJointSlabNormal(dimension) Then GoTo Finished
    End If
    ReDim origin(1 To dimension), reduced(1 To dimension)
    If exactRadius Then
        found = SolveExactJointSphere(reduced, calls, matrices)
    Else
        Select Case corrector
            Case cjcPowell
                found = SolveJointPowell(origin, reduced, calls, matrices)
            Case cjcGradientHomotopy
                found = SolveJointGradientHomotopy(reduced, radius, elasticWeight, previousLambda, calls, matrices)
            Case cjcGradientMinimax
                found = SolveJointGradientMinimax(reduced, radius, elasticWeight, previousLambda, calls, matrices)
            Case cjcNormalizedMinimax
                found = SolveNormalizedJointPlane(reduced, previousLambda, calls, matrices)
            Case cjcAxialSlab, cjcUnprojectedMinimax
                found = SolveJointAxialMinimax(reduced, radius, maximumPasses, calls, matrices)
            Case Else
                Err.Raise 5, "CCoupledNewtonSolver", "Неизвестный корректор совместной плоскости."
        End Select
    End If
    ExpandJointCoordinates reduced, expanded
    If exactRadius Then
        Dim radial() As Double, normal() As Double, stretch As Double
        MapJointSphere expanded, False, radial, normal, stretch
    End If
    ReadEquationField expanded, field, factor
    If Not found Or factor < 0# Then GoTo Finished
    SetControlledLoad factor, load
    mConsistentControl = True
    If exactRadius Then RetainJointSphereLinearization field, factor, previousLambda
    If mJointSlabActive Then
        If Not JointSlabContains(field) Then GoTo Finished
    Else
        If Abs(ControlResidual(field)) > absoluteTolerance Then GoTo Finished
    End If
    If Not Evaluate(field, False) Then GoTo Finished
    Dim tolerance As Double: tolerance = EquilibriumTolerance(absoluteTolerance, relativeTolerance)
    Dim norm As Double: norm = EquilibriumNorm(load, field, includeControl:=Not mJointSlabActive)
    If norm > tolerance Or Not GaugesVerified(tolerance) Then GoTo Finished
    If exactRadius Then mLastNorm = norm
    mHybridEvaluations = calls: mHybridMatrices = matrices
    mCandidate = field: PublishCandidate factor
    TryJointArcCorrection = True
Finished:
    mJointNormalize = False: Erase mJointBest
    mJointSphereRadius = 0#: Erase mJointSphereSeed
    mHybridActive = False: mJointPlaneActive = False: mJointGradientBlend = False: mJointSlabActive = False
    mHybridEvaluations = calls: mHybridMatrices = matrices
    If Not TryJointArcCorrection Then RecordFailure sfcNumericalFailure, "Не подтверждено равновесие на совместной плоскости."
    Exit Function
Failed:
    Dim failureNumber As Long, failureSource As String, failureDetails As String
    failureNumber = Err.Number: failureSource = Err.Source: failureDetails = Err.Description
    mJointNormalize = False: Erase mJointBest
    mJointSphereRadius = 0#: Erase mJointSphereSeed
    mHybridActive = False: mJointPlaneActive = False: mJointGradientBlend = False: mJointSlabActive = False
    Err.Raise failureNumber, failureSource, failureDetails
End Function

' Масштабирует физические координаты и исключает одну линейную связь отражателем Хаусхолдера.
Private Function PrepareJointPlane(ByRef seed() As Double, ByVal seedLambda As Double) As Boolean
    Dim degree As Long, size As Long, coefficient As Double, targetResidual As Double, square As Double
    size = mDegreeCount + 1
    If Not mJointScalesReady Then
        If Not PrepareHybridScales() Then Exit Function
        mJointScales = mHybridScales
        For degree = 1 To size: mJointScales(degree) = JOINT_SCALE_FACTOR * mJointScales(degree): Next degree
        mJointScalesReady = True
    End If
    mHybridScales = mJointScales: mHybridScalesReady = False
    ReDim mHybridSeed(1 To size), mJointReflector(1 To size)
    For degree = 1 To mDegreeCount: mHybridSeed(degree) = seed(degree): Next degree
    mHybridSeed(size) = seedLambda: targetResidual = mTargetControl
    For degree = 1 To size
        If degree < size Then coefficient = mControlProjection(degree) Else coefficient = mArcLoadProjection
        targetResidual = targetResidual - coefficient * mHybridSeed(degree)
        mJointReflector(degree) = coefficient * mHybridScales(degree)
        square = square + mJointReflector(degree) ^ 2
    Next degree
    If square <= 0# Then Exit Function
    For degree = 1 To size
        mHybridSeed(degree) = mHybridSeed(degree) + mHybridScales(degree) * mJointReflector(degree) * targetResidual / square
    Next degree
    If mJointReflector(1) >= 0# Then
        mJointReflector(1) = mJointReflector(1) + Sqr(square)
    Else
        mJointReflector(1) = mJointReflector(1) - Sqr(square)
    End If
    square = 0#
    For degree = 1 To size: square = square + mJointReflector(degree) ^ 2: Next degree
    square = Sqr(square)
    For degree = 1 To size: mJointReflector(degree) = mJointReflector(degree) / square: Next degree
    mHybridOriginRevision = mAcceptedRevision: ActivateHybridContext
    PrepareJointPlane = True
End Function

' Метод Пауэлла на управляющей плоскости. Дополнительная поправка учитывает шесть интегральных усилий.
Private Function SolveJointPowell(ByRef origin() As Double, ByRef solution() As Double, _
        ByRef calls As Long, ByRef matrices As Long) As Boolean
    Dim equations As ICoupledEquationSystem: Set equations = Me
    Dim hybrid As New CCoupledHybridSolver
    mJointPlaneActive = True
    Call hybrid.TrySolve(equations, origin, 80, 60, 0#, 0.0000000001, 100#, solution, automaticScaling:=True)
    mJointPlaneActive = False
    calls = hybrid.FunctionCalls: matrices = hybrid.JacobianCalls
    If Not hybrid.HasBestPoint Then Exit Function
    Dim residual() As Double, tangent() As Double, largest As Double, i As Long, forceProbes As Long
    If ReadJointArcEquations(solution, False, residual, tangent, True) Then
        For i = 1 To UBound(residual): largest = GeomMax(largest, Abs(residual(i))): Next i
        If largest > 0.05 * EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance) Then
            RefineJointTrust solution, 65, forceProbes, matrices
            calls = calls + forceProbes
        End If
    End If
    SolveJointPowell = True
End Function

' Собирает слабые уравнения и при необходимости шесть силовых интегралов в точной плоскости.
Private Function ReadJointArcEquations(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double, Optional ByVal resultants As Boolean = False) As Boolean
    Dim expanded() As Double, raw() As Double, tangent() As Double
    Dim i As Long, j As Long, value As Double, size As Long, rows As Long, dimension As Long
    size = mDegreeCount + 1: rows = mDegreeCount
    If resultants Then rows = rows + COMPONENT_COUNT
    dimension = UBound(coordinates)
    ExpandJointCoordinates coordinates, expanded
    Dim radial() As Double, projectedNormal() As Double, stretch As Double
    If mJointSphereRadius > 0# Then MapJointSphere expanded, withJacobian, radial, projectedNormal, stretch
    If Not ReadEquationSystem(expanded, withJacobian, raw, tangent, True) Then Exit Function
    residual = raw: ReDim Preserve residual(1 To rows)
    If withJacobian Then
        Dim radialDerivative As Double
        If mJointSlabActive Then
            ReDim jacobian(1 To dimension, 1 To rows)
        Else
            ReDim jacobian(1 To rows, 1 To rows)
        End If
        For i = 1 To mDegreeCount
            If mJointSlabActive Then
                For j = 1 To dimension: jacobian(j, i) = tangent(j, i): Next j
            Else
                value = 0#
                For j = 1 To size: value = value + tangent(j, i) * mJointReflector(j): Next j
                For j = 1 To mDegreeCount
                    jacobian(j, i) = tangent(j + 1, i) - 2# * value * mJointReflector(j + 1)
                Next j
                If mJointSphereRadius > 0# Then
                    radialDerivative = 0#
                    For j = 1 To size: radialDerivative = radialDerivative + tangent(j, i) * radial(j): Next j
                    For j = 1 To mDegreeCount
                        jacobian(j, i) = stretch * (jacobian(j, i) - radialDerivative * projectedNormal(j))
                    Next j
                End If
            End If
        Next i
    End If
    If resultants Then
        Dim component As Long, area As Double, length As Double, forceScale As Double, factor As Double, projection() As Double
        mSection.CopyResultantResidualScales area, length
        If withJacobian Then mSection.CopyResultantResidualProjection projection
        factor = mHybridSeed(size) + mHybridScales(size) * expanded(size)
        For component = 1 To COMPONENT_COUNT
            forceScale = area: If component >= 2 And component <= 4 Then forceScale = forceScale * length
            residual(mDegreeCount + component) = (mTrialResultants(component) - mBaseLoad(component) - factor * mLoadDirection(component)) / forceScale
            If withJacobian Then
                For j = 1 To dimension
                    value = 0#
                    For i = 1 To mGaugeStart - 1: value = value + projection(i, component) * jacobian(j, i): Next i
                    jacobian(j, mDegreeCount + component) = value
                Next j
            End If
        Next component
    End If
    If mJointGradientBlend Then AddJointGradientAffine expanded, withJacobian, residual, jacobian
    If mJointNormalize Then
        Dim loadDerivative() As Double
        If mJointSphereRadius > 0# And withJacobian Then
            ReDim loadDerivative(1 To dimension)
            For j = 1 To dimension
                loadDerivative(j) = JointSphereLoadDerivative(j, radial, projectedNormal, stretch)
            Next j
        End If
        NormalizeJointResidual coordinates, withJacobian, residual, jacobian, loadDerivative
    End If
    ReadJointArcEquations = True
End Function

' Нормирует силовые уравнения на допуск того же множителя, сохраняя физическую приёмку.
Private Sub NormalizeJointResidual(ByRef coordinates() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef matrix() As Double, ByRef loadDerivative() As Double)
    Dim i As Long, j As Long, governing As Long, count As Long, maximum As Double, slope As Double
    Dim tolerance As Double, ratio As Double, loadSlope As Double
    count = mDegreeCount
    tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    For i = 1 To mGaugeStart - 1
        If Abs(mExternal(i)) > maximum Then maximum = Abs(mExternal(i)): governing = i
    Next i
    If governing > 0 Then slope = Sgn(mExternal(governing)) * mDirectionEquations(governing) * mHybridRelativeTolerance
    loadSlope = slope * mHybridScales(count + 1)
    For i = 1 To UBound(residual)
        residual(i) = residual(i) / tolerance
        ratio = GeomMax(ratio, Abs(residual(i)))
        If withMatrix Then
            If mJointSphereRadius > 0# Then
                For j = 1 To count
                    matrix(j, i) = (matrix(j, i) - residual(i) * slope * loadDerivative(j)) / tolerance
                Next j
            Else
                For j = 1 To count - 1: matrix(j, i) = matrix(j, i) / tolerance: Next j
                matrix(count, i) = (matrix(count, i) - residual(i) * loadSlope) / tolerance
            End If
        End If
    Next i
    If ratio < mJointBestUse Then mJointBestUse = ratio: mJointBest = coordinates
End Sub

' Сочетает выпуклую минимаксную поправку с доверительным уточнением полной нелинейной системы.
Private Function SolveNormalizedJointPlane(ByRef root() As Double, ByVal previousLoad As Double, _
        ByRef calls As Long, ByRef matrices As Long) As Boolean
    If mArcLoadProjection <> 0# Then Exit Function
    Dim radius As Double, i As Long, trustCalls As Long
    Dim residual() As Double, unused() As Double, state() As Double
    For i = 1 To mDegreeCount
        radius = GeomMax(radius, Abs(mHybridSeed(i) - mAccepted(i)) / mHybridScales(i))
    Next i
    radius = GeomMax(0.00025, GeomMin(0.75, radius))
    mHybridScales(mDegreeCount + 1) = GeomMax(0.03, Abs(mHybridSeed(mDegreeCount + 1) - previousLoad)) / radius
    mJointBestUse = 1E+100: mJointBest = root: mJointNormalize = True
    If Not ReadJointArcEquations(root, False, residual, unused, True) Then Exit Function
    calls = 1
    ImproveNormalizedJointMinimax radius, 3, calls, matrices
    If mJointBestUse > JOINT_NORMALIZED_TARGET And Not WallTimeExpired Then
        state = mJointBest
        RefineJointTrust state, 32, trustCalls, matrices
        calls = calls + trustCalls
    End If
    ImproveNormalizedJointMinimax radius, 12, calls, matrices
    root = mJointBest
    SolveNormalizedJointPlane = (mJointBestUse <= 1# And Not WallTimeExpired)
End Function

' Уменьшает максимальный нормированный остаток на исходной плоскости.
Private Sub ImproveNormalizedJointMinimax(ByRef radius As Double, ByVal passes As Long, ByRef calls As Long, ByRef matrices As Long)
    Dim i As Long, j As Long, rows As Long, count As Long, move() As Double, widths() As Double
    Dim root() As Double, residual() As Double, matrix() As Double, linear() As Double, trial() As Double, unused() As Double
    Dim lp As New CCoupledMinimaxStep, pass As Long, cut As Long, before As Double, prediction As Double, fraction As Double
    count = mDegreeCount: rows = count + COMPONENT_COUNT
    ReDim widths(1 To count), linear(1 To count, 1 To rows)
    For pass = 1 To passes
        If mJointBestUse <= JOINT_NORMALIZED_TARGET Or WallTimeExpired Then Exit Sub
        root = mJointBest: before = mJointBestUse
        If Not ReadJointArcEquations(root, True, residual, matrix, True) Then Exit Sub
        matrices = matrices + 1
        For j = 1 To count
            widths(j) = radius
            For i = 1 To rows: linear(j, i) = matrix(j, i): Next i
        Next j
        If Not lp.TryMinimize(linear, residual, widths, move, prediction) Then Exit Sub
        fraction = 1#
        For cut = 0 To 4
            If WallTimeExpired Then Exit Sub
            trial = root
            For j = 1 To count: trial(j) = root(j) + fraction * move(j): Next j
            If ReadJointArcEquations(trial, False, unused, matrix, True) Then
                calls = calls + 1
                If mJointBestUse < before Then Exit For
            End If
            fraction = fraction * 0.5
        Next cut
        If mJointBestUse >= before Or fraction < 0.5 Then radius = radius * 0.5
    Next pass
End Sub

' Восстанавливает полные координаты одним отражателем без хранения плотного базиса.
Private Sub ExpandJointCoordinates(ByRef coordinates() As Double, ByRef expanded() As Double)
    If mJointSlabActive Then expanded = coordinates: Exit Sub
    Dim i As Long, size As Long, value As Double
    size = mDegreeCount + 1: ReDim expanded(1 To size)
    For i = 1 To mDegreeCount: value = value + coordinates(i) * mJointReflector(i + 1): Next i
    value = -2# * value: expanded(1) = value * mJointReflector(1)
    For i = 2 To size: expanded(i) = coordinates(i - 1) + value * mJointReflector(i): Next i
End Sub

' Уточняет решение по сумме квадратов полной невязки с ограничением длины поправки.
Private Sub RefineJointTrust(ByRef x() As Double, ByVal maxProbes As Long, ByRef probes As Long, ByRef matrices As Long)
    Dim residual() As Double, matrix() As Double, trial() As Double, nextResidual() As Double, unused() As Double
    Dim columns() As Double, row() As Double, stepVector() As Double, model() As Double
    Dim i As Long, j As Long, size As Long, rows As Long, root As New CCoupledHybridFactorization
    Dim width As Double, parameter As Double, actual As Double, predicted As Double, ratio As Double, stepNorm As Double
    Dim oldNorm As Double, newNorm As Double, linearNorm As Double, oldWidth As Double, v As Double, tries As Long
    size = mDegreeCount: rows = size + COMPONENT_COUNT
    ReDim columns(1 To size), row(1 To rows), model(1 To rows)
    Do While probes < maxProbes
        If WallTimeExpired Then Exit Sub
        If Not ReadJointArcEquations(x, True, residual, matrix, True) Then Exit Sub
        matrices = matrices + 1
        oldNorm = root.VectorNorm(residual, 1, rows)
        For j = 1 To size
            For i = 1 To rows: row(i) = matrix(j, i): Next i
            v = root.VectorNorm(row, 1, rows)
            columns(j) = GeomMax(columns(j), v)
            If columns(j) <= 0# Then Exit Sub
            For i = 1 To rows: matrix(j, i) = matrix(j, i) / columns(j): Next i
        Next j
        If width <= 0# Then
            For j = 1 To size: width = width + (columns(j) * x(j)) ^ 2: Next j
            width = Sqr(width): If width <= 0# Then width = 1#
        End If
        root.Factor matrix, residual, rows, True
        Do
            If WallTimeExpired Or width < 0.000000000000001 Then Exit Sub
            If Not root.TryLeastSquaresRadius(width, parameter, stepVector, tries) Then Exit Sub
            trial = x
            For j = 1 To size: trial(j) = x(j) + stepVector(j) / columns(j): Next j
            stepNorm = root.VectorNorm(stepVector, 1, size)
            If stepNorm <= 0# Then Exit Sub
            probes = probes + 1
            actual = -1#: ratio = 0#
            If ReadJointArcEquations(trial, False, nextResidual, unused, True) Then
                newNorm = root.VectorNorm(nextResidual, 1, rows)
                For i = 1 To rows
                    v = residual(i)
                    For j = 1 To size: v = v + matrix(j, i) * stepVector(j): Next j
                    model(i) = v
                Next i
                linearNorm = root.VectorNorm(model, 1, rows)
                actual = (oldNorm - newNorm) * (oldNorm + newNorm)
                predicted = (oldNorm - linearNorm) * (oldNorm + linearNorm)
                If predicted > 0# Then ratio = actual / predicted
            End If
            If mJointSphereRadius > 0# And mJointBestUse <= JOINT_SPHERE_TRUST_TARGET Then Exit Sub
            oldWidth = width
            If ratio < 0.25 Then width = 0.25 * stepNorm
            If ratio > 0.75 And stepNorm > 0.95 * width Then width = 2# * width
            parameter = parameter * oldWidth / width
            If actual > 0# Then
                x = trial
                If actual < 0.00000000001 * oldNorm ^ 2 And ratio > 0.25 Then Exit Sub
                Exit Do
            End If
        Loop While probes < maxProbes
    Loop
End Sub

' Масштабирует вклад продольной разности в пробную сборку.
Private Sub ScaleJointGradient(ByVal withMatrix As Boolean)
    Dim i As Long, j As Long
    For i = 1 To COMPONENT_COUNT: mSpatialGradient(i) = mJointGradientFraction * mSpatialGradient(i): Next i
    If Not withMatrix Then Exit Sub
    For i = 1 To COMPONENT_COUNT
        For j = 1 To COMPONENT_COUNT
            mGradientTangent(j, i) = mJointGradientFraction * mGradientTangent(j, i)
            mSlopeTangent(j, i) = mJointGradientFraction * mSlopeTangent(j, i)
        Next j
    Next i
End Sub

' Вычисляет значение и касательную нелинейного градиента на принятом поле.
Private Function PrepareJointGradientAffine(ByVal oldLambda As Double) As Boolean
    Dim i As Long, j As Long, size As Long, full() As Double, central() As Double
    Dim matrix() As Double, middle() As Double
    size = mDegreeCount + 1
    ReDim mJointGradientAnchor(1 To size), mJointGradientResidual(1 To mDegreeCount)
    ReDim mJointGradientTangent(1 To size, 1 To mDegreeCount)
    For i = 1 To mDegreeCount: mJointGradientAnchor(i) = (mAccepted(i) - mHybridSeed(i)) / mHybridScales(i): Next i
    mJointGradientAnchor(size) = (oldLambda - mHybridSeed(size)) / mHybridScales(size)
    mJointGradientBlend = False
    If Not ReadEquationSystem(mJointGradientAnchor, True, full, matrix, True) Then Exit Function
    mJointGradientBlend = True: mJointGradientFraction = 0#
    PrepareJointGradientAffine = ReadEquationSystem(mJointGradientAnchor, True, central, middle, True)
    mJointGradientBlend = False
    If Not PrepareJointGradientAffine Then Exit Function
    For i = 1 To mDegreeCount
        mJointGradientResidual(i) = full(i) - central(i)
        For j = 1 To size: mJointGradientTangent(j, i) = matrix(j, i) - middle(j, i): Next j
    Next i
End Function

' Возвращает аффинную часть продольной разности только в слабые уравнения.
Private Sub AddJointGradientAffine(ByRef expanded() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double)
    Dim i As Long, j As Long, size As Long, value As Double, column As Double, blending As Double, sum As Double
    size = mDegreeCount + 1: blending = 1# - mJointGradientFraction
    For i = 1 To mDegreeCount
        value = mJointGradientResidual(i): sum = 0#
        For j = 1 To size
            column = mJointGradientTangent(j, i)
            value = value + column * (expanded(j) - mJointGradientAnchor(j))
            If withMatrix Then sum = sum + column * mJointReflector(j)
        Next j
        residual(i) = residual(i) + blending * value
        If withMatrix Then
            For j = 1 To mDegreeCount
                jacobian(j, i) = jacobian(j, i) + blending * (mJointGradientTangent(j + 1, i) - 2# * sum * mJointReflector(j + 1))
            Next j
        End If
    Next i
End Sub

' Постепенно возвращает нелинейный остаток градиента без записи промежуточных проб.
Private Function SolveJointGradientHomotopy(ByRef root() As Double, ByVal width As Double, ByVal weight As Double, _
        ByVal oldLambda As Double, ByRef probes As Long, ByRef jacobians As Long) As Boolean
    If Not PrepareJointGradientAffine(oldLambda) Then Exit Function
    jacobians = jacobians + 2
    Dim x() As Double, prior() As Double, residual() As Double, matrix() As Double, expanded() As Double, field() As Double
    Dim pass As Long, i As Long, calls As Long, factor As Double, maximum As Double, fraction As Double, stride As Double
    Dim previous As Double, tolerance As Double, hold As Boolean, distance As Double
    x = root: prior = root: stride = 0.25
    For pass = 0 To 10
        If WallTimeExpired Then Exit For
        mJointGradientBlend = (fraction < 1#)
        mJointGradientFraction = fraction
        calls = 0: x = prior
        RefineJointTrust x, 64, calls, jacobians
        probes = probes + calls
        hold = ReadJointArcEquations(x, False, residual, matrix, True)
        mJointGradientBlend = False
        If Not hold Then Exit For
        tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
        maximum = 0#
        For i = 1 To UBound(residual): maximum = GeomMax(maximum, Abs(residual(i))): Next i
        ExpandJointCoordinates x, expanded: ReadEquationField expanded, field, factor
        distance = Sqr(SpatialFieldDistance(mAccepted, field) ^ 2 + (weight * (factor - oldLambda)) ^ 2)
        If maximum <= tolerance And distance <= 3# * width And factor >= 0# Then
            previous = fraction: prior = x
            If fraction = 1# Then root = x: SolveJointGradientHomotopy = True: Exit Function
            If pass > 0 Then stride = GeomMin(0.5, 1.5 * stride)
        Else
            If pass = 0 Then Exit For
            stride = 0.5 * stride
            If stride < 0.015625 Then Exit For
        End If
        fraction = GeomMin(1#, previous + stride)
    Next pass
End Function

' Читает продольные строки для выбора длины поправки. Полная сборка проверяется после выбора пробной точки.
' Ограничители движений и внешние усилия собираются тем же начальным вызовом, что и в полной системе.
Private Function ReadJointAxialResidual(ByRef coordinates() As Double, ByRef axial() As Double, _
        Optional ByVal axialForceOnly As Boolean = False) As Boolean
    If Not mHybridActive Or Not mUseSpatialHistory Or mAcceptedRevision <> mHybridOriginRevision Then Exit Function
    Dim count As Long: count = JOINT_GRADIENT_ROWS
    If axialForceOnly Then count = 1
    Dim rowStart As Long: rowStart = mSection.AxialGradientRowOffset
    Dim expanded() As Double, field() As Double, residual() As Double, unused() As Double, load(1 To COMPONENT_COUNT) As Double
    Dim factor As Double, point As Long, failedSide As Long, row As Long, x As Double, y As Double, weight As Double
    ReDim axial(1 To count)
    If mJointGradientBlend Or mJointNormalize Then
        ' При переходном законе и нормировании строки зависят от полной собираемой системы.
        If Not ReadJointArcEquations(coordinates, False, residual, unused, True) Then Exit Function
        For row = 1 To count: axial(row) = residual(rowStart + row): Next row
        ReadJointAxialResidual = True
        Exit Function
    End If
    RequireWallTime
    ExpandJointCoordinates coordinates, expanded: ReadEquationField expanded, field, factor
    SetControlledLoad factor, load
    mSection.StartEquations field, mExternal, residual, unused, False
    For row = 1 To count: axial(row) = residual(rowStart + row): Next row
    Dim dz As Double, dxz As Double, dyz As Double
    For point = 1 To mPointCount
        If point Mod 32 = 0 Then RequireWallTime
        mSection.CopyAxialIntegrationPoint point, x, y, weight
        If weight <> 0# Then
            mSection.PointStrain point, field, mPointStrain
            If EvaluatePointResponses(point, field, ctmStressOnly, False, failedSide, endStationsOnly:=True) <> sfcNone Then Exit Function
            dz = (mPlusStress(3) - mMinusStress(3)) / (2# * SPATIAL_HALF_STEP)
            dz = weight * dz
            axial(1) = axial(1) + dz
            If Not axialForceOnly Then
                dxz = (mPlusStress(5) - mMinusStress(5)) / (2# * SPATIAL_HALF_STEP)
                dyz = (mPlusStress(6) - mMinusStress(6)) / (2# * SPATIAL_HALF_STEP)
                dxz = weight * dxz: dyz = weight * dyz
                axial(2) = axial(2) + y * dz
                axial(3) = axial(3) + x * dz
                axial(4) = axial(4) + (-y * dxz + x * dyz)
            End If
        End If
    Next point
    RequireWallTime
    ReadJointAxialResidual = True
End Function

' Проецирует поправку на четыре уравнения продольного равновесия.
Private Function ProjectJointGradientRows(ByRef x() As Double, ByRef residual() As Double, ByRef matrix() As Double, _
        ByRef calls As Long, ByRef jacobians As Long) As Boolean
    Dim j As Long, i As Long, pass As Long, cut As Long, rowStart As Long, count As Long
    Dim rows() As Double, rhs(1 To JOINT_GRADIENT_ROWS) As Double, vector() As Double, trial() As Double, output() As Double
    Dim space As New CCoupledNullSpace, norm As Double, nextNorm As Double, tolerance As Double, reduced As Double
    count = mDegreeCount: rowStart = mSection.AxialGradientRowOffset
    ReDim rows(1 To JOINT_GRADIENT_ROWS, 1 To count)
    For pass = 1 To 8
        If WallTimeExpired Then Exit Function
        If Not ReadJointArcEquations(x, True, residual, matrix, True) Then Exit Function
        calls = calls + 1: jacobians = jacobians + 1
        tolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
        norm = 0#
        For i = 1 To JOINT_GRADIENT_ROWS
            rhs(i) = -residual(rowStart + i)
            norm = GeomMax(norm, Abs(rhs(i)))
            For j = 1 To count: rows(i, j) = matrix(j, rowStart + i): Next j
        Next i
        If norm <= 0.0001 * tolerance Then ProjectJointGradientRows = True: Exit Function
        If Not space.Prepare(rows, count, JOINT_GRADIENT_ROWS) Then Exit Function
        space.SolveTranspose rhs, vector
        reduced = 1#
        For cut = 0 To 5
            If WallTimeExpired Then Exit Function
            trial = x
            For j = 1 To count: trial(j) = x(j) + reduced * vector(j): Next j
            If Not ReadJointAxialResidual(trial, output) Then Exit Function
            calls = calls + 1: nextNorm = 0#
            For i = 1 To JOINT_GRADIENT_ROWS: nextNorm = GeomMax(nextNorm, Abs(output(i))): Next i
            If nextNorm < norm Then x = trial: Exit For
            reduced = 0.5 * reduced
        Next cut
        If cut > 5 Then Exit Function
    Next pass
End Function

' Минимизирует наибольшую невязку в совместной норме деформаций и множителя.
Private Function SolveJointGradientMinimax(ByRef trial() As Double, ByVal width As Double, ByVal weight As Double, _
        ByVal oldLambda As Double, ByRef calls As Long, ByRef jacobians As Long) As Boolean
    Dim n As Long, total As Long, j As Long, i As Long, k As Long, rowStart As Long, active As Long
    n = mDegreeCount: total = n + COMPONENT_COUNT: rowStart = mSection.AxialGradientRowOffset
    active = n - JOINT_GRADIENT_ROWS
    Dim x() As Double, residual() As Double, matrix() As Double, rows() As Double, tangent() As Double, basis() As Double
    Dim full() As Double, anchor() As Double, state() As Double, base() As Double, limits() As Double
    Dim reduced() As Double, direction() As Double, shift() As Double, attempted() As Double, nextResidual() As Double, unused() As Double
    Dim space As New CCoupledNullSpace, lp As New CCoupledMinimaxStep, factor As Double, baseLoad As Double
    Dim score As Double, nextScore As Double, best As Double, norm As Double, predicted As Double, radius As Double
    Dim value As Double, fraction As Double, distance As Double, pass As Long, cut As Long, moved As Boolean, feasible As Boolean
    ReDim basis(1 To active, 1 To n), rows(1 To JOINT_GRADIENT_ROWS, 1 To n), tangent(1 To active, 1 To total), limits(1 To active), direction(1 To n)
    ReDim shift(1 To n): ReDim attempted(1 To n)
    x = trial: anchor = mAccepted: best = 1E+100: radius = width
    If Not ProjectJointGradientRows(x, residual, matrix, calls, jacobians) Then Exit Function
    For pass = 1 To 32
        If WallTimeExpired Then Exit For
        Call ExpandJointCoordinates(x, full)
        ReadEquationField full, base, baseLoad
        score = 0#
        For i = 1 To total: score = GeomMax(score, Abs(residual(i))): Next i
        value = score / EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
        If baseLoad >= 0# And Sqr(SpatialFieldDistance(anchor, base) ^ 2 + (weight * (baseLoad - oldLambda)) ^ 2) <= 3# * width Then
            If value < best Then best = value: trial = x
            If value <= 0.99999 Then SolveJointGradientMinimax = True: Exit Function
        End If
        For i = 1 To JOINT_GRADIENT_ROWS
            For j = 1 To n: rows(i, j) = matrix(j, rowStart + i): Next j
        Next i
        If Not space.Prepare(rows, n, JOINT_GRADIENT_ROWS) Then Exit For
        space.CopyNullBasis basis
        For j = 1 To active
            For i = 1 To total
                value = 0#
                For k = 1 To n: value = value + basis(j, k) * matrix(k, i): Next k
                tangent(j, i) = value
            Next i
            For k = 1 To n: direction(k) = x(k) + basis(j, k): Next k
            ExpandJointCoordinates direction, full: ReadEquationField full, state, factor
            distance = SpatialFieldDistance(state, base)
            limits(j) = radius / GeomMax(0.0000000001, Sqr(distance ^ 2 + (weight * (factor - baseLoad)) ^ 2))
        Next j
        If Not lp.TryMinimize(tangent, residual, limits, reduced, predicted) Then Exit For
        For k = 1 To n
            value = 0#
            For j = 1 To active: value = value + basis(j, k) * reduced(j): Next j
            shift(k) = value: direction(k) = x(k) + value
        Next k
        ExpandJointCoordinates direction, full: ReadEquationField full, state, factor
        norm = SpatialFieldDistance(state, base)
        norm = Sqr(norm ^ 2 + (weight * (factor - baseLoad)) ^ 2)
        If norm <= width * 0.00000001 Then Exit For
        fraction = GeomMin(1#, radius / norm): moved = False
        For cut = 0 To 5
            If WallTimeExpired Then Exit Function
            For j = 1 To n: attempted(j) = x(j) + fraction * shift(j): Next j
            feasible = ProjectJointGradientRows(attempted, nextResidual, unused, calls, jacobians)
            If feasible Then
                ExpandJointCoordinates attempted, full: ReadEquationField full, state, factor
                distance = Sqr(SpatialFieldDistance(state, anchor) ^ 2 + (weight * (factor - oldLambda)) ^ 2)
                nextScore = 0#
                For i = 1 To total: nextScore = GeomMax(nextScore, Abs(nextResidual(i))): Next i
                If distance <= 3# * width And factor >= 0# And nextScore < score * (1# - 0.0000001) Then
                    x = attempted: residual = nextResidual: matrix = unused: moved = True
                    If cut = 0 Then radius = GeomMin(2# * width, 1.5 * radius)
                    Exit For
                End If
            End If
            fraction = 0.5 * fraction
        Next cut
        If Not moved Then
            radius = 0.25 * radius
            If radius < width * 0.0001 Then Exit For
        End If
    Next pass
    SolveJointGradientMinimax = (best <= 1#)
End Function

' Готовит нормаль деформационной полосы в масштабированных координатах корректора.
Private Function PrepareJointSlabNormal(ByVal dimension As Long) As Boolean
    ReDim mJointSlabNormal(1 To dimension)
    Dim j As Long: mJointSlabNormalSquare = 0#
    For j = 1 To mGaugeStart - 1
        mJointSlabNormal(j) = mControlProjection(j) * mHybridScales(j)
        mJointSlabNormalSquare = mJointSlabNormalSquare + mJointSlabNormal(j) * mJointSlabNormal(j)
    Next j
    PrepareJointSlabNormal = (mJointSlabNormalSquare > 0#)
End Function

' Проверяет продвижение по той же секущей независимо от силовой невязки.
Private Function JointSlabContains(ByRef field() As Double) As Boolean
    If Not mJointSlabActive Then JointSlabContains = True: Exit Function
    Dim value As Double, roundoff As Double
    value = ControlResidual(field) / mReferenceModulus
    roundoff = 0.000000001 * (mJointSlabUpper - mJointSlabLower)
    JointSlabContains = (value >= mJointSlabLower - roundoff And value <= mJointSlabUpper + roundoff)
End Function

' Выбирает продольную поправку на неизменной предыстории. Для полосы исключает одну силовую строку
' из набора независимых направлений. Укороченная проба на фиксированной плоскости использует все направления.
Private Function SolveJointAxialMinimax(ByRef trial() As Double, ByVal width As Double, ByVal maximumPasses As Long, _
        ByRef calls As Long, ByRef jacobians As Long) As Boolean
    Dim n As Long, total As Long, rows As Long, i As Long, j As Long, k As Long, pass As Long, rowStart As Long
    n = UBound(trial): total = mDegreeCount + COMPONENT_COUNT: rowStart = mSection.AxialGradientRowOffset
    rows = n: If mJointSlabActive Then rows = rows - 1
    Dim x() As Double, residual() As Double, matrix() As Double, tangent() As Double, basis() As Double, axis() As Double
    Dim full() As Double, anchor() As Double, state() As Double, base() As Double, limits() As Double, metric() As Double
    Dim reduced() As Double, direction() As Double, shift() As Double, attempted() As Double, nextResidual() As Double
    Dim space As New CCoupledNullSpace, lp As New CCoupledMinimaxStep, factor As Double, baseLoad As Double, metricScale As Double
    Dim score As Double, nextScore As Double, best As Double, norm As Double, predicted As Double, radius As Double
    Dim value As Double, fraction As Double, distance As Double, cut As Long, moved As Boolean, feasible As Boolean
    Dim planes() As Double, bounds(1 To 2) As Double, regularized As Boolean
    ReDim basis(1 To rows, 1 To n), axis(1 To 1, 1 To n), tangent(1 To rows, 1 To total), limits(1 To rows), direction(1 To n)
    ReDim shift(1 To n), attempted(1 To n)
    x = trial: anchor = mAccepted: best = 1E+100: radius = width
    BuildAxialJointMetric n, metric, metricScale
    If Not ProjectAxialBalance(x, residual, matrix, False, calls, jacobians) Then Exit Function
    Dim rates(1 To 7) As Double, previous As Double, previousRadius As Double
    For pass = 1 To maximumPasses
        If WallTimeExpired Then Exit For
        ExpandJointCoordinates x, full: ReadEquationField full, base, baseLoad
        score = 0#
        For i = 1 To total: score = GeomMax(score, Abs(residual(i))): Next i
        value = score / EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
        If baseLoad >= 0# And JointSlabContains(base) And SpatialFieldDistance(anchor, base) <= 3# * width Then
            If value < best Then best = value: trial = x
            If value <= 0.99999 Then SolveJointAxialMinimax = True: Exit Function
        End If
        If mJointSlabActive And best < 1E+100 Then
            If AxialProgressDeferred(rates, previous, previousRadius, pass, best, radius / width, maximumPasses) Then Exit For
        End If
        calls = calls + 1: jacobians = jacobians + 1
        If Not ReadJointArcEquations(x, True, residual, matrix, True) Then Exit For
        If mJointSlabActive Then
            For j = 1 To n: axis(1, j) = matrix(j, rowStart + 1): Next j
            If Not space.Prepare(axis, n, 1) Then Exit For
            space.CopyNullBasis basis
        Else
            For j = 1 To n: basis(j, j) = 1#: Next j
        End If
        PrepareAxialJointBasis space, matrix, basis, metric, metricScale, base, x, radius, tangent, limits
        regularized = False
        If mJointSlabActive Then
            If Not JointSlabContains(base) Then Exit For
            BuildJointSlabPlanes basis, base, width, planes, bounds
            regularized = lp.TryRegularizedSlabStep(tangent, residual, limits, planes, bounds, reduced, predicted)
            If Not regularized Then
                If Not lp.TryMinimizeConstrained(tangent, residual, limits, planes, bounds, 2, reduced, predicted) Then Exit For
            End If
        Else
            If Not lp.TryMinimize(tangent, residual, limits, reduced, predicted) Then Exit For
        End If
TryDirection:
        For k = 1 To n
            value = 0#
            For j = 1 To rows: value = value + basis(j, k) * reduced(j): Next j
            shift(k) = value: direction(k) = x(k) + value
        Next k
        ExpandJointCoordinates direction, full: ReadEquationField full, state, factor
        norm = SpatialFieldDistance(state, base)
        If norm <= width * 0.00000001 Then Exit For
        fraction = GeomMin(1#, radius / norm): moved = False
        For cut = 0 To 5
            If WallTimeExpired Then Exit Function
            For j = 1 To n: attempted(j) = x(j) + fraction * shift(j): Next j
            feasible = ProjectAxialBalance(attempted, nextResidual, matrix, True, calls, jacobians)
            If feasible Then
                ExpandJointCoordinates attempted, full: ReadEquationField full, state, factor
                distance = SpatialFieldDistance(state, anchor)
                nextScore = 0#
                For i = 1 To total: nextScore = GeomMax(nextScore, Abs(nextResidual(i))): Next i
                If distance <= 3# * width And factor >= 0# And JointSlabContains(state) And nextScore < score * (1# - 0.0000001) Then
                    x = attempted: residual = nextResidual: moved = True
                    If cut = 0 Then radius = GeomMin(2# * width, 1.5 * radius)
                    Exit For
                End If
            End If
            fraction = 0.5 * fraction
        Next cut
        If Not moved And regularized Then
            regularized = False
            If lp.TryMinimizeConstrained(tangent, residual, limits, planes, bounds, 2, reduced, predicted) Then GoTo TryDirection
            Exit For
        End If
        If Not moved Then
            radius = 0.25 * radius
            If radius < width * 0.0001 Then Exit For
        End If
    Next pass
    SolveJointAxialMinimax = (best <= 1#)
End Function

' Восстанавливает осевую строку по направлению, касательному к полосе продвижения.
' Пробы читают только осевой остаток. Успех требует повторного чтения всех уравнений.
Private Function ProjectAxialBalance(ByRef x() As Double, ByRef residual() As Double, ByRef available() As Double, _
        ByVal hasMatrix As Boolean, ByRef calls As Long, ByRef jacobians As Long) As Boolean
    Dim row As Long, count As Long, pass As Long, cut As Long, i As Long, reused As Long
    Dim matrix() As Double, ignored() As Double, trial() As Double, vector() As Double, axial() As Double
    Dim columns() As Double, rhs(1 To 1) As Double, space As New CCoupledNullSpace
    Dim current As Double, nextValue As Double, tolerance As Double, fraction As Double, ratio As Double, product As Double
    Dim cached As Boolean, moved As Boolean, alongChord As Boolean
    If WallTimeExpired Then Exit Function
    calls = calls + 1
    If Not ReadJointArcEquations(x, False, residual, ignored, True) Then Exit Function
    If Not mJointSlabActive Then ProjectAxialBalance = True: Exit Function
    count = UBound(x): ReDim columns(1 To 1, 1 To count), trial(1 To count)
    row = mSection.AxialGradientRowOffset + 1: cached = hasMatrix
    For pass = 1 To 8
        If WallTimeExpired Then Exit Function
        tolerance = AXIAL_ROW_RELATIVE_TOLERANCE * EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
        current = residual(row)
        If Abs(current) <= tolerance Then ProjectAxialBalance = True: Exit Function
        alongChord = cached
        If cached Then
            matrix = available: cached = False
        ElseIf reused > 0 Then
            alongChord = True
        Else
            calls = calls + 1: jacobians = jacobians + 1
            If Not ReadJointArcEquations(x, True, residual, matrix, True) Then Exit Function
            current = residual(row)
        End If
        If reused = 0 Then
            product = 0#
            For i = 1 To count
                columns(1, i) = matrix(i, row)
                product = product + mJointSlabNormal(i) * columns(1, i)
            Next i
            product = product / mJointSlabNormalSquare
            For i = 1 To count: columns(1, i) = columns(1, i) - product * mJointSlabNormal(i): Next i
            If Not space.Prepare(columns, count, 1) Then Exit Function
            rhs(1) = -current: space.SolveTranspose rhs, vector
        End If
        fraction = 1#: moved = False
        For cut = 0 To 5
            If WallTimeExpired Then Exit Function
            For i = 1 To count: trial(i) = x(i) + fraction * vector(i): Next i
            calls = calls + 1
            If ReadJointAxialResidual(trial, axial, axialForceOnly:=True) Then
                nextValue = axial(1)
                If Abs(nextValue) < Abs(current) Then moved = True: Exit For
            End If
            fraction = 0.5 * fraction
        Next cut
        If moved Then
            x = trial: residual(row) = nextValue
            If Abs(nextValue) <= AXIAL_ROW_RELATIVE_TOLERANCE * EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance) Then
                calls = calls + 1
                If Not ReadJointArcEquations(x, False, residual, ignored, True) Then Exit Function
                nextValue = residual(row)
                If Abs(nextValue) <= AXIAL_ROW_RELATIVE_TOLERANCE * EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance) Then
                    ProjectAxialBalance = True: Exit Function
                End If
            End If
            If cut < 3 And reused < 3 And Abs(nextValue) < 0.8 * Abs(current) Then
                ratio = fraction * nextValue / (current - nextValue) ' Секущая измерена по тому же направлению поправки.
                For i = 1 To count: vector(i) = ratio * vector(i): Next i
                reused = reused + 1
            Else
                reused = 0
            End If
        Else
            If Not alongChord Then Exit Function
            reused = 0
        End If
    Next pass
End Function

' Переносит норму деформаций в координаты корректора. При фиксированной плоскости исключает её нормаль.
Private Sub BuildAxialJointMetric(ByVal count As Long, ByRef metric() As Double, ByRef metricScale As Double)
    PrepareSpatialArcMetric
    Dim n As Long, dofs As Long, i As Long, j As Long, full() As Double, product() As Double, square As Double
    n = mDegreeCount + 1: dofs = mGaugeStart - 1
    ReDim full(1 To n, 1 To n)
    For j = 1 To dofs
        For i = 1 To dofs: full(i, j) = mSpatialArcMetric(i, j) * mHybridScales(i) * mHybridScales(j): Next i
    Next j
    If mJointSlabActive Then
        metric = full
    Else
        ReDim product(1 To n), metric(1 To count, 1 To count)
        For i = 1 To n
            For j = 1 To n: product(i) = product(i) + full(i, j) * mJointReflector(j): Next j
            square = square + product(i) * mJointReflector(i)
        Next i
        For j = 2 To n
            For i = 2 To n
                metric(i - 1, j - 1) = full(i, j) - 2# * (product(i) * mJointReflector(j) + product(j) * mJointReflector(i)) _
                    + 4# * square * mJointReflector(i) * mJointReflector(j)
            Next i
        Next j
    End If
    metricScale = 0#
    For i = 1 To count: metricScale = GeomMax(metricScale, Abs(metric(i, i))): Next i
End Sub

' Строит касательную и длины направлений из одного отражателя. Почти нулевые нормы вычисляет по полям.
Private Sub PrepareAxialJointBasis(ByVal space As CCoupledNullSpace, ByRef matrix() As Double, ByRef basis() As Double, _
        ByRef metric() As Double, ByVal metricScale As Double, ByRef base() As Double, ByRef x() As Double, ByVal radius As Double, _
        ByRef tangent() As Double, ByRef limits() As Double)
    Dim n As Long, i As Long, j As Long, k As Long, row As Long, drop As Long, norm As Double, value As Double, square As Double
    Dim normal() As Double, product() As Double, direction() As Double, full() As Double, field() As Double, factor As Double
    n = UBound(x): ReDim normal(1 To n), product(1 To n), direction(1 To n)
    If mJointSlabActive Then
        drop = 1: space.CopySingleReflector normal
        For i = 1 To n
            For j = 1 To n: product(i) = product(i) + metric(i, j) * normal(j): Next j
            norm = norm + product(i) * normal(i)
        Next i
    End If
    For i = 1 To UBound(tangent, 2)
        value = 0#
        If mJointSlabActive Then
            For k = 1 To n: value = value + normal(k) * matrix(k, i): Next k
        End If
        For j = 1 To UBound(limits)
            row = j + drop: tangent(j, i) = matrix(row, i) - 2# * normal(row) * value
        Next j
    Next i
    For j = 1 To UBound(limits)
        row = j + drop
        square = metric(row, row) - 4# * normal(row) * product(row) + 4# * norm * normal(row) ^ 2
        If square <= 0.000000001 * metricScale Then
            For k = 1 To n: direction(k) = x(k) + basis(j, k): Next k
            ExpandJointCoordinates direction, full: ReadEquationField full, field, factor
            square = SpatialFieldDistance(field, base) ^ 2
        End If
        limits(j) = radius / GeomMax(0.0000000001, Sqr(GeomMax(0#, square)))
    Next j
End Sub

' Переводит остаток продвижения в два линейных ограничения для поправки.
Private Sub BuildJointSlabPlanes(ByRef basis() As Double, ByRef field() As Double, ByVal width As Double, _
        ByRef planes() As Double, ByRef bounds() As Double)
    Dim j As Long, k As Long, value As Double
    ReDim planes(1 To UBound(basis, 1), 1 To 2)
    value = ControlResidual(field) / mReferenceModulus
    bounds(1) = GeomMax(0#, (mJointSlabUpper - value) / width)
    bounds(2) = GeomMax(0#, (value - mJointSlabLower) / width)
    For j = 1 To UBound(basis, 1)
        value = 0#
        For k = 1 To mGaugeStart - 1: value = value + basis(j, k) * mJointSlabNormal(k): Next k
        planes(j, 1) = value / width: planes(j, 2) = -planes(j, 1)
    Next j
End Sub

' Оценивает достижимость допуска по лучшему сокращению остатка на единицу радиуса.
' Недостаточный прогноз возвращает управление продолжению для другой поправки.
Private Function AxialProgressDeferred(ByRef rates() As Double, ByRef previous As Double, ByRef previousRadius As Double, _
        ByVal pass As Long, ByVal best As Double, ByVal radius As Double, ByVal maximumPasses As Long) As Boolean
    If previousRadius > 0# Then rates(1 + ((pass - 2) Mod 7)) = GeomMax(0#, previous - best) / previousRadius
    previous = best: previousRadius = radius
    If pass < 8 Or best <= 1.25 Or radius > 0.015625 Then Exit Function
    Dim i As Long, reduction As Double
    For i = 1 To 7: reduction = GeomMax(reduction, rates(i)): Next i
    AxialProgressDeferred = (best - 1# > 2# * radius * reduction * GeomMax(1#, maximumPasses - pass))
End Function

' Подготавливает строки двух материальных координат по трём продольным станциям.
Friend Function PrepareJointMaterialMetric(ByRef current() As Double, ByRef incoming() As Double, _
        ByVal radius As Double) As Boolean
    mJointMaterialRowCount = 0: mJointConcreteArea = 0#
    If Not mUseSpatialHistory Or radius <= 0# Then Exit Function
    Dim distance As Double: distance = SpatialFieldDistance(incoming, current)
    If distance <= 0# Then Exit Function
    Dim advance As Double: advance = 0.001 * radius / distance
    Dim probe() As Double, i As Long, side As Long, point As Long, offset As Long, size As Long
    Dim strain(1 To 6) As Double, tensile(1 To 6) As Double, compressive(1 To 6) As Double
    Dim area As Double, x As Double, y As Double, weight As Double, response As CCoupledReinforcedResponse
    Dim first As Double, mix As Double, kinematics(1 To 6) As Double, j As Long, t As Double, c As Double
    Dim low(1 To 6) As Long, high(1 To 6) As Long
    low(1) = 1: low(2) = 2: low(3) = 4: low(4) = 3: low(5) = 6: low(6) = 8
    high(1) = 1: high(2) = 2: high(3) = 5: high(4) = 3: high(5) = 7: high(6) = 9
    size = mGaugeStart - 1: probe = current
    For i = 1 To mDegreeCount: probe(i) = current(i) + advance * (current(i) - incoming(i)): Next i
    If Not mJointMaterialKinematicsReady Then
        mSection.CopySpatialStrainCoefficients SPATIAL_HALF_STEP, mJointMaterialKinematics
        ReDim mJointMaterialRows(1 To size, 1 To 6 * mSection.ConcretePointCount)
        mJointMaterialKinematicsReady = True
    End If
    For point = 1 To mSection.ConcretePointCount
        mSection.Point point, x, y, area
        If area <> 0# Then
            mJointConcreteArea = mJointConcreteArea + 3# * area
            weight = Sqr(area): offset = 9 * (point - 1)
            For side = -1 To 1
                Set response = YieldResponse(side)
                YieldStrain point, side, probe, strain
                If Not response.ReadASDCoordinateGradients(point, strain, tensile, compressive) Then GoTo Unavailable
                mix = 0.5 * (side + 1)
                For i = 1 To size
                    For j = 1 To 6
                        first = mJointMaterialKinematics(i, offset + low(j))
                        kinematics(j) = first + mix * (mJointMaterialKinematics(i, offset + high(j)) - first)
                    Next j
                    t = 0#: c = 0#
                    For j = 1 To 6
                        t = t + tensile(j) * kinematics(j): c = c + compressive(j) * kinematics(j)
                    Next j
                    mJointMaterialRows(i, mJointMaterialRowCount + 1) = weight * t
                    mJointMaterialRows(i, mJointMaterialRowCount + 2) = weight * c
                Next i
                mJointMaterialRowCount = mJointMaterialRowCount + 2
            Next side
        End If
    Next point
    PrepareJointMaterialMetric = (mJointConcreteArea > 0#)
    Exit Function
Unavailable:
    mJointMaterialRowCount = 0: mJointConcreteArea = 0#
End Function

' Добавочный квадрат и двойственная строка для той же линейной формы.
Private Function JointMaterialMetricSquare(ByRef movement() As Double, ByRef projection() As Double, _
        Optional ByVal project As Boolean = False) As Double
    Dim size As Long, row As Long, i As Long, value As Double, normalization As Double
    If project Then ReDim projection(1 To mDegreeCount)
    If mJointMaterialRowCount = 0 Or mJointConcreteArea <= 0# Then Exit Function
    size = mGaugeStart - 1: normalization = 1# / mJointConcreteArea
    For row = 1 To mJointMaterialRowCount
        value = 0#
        For i = 1 To size: value = value + mJointMaterialRows(i, row) * movement(i): Next i
        JointMaterialMetricSquare = JointMaterialMetricSquare + value * value
        If project Then
            value = value * normalization
            For i = 1 To size: projection(i) = projection(i) + mJointMaterialRows(i, row) * value: Next i
        End If
    Next row
    JointMaterialMetricSquare = JointMaterialMetricSquare * normalization
End Function

' Полная метрика шага складывается из тензорной нормы и роста двух координат ASD.
Friend Function JointMaterialDistance(ByRef first() As Double, ByRef second() As Double) As Double
    Dim movement() As Double, unused() As Double, i As Long, square As Double
    ReDim movement(1 To mDegreeCount)
    For i = 1 To mDegreeCount: movement(i) = second(i) - first(i): Next i
    square = ArcPhysicalSquare(movement, unused) + JointMaterialMetricSquare(movement, unused)
    JointMaterialDistance = Sqr(GeomMax(0#, square))
End Function

' Строит нормаль плоскости из выбранного приращения деформаций.
Friend Function JointMaterialDirection(ByRef previous() As Double, ByRef current() As Double, _
        ByRef movement() As Double, ByRef projection() As Double, ByRef center As Double, ByRef width As Double) As Boolean
    Dim extra() As Double, square As Double, i As Long, change As Double, denominator As Double
    square = ArcPhysicalSquare(movement, projection, True) + JointMaterialMetricSquare(movement, extra, True)
    If square <= 0# Then Exit Function
    denominator = Sqr(square): center = 0#
    For i = 1 To mGaugeStart - 1
        projection(i) = (projection(i) + extra(i)) / denominator
        change = change + projection(i) * (current(i) - previous(i))
    Next i
    If change = 0# Then Exit Function
    For i = 1 To mGaugeStart - 1
        projection(i) = Sgn(change) * projection(i)
        center = center + projection(i) * current(i)
    Next i
    width = Abs(change)
    JointMaterialDirection = True
End Function

' Проверяет ориентацию приращения в дополненной метрике вместе с изменением нагрузки.
Friend Function JointMaterialAdvances(ByRef previous() As Double, ByRef current() As Double, _
        ByRef candidate() As Double, ByVal previousLoad As Double, ByVal currentLoad As Double, _
        ByVal factor As Double, ByVal weight As Double) As Boolean
    Dim incoming() As Double, row() As Double, center As Double, width As Double, advance As Double, i As Long
    incoming = current
    For i = 1 To mDegreeCount: incoming(i) = current(i) - previous(i): Next i
    If Not JointMaterialDirection(previous, current, incoming, row, center, width) Then Exit Function
    advance = weight * weight * (currentLoad - previousLoad) * (factor - currentLoad)
    For i = 1 To mGaugeStart - 1: advance = advance + width * row(i) * (candidate(i) - current(i)): Next i
    JointMaterialAdvances = (advance > 0#)
End Function

' Строит предельное направление по последовательности читающих проб со стороны движения.
' Однопроходный прогноз не требует повторной сходимости направления; физическое равновесие проверяет корректор.
Friend Function PredictJointArcPlane(ByRef offset() As Double, ByRef direction() As Double, _
        ByRef previous() As Double, ByRef current() As Double, ByVal factor As Double, ByVal requested As Double, _
        ByVal fraction As Double, ByRef field() As Double, ByRef estimate As Double, ByRef row() As Double, _
        ByRef target As Double, ByRef passes As Long, ByRef change As Double, Optional ByVal loadWeight As Double = 0#, _
        Optional ByVal previousFactor As Double = 0#, Optional ByVal singlePass As Boolean = False) As Boolean
    Dim movement() As Double, forward() As Double, width As Double, origin As Double, degree As Long, size As Long
    Dim matrix() As Double, tangent() As Double, load(1 To COMPONENT_COUNT) As Double, length As Double
    movement = current
    For degree = 1 To mDegreeCount: movement(degree) = current(degree) - previous(degree): Next degree
    If loadWeight > 0# Then
        If Not JointMaterialDirection(previous, current, movement, row, origin, width) Then Exit Function
    Else
        If Not SelectSpatialDirectionControl(previous, current, movement, row, origin, width) Then Exit Function
    End If
    ResetSolveState
    ConfigureControlledLoad offset, direction
    mControlActive = True: mControlProjection = row: mTargetControl = origin
    mArcLoadProjection = 0#: mSpatialArcRadius = 0#: Set mFieldConstraint = Nothing
    Dim physicalWidth As Double, loadChange As Double, previousEstimate As Double
    If loadWeight > 0# Then
        physicalWidth = width: loadChange = factor - previousFactor
        width = Sqr(physicalWidth * physicalWidth + (loadWeight * loadChange) ^ 2)
        For degree = 1 To mGaugeStart - 1: mControlProjection(degree) = row(degree) * physicalWidth / width: Next degree
        mArcLoadProjection = loadWeight * loadWeight * loadChange / width
        estimate = factor + requested / width * loadChange
    End If
    SetControlledLoad factor, load
    field = current
    For degree = 1 To mDegreeCount
        movement(degree) = requested / width * movement(degree)
        field(degree) = current(degree) + movement(degree)
    Next degree
    Dim oldForecast() As Double, passLimit As Long: size = mDegreeCount + 1
    passLimit = 8: If singlePass Then passLimit = 1
    For passes = 1 To passLimit
        forward = current
        For degree = 1 To mDegreeCount: forward(degree) = current(degree) + fraction * movement(degree): Next degree
        If Not Evaluate(forward, True, recordTrial:=False, forceEquationsOnly:=True) Then Exit Function
        BuildControlledMatrix matrix, size, forward
        ReDim tangent(1 To size): tangent(size) = requested * mReferenceModulus
        If Not mSystem.Factor(matrix, size) Then Exit Function
        If Not mSystem.SolveFactored(tangent) Then Exit Function
        oldForecast = field: previousEstimate = estimate
        For degree = 1 To mDegreeCount: field(degree) = current(degree) + tangent(degree): Next degree
        If loadWeight > 0# Then
            length = JointMaterialDistance(current, field)
            length = Sqr(length * length + (loadWeight * tangent(size)) ^ 2)
        Else
            length = SpatialFieldDistance(current, field)
        End If
        If length <= 0# Then Exit Function
        For degree = 1 To mDegreeCount
            movement(degree) = requested / length * tangent(degree)
            field(degree) = current(degree) + movement(degree)
        Next degree
        estimate = factor + requested / length * tangent(size)
        If loadWeight > 0# Then
            change = JointMaterialDistance(oldForecast, field)
            change = Sqr(change * change + (loadWeight * (previousEstimate - estimate)) ^ 2)
        Else
            change = SpatialFieldDistance(oldForecast, field)
        End If
        change = change / requested
        If change < 0.00001 Then Exit For
    Next passes
    If singlePass Then passes = GeomMin(passes, 1)
    If estimate <= 0# Or (Not singlePass And passes > passLimit) Then Exit Function
    If loadWeight > 0# Then
        PredictJointArcPlane = JointMaterialDirection(current, field, movement, row, target, width)
    Else
        PredictJointArcPlane = SelectSpatialDirectionControl(current, field, movement, row, target, width)
    End If
End Function

' Строит локальный прогноз роста сжатия по касательной и ограниченным силовым остаткам.
Friend Function ForecastCompression(ByRef base() As Double, ByRef direction() As Double, ByRef previous() As Double, _
        ByRef current() As Double, ByVal factor As Double, ByVal radius As Double, ByVal point As Long, ByVal side As Long, _
        ByVal materialBound As Double, ByVal absolute As Double, ByVal relative As Double, ByRef field() As Double, _
        ByRef forecastLoad As Double, ByRef materialGain As Double, Optional ByVal neutralDirection As Boolean = False) As Boolean
    Const MAX_PLANES As Long = 8
    If WallTimeExpired Or mHybridActive Then Exit Function
    ResetSolveState
    On Error GoTo Failed
    ConfigureControlledLoad base, direction
    mControlActive = True: mConsistentControl = False: mArcLoadProjection = 0#: mSpatialArcRadius = 0#
    If Not PrepareHybridScales() Then Exit Function
    Dim size As Long, physical As Long, free As Long, load(1 To COMPONENT_COUNT) As Double
    size = mDegreeCount + 1: physical = mGaugeStart - 1: free = physical - GAUGE_COUNT
    Dim zero() As Double, secant() As Double, phase() As Double, width As Double, coordinate As Double
    ReDim mHybridSeed(1 To size), zero(1 To size), secant(1 To mDegreeCount)
    Dim j As Long, i As Long, k As Long
    For j = 1 To mDegreeCount
        mHybridSeed(j) = current(j): secant(j) = current(j) - previous(j)
    Next j
    If Not SelectSpatialDirectionControl(previous, current, secant, phase, coordinate, width) Then Exit Function
    mControlProjection = phase: mTargetControl = coordinate
    mHybridSeed(size) = factor: mHybridOriginRevision = mAcceptedRevision
    mHybridAbsoluteTolerance = absolute: mHybridRelativeTolerance = relative
    ActivateHybridContext
    Set mScalarControl = CreateASDCompressionConstraint(point, side, materialBound)
    If mScalarControl Is Nothing Then GoTo Finished
    Dim raw() As Double, tangent() As Double, full() As Double, reduced() As Double, resultant() As Double
    Dim orientation As Long: If Not neutralDirection Then orientation = 1
    If Not ReadEquationSystem(zero, True, raw, tangent, True, centeredProbe:=True, steelOrientation:=orientation) Then GoTo Finished
    resultant = mTrialResultants
    SetControlledLoad factor, load
    Dim forceTolerance As Double, forceScale As Double, area As Double, length As Double, bound As Double
    forceTolerance = EquilibriumTolerance(absolute, relative)
    mSection.CopyResultantResidualScales area, length
    Dim projection() As Double, derivative As Double, position As Long, rows As Long
    mSection.CopyResultantResidualProjection projection
    ' Масштабируем слабые уравнения и отдельно включаем все шесть физических усилий.
    rows = physical + COMPONENT_COUNT
    ReDim full(1 To size, 1 To rows + 2)
    ReDim Preserve raw(1 To rows)
    For i = 1 To physical
        raw(i) = raw(i) / forceTolerance
        For j = 1 To size: full(j, i) = tangent(j, i) / forceTolerance: Next j
    Next i
    For k = 1 To COMPONENT_COUNT
        position = physical + k: forceScale = area * forceTolerance
        If k >= 2 And k <= 4 Then forceScale = forceScale * length
        raw(position) = (resultant(k) - load(k)) / forceScale
        For j = 1 To size
            derivative = 0#
            For i = 1 To physical: derivative = derivative + projection(i, k) * full(j, i): Next i
            full(j, position) = derivative
        Next j
    Next k
    For j = 1 To physical
        full(j, rows + 1) = tangent(j, size) / mReferenceModulus
        full(j, rows + 2) = phase(j) * mHybridScales(j) / radius
    Next j
    PrepareSpatialArcMetric
    Dim basis As New CCoupledMinimaxBasis
    If Not basis.Prepare(physical, GAUGE_COUNT, tangent, mSpatialArcMetric, mHybridScales) Then GoTo Finished
    basis.Reduce full, radius, reduced
    Dim count As Long: count = UBound(reduced, 1)
    Dim planes() As Double, limits() As Double, objective() As Double, origin(1 To 1) As Double
    ReDim planes(1 To count, 1 To 2 * rows + 1 + MAX_PLANES), limits(1 To 2 * rows + 1 + MAX_PLANES)
    ReDim objective(1 To count, 1 To 1)
    bound = 1#
    For i = 1 To rows: bound = GeomMax(bound, Abs(raw(i))): Next i
    For i = 1 To rows
        limits(i) = bound - raw(i): limits(i + rows) = bound + raw(i)
        For j = 1 To count
            planes(j, i) = reduced(j, i): planes(j, i + rows) = -reduced(j, i)
        Next j
    Next i
    Dim planeCount As Long, widths() As Double, optimum() As Double, expanded() As Double, lp As New CCoupledMinimaxStep
    Dim predicted As Double, norm As Double, share As Double, attempt As Long
    planeCount = 2 * rows + 1: ReDim widths(1 To count)
    For j = 1 To count
        planes(j, planeCount) = -reduced(j, rows + 2)
        objective(j, 1) = -reduced(j, rows + 1)
        origin(1) = origin(1) + Abs(objective(j, 1))
        widths(j) = -1#
    Next j
    If origin(1) <= 0# Then GoTo Finished
    ' Двигаемся вперёд по последней секущей внутри локальной области, ограничивая изменение множителя.
    For j = 1 To free: widths(j) = 1#: Next j
    widths(count) = 0.04 * factor / mHybridScales(size)
    For attempt = 0 To MAX_PLANES
        If WallTimeExpired Then GoTo Finished
        If Not lp.TryMinimizeConstrained(objective, origin, widths, planes, limits, planeCount, optimum, predicted) Then GoTo Finished
        norm = 0#
        For j = 1 To free: norm = norm + optimum(j) ^ 2: Next j
        norm = Sqr(norm)
        If norm <= 1# + 0.00000001 Or attempt = MAX_PLANES Then Exit For
        planeCount = planeCount + 1: limits(planeCount) = 1#
        For j = 1 To free: planes(j, planeCount) = optimum(j) / norm: Next j
    Next attempt
    If norm <= 0# Then GoTo Finished
    share = 1# / GeomMax(1#, norm)
    materialGain = share * (origin(1) - predicted)
    If materialGain <= 0# Then GoTo Finished
    For j = 1 To count: optimum(j) = optimum(j) * share: Next j
    basis.Expand optimum, radius, expanded
    ReadEquationField expanded, field, forecastLoad
    ForecastCompression = (forecastLoad > 0#)
Finished:
    Set mScalarControl = Nothing: mHybridActive = False
    Exit Function
Failed:
    Dim number As Long, originName As String, description As String
    number = Err.number: originName = Err.source: description = Err.description
    Set mScalarControl = Nothing: mHybridActive = False
    Err.Raise number, originName, description
End Function


' Восстанавливает пробу по точному полю от прежней принятой истории. Поле не уточняется.
' После полной проверки возвращает контролируемый множитель и уравнение для последующих оценок точности.
Friend Function TryRestoreControlledTrial(ByRef offset() As Double, ByRef direction() As Double, ByRef projection() As Double, _
        ByVal coordinate As Double, ByVal factor As Double, ByRef field() As Double, ByVal absolute As Double, _
        ByVal relative As Double) As Boolean
    If Not TryRestoreGuidedEquilibrium(offset, direction, projection, coordinate, factor, field, absolute, relative) Then Exit Function
    ConfigureControlledLoad offset, direction
    mControlActive = True: mConsistentControl = False: mArcLoadProjection = 0#: mSpatialArcRadius = 0#
    mControlProjection = projection: mTargetControl = coordinate
    Dim load(1 To COMPONENT_COUNT) As Double
    SetControlledLoad factor, load
    mTrialLambda = factor
    TryRestoreControlledTrial = True
End Function


' Измеряет длину упругого поля для единичной переменной нагрузки.
Friend Function JointElasticWeight(ByRef direction() As Double) As Double
    Dim concrete() As Double, forces() As Double, steel() As Double, value As Variant, field() As Double, zero() As Double
    If Not mSection.Solve(direction(1), direction(2), direction(3), direction(4), direction(5), direction(6), _
            concrete, forces, steel, value) Then Exit Function
    field = value: ReDim zero(1 To UBound(field))
    JointElasticWeight = SpatialFieldDistance(zero, field)
End Function


' Задаёт точную сферу вокруг принятого поля. Координаты связей остаются свободными.
Private Function PrepareJointSphere(ByRef seed() As Double, ByVal seedLambda As Double, _
        ByVal anchorLambda As Double, ByVal radius As Double, ByVal weight As Double) As Boolean
    Dim movement() As Double, normal() As Double, trial() As Double
    Dim i As Long, extent As Double, share As Double, predictedLambda As Double, size As Long
    size = mDegreeCount + 1: ReDim movement(1 To mDegreeCount), mJointSphereSeed(1 To size)
    For i = 1 To mDegreeCount: movement(i) = seed(i) - mAccepted(i): Next i
    extent = Sqr(ArcPhysicalSquare(movement, normal, True) + (weight * (seedLambda - anchorLambda)) ^ 2)
    If extent <= 0# Then Exit Function
    ReDim Preserve normal(1 To mDegreeCount)
    share = radius / extent: trial = mAccepted
    For i = 1 To mDegreeCount: trial(i) = trial(i) + share * movement(i): Next i
    predictedLambda = anchorLambda + share * (seedLambda - anchorLambda)
    mControlProjection = normal
    mArcLoadProjection = weight * weight * (seedLambda - anchorLambda)
    mTargetControl = mArcLoadProjection * predictedLambda
    For i = 1 To mDegreeCount: mTargetControl = mTargetControl + normal(i) * trial(i): Next i
    If Not PrepareJointPlane(trial, predictedLambda) Then Exit Function
    For i = 1 To mDegreeCount
        mJointSphereSeed(i) = (trial(i) - mAccepted(i)) / mHybridScales(i)
        mHybridSeed(i) = mAccepted(i)
    Next i
    mJointSphereSeed(size) = (predictedLambda - anchorLambda) / mHybridScales(size)
    mHybridSeed(size) = anchorLambda
    mJointSphereRadius = radius: mJointSphereWeight = weight * weight
    PrepareJointSphere = True
End Function

' Отображает приращение из касательной плоскости на сферу и подготавливает производную отображения.
Private Sub MapJointSphere(ByRef expanded() As Double, ByVal withJacobian As Boolean, _
        ByRef radial() As Double, ByRef projectedNormal() As Double, ByRef stretch As Double)
    Dim movement() As Double, normal() As Double, extent As Double, loadMove As Double
    Dim size As Long, i As Long, reflected As Double
    size = mDegreeCount + 1: ReDim movement(1 To mDegreeCount)
    For i = 1 To mDegreeCount
        expanded(i) = expanded(i) + mJointSphereSeed(i)
        movement(i) = mHybridScales(i) * expanded(i)
    Next i
    expanded(size) = expanded(size) + mJointSphereSeed(size): loadMove = mHybridScales(size) * expanded(size)
    extent = ArcPhysicalSquare(movement, normal, withJacobian) + mJointSphereWeight * loadMove * loadMove
    stretch = mJointSphereRadius / Sqr(extent)
    If withJacobian Then
        radial = expanded: ReDim Preserve normal(1 To size): ReDim projectedNormal(1 To mDegreeCount)
        normal(size) = mJointSphereWeight * loadMove
        For i = 1 To size
            normal(i) = normal(i) * mHybridScales(i) / extent
            reflected = reflected + normal(i) * mJointReflector(i)
        Next i
        For i = 1 To mDegreeCount
            projectedNormal(i) = normal(i + 1) - 2# * reflected * mJointReflector(i + 1)
        Next i
    End If
    For i = 1 To size: expanded(i) = stretch * expanded(i): Next i
End Sub

' Возвращает производную множителя нагрузки по координатам точной сферы.
Private Function JointSphereLoadDerivative(ByVal index As Long, ByRef radial() As Double, _
        ByRef projectedNormal() As Double, ByVal stretch As Double) As Double
    Dim size As Long: size = mDegreeCount + 1
    JointSphereLoadDerivative = -2# * mJointReflector(size) * mJointReflector(index + 1)
    If index = mDegreeCount Then JointSphereLoadDerivative = 1# + JointSphereLoadDerivative
    JointSphereLoadDerivative = mHybridScales(size) * stretch * _
        (JointSphereLoadDerivative - radial(size) * projectedNormal(index))
End Function

' В точке равновесия сохраняет касательную сферы для штатной оценки погрешности нагрузки.
Private Sub RetainJointSphereLinearization(ByRef field() As Double, ByVal factor As Double, ByVal anchorLambda As Double)
    Dim movement() As Double, squared As Double, loadMove As Double, i As Long
    ReDim movement(1 To mDegreeCount)
    For i = 1 To mDegreeCount: movement(i) = field(i) - mAccepted(i): Next i
    loadMove = factor - anchorLambda
    squared = ArcPhysicalSquare(movement, mControlProjection, True) + mJointSphereWeight * loadMove * loadMove
    ReDim Preserve mControlProjection(1 To mDegreeCount)
    mArcLoadProjection = mJointSphereWeight * loadMove / mJointSphereRadius
    mTargetControl = mArcLoadProjection * factor + (mJointSphereRadius ^ 2 - squared) / (2# * mJointSphereRadius)
    For i = 1 To mDegreeCount
        mControlProjection(i) = mControlProjection(i) / mJointSphereRadius
        mTargetControl = mTargetControl + mControlProjection(i) * field(i)
    Next i
End Sub

' Уточняет силовую невязку на сфере. Ограничение длины выполнено при каждой оценке.
Private Function SolveExactJointSphere(ByRef root() As Double, ByRef calls As Long, ByRef matrices As Long) As Boolean
    Dim residual() As Double, unused() As Double, width As Double, i As Long
    mJointBestUse = 1E+100: mJointBest = root: mJointNormalize = True
    If Not ReadJointArcEquations(root, False, residual, unused, True) Then Exit Function
    calls = 1
    If mJointBestUse > JOINT_NORMALIZED_TARGET Then
        Dim trustCalls As Long
        RefineJointTrust root, 28, trustCalls, matrices
        calls = calls + trustCalls
    End If
    If mJointBestUse > 1# And Not WallTimeExpired Then
        For i = 1 To mDegreeCount: width = GeomMax(width, Abs(mJointBest(i))): Next i
        For i = 1 To mDegreeCount + 1: width = GeomMax(width, Abs(mJointSphereSeed(i))): Next i
        width = GeomMax(0.0000001, width)
        ImproveNormalizedJointMinimax width, 5, calls, matrices
    End If
    root = mJointBest
    SolveExactJointSphere = (mJointBestUse <= 1# And Not WallTimeExpired)
End Function



' Сверяет поле после проекции на ту же сферу и оставляет её касательную для оценки lambda.
Friend Function TryRestoreProjectedSphere(ByRef base() As Double, ByRef direction() As Double, ByRef projection() As Double, _
        ByVal target As Double, ByVal factor As Double, ByRef field() As Double, ByVal oldFactor As Double, _
        ByVal weight As Double, ByVal radius As Double, ByVal absTol As Double, ByVal relTol As Double) As Boolean
    If Not TryRestoreControlledTrial(base, direction, projection, target, factor, field, absTol, relTol) Then Exit Function
    PrepareSpatialArcMetric
    mSpatialArcRadius = radius: mSpatialArcBaseLambda = oldFactor: mSpatialArcLoadWeight = weight
    TryRestoreProjectedSphere = RetainSpatialArcLinearization()
    mSpatialArcRadius = 0#
End Function


' Решает независимую управляемую систему с автоматическим физическим радиусом, не принимая материальную историю.
' Прогноз задаётся регулятором ветви; оставшийся лимит проб сохраняется при повторе той же плоскости.
Private Function TryReducedFieldCorrection(ByVal strainStep As Double, ByVal passes As Long, _
        ByRef solution() As Double, ByVal fieldRadius As Double, ByVal acceptedLambda As Double, _
        Optional ByVal affineForecast As Boolean = False, Optional ByVal maximumCalls As Long = 0, _
        Optional ByVal rectangular As Boolean = False, Optional ByVal requireNondecreasingLoad As Boolean = False, _
        Optional ByVal windowCorrector As CCoupledWindowCorrector = Nothing, Optional ByVal trustOnlyCalls As Long = 0, _
        Optional ByVal exactLinearPhase As Boolean = False, Optional ByVal exactMaterialPhase As Boolean = False, _
        Optional ByVal forecastCorrection As ECoupledForecastCorrection = cfcNone, _
        Optional ByVal quadraticPhaseShare As Double = 0#) As Boolean
    If mFieldConstraint Is Nothing Or strainStep <= 0# Or fieldRadius <= 0# Then Exit Function
    mReducedFieldDetails = "подготовка исходной системы"
    Dim savedSeed() As Double, savedScales() As Double, changed As Boolean, succeeded As Boolean
    savedSeed = mHybridSeed: savedScales = mHybridScales
    On Error GoTo Failed
    Dim physical As Long, free As Long, size As Long, columns As Long, rows As Long
    physical = mGaugeStart - 1: free = physical - GAUGE_COUNT: size = mDegreeCount + 1: columns = free + 1
    Dim forceTolerance As Double, controlTolerance As Double, gap As Double, load(1 To COMPONENT_COUNT) As Double
    Dim i As Long, j As Long, k As Long, prediction() As Double, projected() As Double, right() As Double, forces() As Double
    Dim seedCoordinates() As Double, zero() As Double, raw() As Double, tangent() As Double
    prediction = savedSeed: ReDim Preserve prediction(1 To mDegreeCount)
    gap = Abs(mFieldConstraint.Residual(mAccepted)) * mReferenceModulus
    If gap <= 0# Then
        If Not exactLinearPhase And Not exactMaterialPhase Then Exit Function
        gap = strainStep * mReferenceModulus ' Для фазы через опору масштаб строки определяется положительной шириной пробы.
    End If
    controlTolerance = GeomMin(mHybridAbsoluteTolerance, 0.05 * gap)
    For i = 1 To physical: mHybridSeed(i) = mAccepted(i): Next i
    For i = mGaugeStart To mDegreeCount: mHybridSeed(i) = 0#: Next i
    mHybridSeed(size) = acceptedLambda: changed = True
    ActivateHybridContext
    SetControlledLoad acceptedLambda, load
    forceTolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    ReDim zero(1 To size)
    mReducedFieldDetails = "подготовка физического базиса"
    PrepareSpatialArcMetric
    If mMinimaxBasis Is Nothing Then
        If Not ReadEquationSystem(zero, True, raw, tangent, True) Then GoTo RestoreContext
        Dim basis As New CCoupledMinimaxBasis
        If Not basis.Prepare(physical, GAUGE_COUNT, tangent, mSpatialArcMetric, mHybridScales) Then GoTo RestoreContext
        Set mMinimaxBasis = basis
    End If
    mMinimaxBasis.CopyFieldLoadProjection strainStep, right
    mSection.CopyResultantResidualProjection forces
    Dim equations As New CCoupledProjectedEquations, system As CCoupledProjectedEquations
    mReducedFieldDetails = "исключение связей и реакций"
    If Not equations.Prepare(Me, right, forces, physical, GAUGE_COUNT, forceTolerance, controlTolerance, _
            mSection.FlatAssemblyKernel) Then GoTo RestoreContext
    Set system = equations
    ReDim seedCoordinates(1 To columns)
    Dim residual() As Double, matrix() As Double, norms() As Double, loadNorm As Double, value As Double, at As Long
    mReducedFieldDetails = "исходная проектированная касательная"
    If Not system.TryEvaluate(seedCoordinates, True, residual, matrix) Then GoTo RestoreContext
    rows = UBound(residual): ReDim norms(1 To free)
    For j = 1 To free
        value = 0#
        For i = 1 To rows - 1: value = value + matrix(j, i) ^ 2: Next i
        value = Sqr(value): at = j - 1
        Do While at > 0
            If norms(at) <= value Then Exit Do
            norms(at + 1) = norms(at): at = at - 1
        Loop
        norms(at + 1) = value
    Next j
    For i = 1 To rows - 1: loadNorm = loadNorm + matrix(columns, i) ^ 2: Next i
    If loadNorm <= 0# Then GoTo RestoreContext
    If free Mod 2 = 0 Then value = 0.5 * (norms(free \ 2) + norms(free \ 2 + 1)) Else value = norms((free + 1) \ 2)
    If value <= 0# Then GoTo RestoreContext
    mHybridScales(size) = savedScales(size) * value / Sqr(loadNorm)
    ActivateHybridContext
    Dim origin() As Double, normal() As Double, difference As Double
    equations.CopyOrigin origin: ReDim normal(1 To physical)
    For i = 1 To physical
        value = 0#
        For k = 1 To physical
            difference = prediction(k) - mHybridSeed(k) - mHybridScales(k) * origin(k)
            value = value + mSpatialArcMetric(k, i) * difference
        Next k
        normal(i) = value
    Next i
    For j = 1 To free
        value = 0#
        For i = 1 To physical: value = value + normal(i) * mHybridScales(i) * right(i, j): Next i
        seedCoordinates(j) = value / (strainStep * strainStep)
    Next j
    seedCoordinates(columns) = (savedSeed(size) - mHybridSeed(size)) / mHybridScales(size)
    Dim secantCoordinates() As Double: secantCoordinates = seedCoordinates
    Erase seedCoordinates: ReDim seedCoordinates(1 To columns)
    If Not system.TryRefreshAffineLoadColumn(matrix) Then
        If Not system.TryEvaluate(seedCoordinates, True, residual, matrix) Then GoTo RestoreContext
    End If ' В нулевой поправке поле и невязка прежние, изменился только масштаб множителя.
    Dim affine() As Double, affineScales() As Double, affineMatrix() As Double, affineQr As New CCoupledHybridFactorization
    Dim affineDerivative As Double
    ReDim affineScales(1 To columns): affineMatrix = matrix
    For j = 1 To columns
        For i = 1 To rows: affineScales(j) = affineScales(j) + affineMatrix(j, i) ^ 2: Next i
        affineScales(j) = Sqr(affineScales(j))
        If affineScales(j) <= 0# Then GoTo RestoreContext
        For i = 1 To rows: affineMatrix(j, i) = affineMatrix(j, i) / affineScales(j): Next i
    Next j
    affineQr.Factor affineMatrix, residual, columns, True, rows
    mReducedFieldDetails = "аффинная поправка QR"
    If Not affineQr.TryDampedStep(0#, affine, affineDerivative) Then GoTo RestoreContext
    For j = 1 To columns: seedCoordinates(j) = affine(j) / affineScales(j): Next j
    Dim automaticField() As Double, automaticFactor As Double, automaticGap As Double
    mReducedFieldDetails = "физический радиус аффинной поправки"
    If Not equations.TryMap(seedCoordinates, projected, True) Then GoTo RestoreContext
    ReadEquationField projected, automaticField, automaticFactor
    automaticGap = mTargetControl
    For i = 1 To mDegreeCount: automaticGap = automaticGap - mControlProjection(i) * mAccepted(i): Next i
    If windowCorrector Is Nothing Then
        fieldRadius = 2# * GeomMax(Abs(automaticGap), SpatialFieldDistance(mAccepted, automaticField))
    Else
        fieldRadius = fieldRadius * windowCorrector.Span
    End If

    equations.LimitAcceptanceRadius fieldRadius
    Dim square As CCoupledReducedEquations, left() As Double, normalized() As Double, squareResult() As Double
    Dim squareSystem As ICoupledEquationSystem, hybrid As New CCoupledHybridSolver, minimized() As Double, solved As Boolean
    Dim acceptance As ICoupledEquationAcceptance
    Dim hybridDetails As String, seedName As String
    Dim remainingCalls As Long, remainingSteps As Long, field() As Double, factor As Double, controlError As Double
    remainingCalls = 5 * passes: remainingSteps = 5 * passes
    If maximumCalls > 0 Then remainingCalls = GeomMin(remainingCalls, maximumCalls): remainingSteps = GeomMin(remainingSteps, maximumCalls)
    If WallTimeExpired Or remainingCalls < 1 Or remainingSteps < 1 Then GoTo RestoreContext
    Dim scalar As ICoupledScalarConstraint, secantNormal() As Double, affineNormal() As Double
    Dim controlRow() As Double, secantValue As Double, affineValue As Double, preferAffine As Boolean
    Dim useAffine As Boolean, readable As Boolean
    mReducedFieldDetails = "подготовка независимых уравнений"
    If rectangular Then
        ' Оба прогноза уже заданы в прямоугольных координатах. Для выбора нужна только мера фазы.
        readable = system.TryReadFieldConstraint(secantCoordinates, False, secantValue, controlRow)
        If readable Then readable = system.TryReadFieldConstraint(seedCoordinates, False, affineValue, controlRow)
        secantValue = secantValue * controlTolerance: affineValue = affineValue * controlTolerance
    Else
        Set square = New CCoupledReducedEquations
        equations.CopyLeft left
        square.Initialize system, left, forceTolerance, controlTolerance, secantCoordinates, mWallBudget
        Set squareSystem = square: Set acceptance = square: Set scalar = square
        square.Pack secantCoordinates, secantNormal: square.Pack seedCoordinates, affineNormal
        readable = scalar.TryEvaluate(secantNormal, True, secantValue, controlRow)
        If readable Then readable = scalar.TryEvaluate(affineNormal, True, affineValue, controlRow)
    End If
    If readable Then preferAffine = (Abs(secantValue) > controlTolerance And Abs(affineValue) < Abs(secantValue))
    useAffine = (preferAffine Xor affineForecast)
    If useAffine Then
        If rectangular Then normalized = seedCoordinates Else normalized = affineNormal
        seedName = "аффинный прогноз"
    Else
        If rectangular Then normalized = secantCoordinates Else normalized = secantNormal
        seedName = "секущий прогноз"
    End If
    Set hybrid = New CCoupledHybridSolver
    mReducedFieldDetails = "независимое нелинейное решение; " & seedName
    If Not windowCorrector Is Nothing Then
        Dim window As New CCoupledPhaseWindow, windowUpper As Double
        windowUpper = strainStep * windowCorrector.Span
        If Not window.Prepare(Me, equations, normalized, right, strainStep, windowUpper, forceTolerance) Then
            ' Близость к точной фазе не гарантирует принадлежность окна. Второй прогноз проверяем в той же геометрии.
            Dim rejectedWindowSeed As String: rejectedWindowSeed = seedName
            If useAffine Then
                normalized = secantCoordinates: seedName = "секущий прогноз"
            Else
                normalized = seedCoordinates: seedName = "аффинный прогноз"
            End If
            mReducedFieldDetails = "геометрия окна; отклонены " & rejectedWindowSeed & " и " & seedName
            If Not window.Prepare(Me, equations, normalized, right, strainStep, windowUpper, forceTolerance) Then GoTo RestoreContext
            seedName = seedName & " после геометрического отсева: " & rejectedWindowSeed
        End If
        window.RememberWindowLoadSlope matrix
        solved = windowCorrector.TrySolve(window, normalized, remainingCalls, squareResult)
        mHybridEvaluations = mHybridEvaluations + windowCorrector.Evaluations
        hybridDetails = "; " & seedName & "; оконный корректор, проб " & CStr(windowCorrector.Evaluations)
        If Not solved Then
            mReducedFieldDetails = hybridDetails
            GoTo RestoreContext
        End If
    ElseIf rectangular And requireNondecreasingLoad Then
        ' Ноль последней координаты соответствует acceptedLambda. Нижняя граница действует только в этой пробе.
        Set squareSystem = system: Set acceptance = system
        solved = hybrid.TrySolveMinimaxReserve(squareSystem, normalized, remainingCalls, remainingSteps, squareResult, _
            acceptance, rows, requireNonnegativeLast:=True)
    ElseIf rectangular Then
        Set squareSystem = system: Set acceptance = system ' Прямая минимизация всех проектированных слабых строк, шести сил и того же скалярного условия сохраняет окончательную физическую приёмку.
        Dim trustCalls As Long, trustSteps As Long
        trustCalls = GeomMax(1, remainingCalls \ 2): trustSteps = GeomMax(1, remainingSteps \ 2)
        If trustOnlyCalls > 0 Then
            trustCalls = GeomMin(trustCalls, trustOnlyCalls): trustSteps = GeomMin(trustSteps, trustOnlyCalls)
        End If
        If forecastCorrection <> cfcNone Then
            Dim loadRadius As Double
            loadRadius = GeomMax(Abs(savedSeed(size) - acceptedLambda), 0.001 * acceptedLambda) / mHybridScales(size)
            solved = TryBoundedFieldForecast(system, secantCoordinates, matrix, loadRadius, _
                gap, controlTolerance, trustCalls, forecastCorrection, squareResult, seedName)
        ElseIf exactMaterialPhase Then
            Dim materialEquations As New CCoupledCompressionPhaseSystem, materialSeed() As Double, materialResult() As Double
            Dim materialRows As Long
            If Not materialEquations.Initialize(system, normalized, mWallBudget, materialSeed, materialRows) Then GoTo RestoreContext
            Set squareSystem = materialEquations: Set acceptance = materialEquations
            solved = hybrid.TrySolveLeastSquaresTrust(squareSystem, materialSeed, trustCalls, trustSteps, 0.5, _
                materialResult, relativeDifferenceStep:=0#, acceptance:=acceptance, residualCount:=materialRows)
            If hybrid.HasBestPoint Then
                If Not materialEquations.TryUnpack(materialResult, squareResult) Then GoTo RestoreContext
            End If
        ElseIf exactLinearPhase Then
            Dim exact As New CCoupledReducedEquations, exactSeed() As Double, exactResult() As Double, mechanical As Long
            If Not exact.InitializeFixedPhase(system, normalized, mWallBudget, exactSeed, mechanical) Then GoTo RestoreContext
            Set squareSystem = exact: Set acceptance = exact
            If quadraticPhaseShare > 0# Then
                solved = TryQuadraticPhase(exact, exactSeed, quadraticPhaseShare, mHybridScales(size), _
                    mechanical, hybrid, exactResult, seedName)
            Else
                solved = hybrid.TrySolveLeastSquaresTrust(squareSystem, exactSeed, trustCalls, trustSteps, 0.5, _
                    exactResult, relativeDifferenceStep:=0#, acceptance:=acceptance, residualCount:=mechanical)
            End If
            If hybrid.HasBestPoint Then exact.Unpack exactResult, squareResult
        Else
            solved = hybrid.TrySolveLeastSquaresTrust(squareSystem, normalized, trustCalls, trustSteps, 0.5, _
                squareResult, relativeDifferenceStep:=0#, acceptance:=acceptance, residualCount:=rows)
        End If
        Dim minimax As CCoupledHybridSolver, minimaxInitial() As Double, minimaxResult() As Double, minimaxDetails As String
        If trustOnlyCalls = 0 And Not solved And hybrid.HasBestPoint And _
                remainingCalls > hybrid.FunctionCalls And remainingSteps > hybrid.Steps Then
            minimaxInitial = squareResult: Set minimax = New CCoupledHybridSolver
            solved = minimax.TrySolveMinimaxReserve(squareSystem, minimaxInitial, remainingCalls - hybrid.FunctionCalls, _
                remainingSteps - hybrid.Steps, minimaxResult, acceptance, rows)
            If minimax.HasBestPoint Then squareResult = minimaxResult
            mHybridSteps = mHybridSteps + minimax.Steps: mHybridMatrices = mHybridMatrices + minimax.JacobianCalls
            mHybridEvaluations = mHybridEvaluations + minimax.FunctionCalls
            minimaxDetails = "; минимакс код " & CStr(minimax.StopCode) & ", проб " & CStr(minimax.FunctionCalls)
        End If
    Else
        Dim restartSteps As Long
        If TypeOf mFieldConstraint Is CCoupledFieldPhaseControl Then restartSteps = 2 ' Фазовый шаг можно дробить после двух проб. Материальная цель сохраняет весь остаток бюджета.
        solved = hybrid.TrySolve(squareSystem, normalized, remainingCalls, remainingSteps, mHybridAbsoluteTolerance * 0.001, _
            0.0000001, 1#, squareResult, maxRestarts:=1, maximumRestartSteps:=restartSteps, acceptance:=acceptance, _
            reuseExactJacobian:=True, stopIfStalled:=(restartSteps > 0))
    End If
    mHybridSteps = mHybridSteps + hybrid.Steps: mHybridMatrices = mHybridMatrices + hybrid.JacobianCalls
    mHybridEvaluations = mHybridEvaluations + hybrid.FunctionCalls
    If windowCorrector Is Nothing Then
        hybridDetails = "; " & seedName & "; HYBRJ код " & CStr(hybrid.StopCode) & ", поправок " & CStr(hybrid.Steps) & ", проб " & CStr(hybrid.FunctionCalls)
        If rectangular Then hybridDetails = Replace(hybridDetails, "HYBRJ код", "Прямоугольный резерв код") & minimaxDetails
    End If
    hybridDetails = hybridDetails & "; control_readable=" & CStr(readable) & "; prefer_affine=" & CStr(preferAffine) & _
        "; secant_control=" & CStr(secantValue) & "; affine_control=" & CStr(affineValue)
    mReducedFieldDetails = "независимое нелинейное решение" & hybridDetails
    If trustOnlyCalls > 0 And Not solved Then GoTo RestoreContext
    If windowCorrector Is Nothing Then
        If forecastCorrection = cfcNone And Not hybrid.HasBestPoint Then GoTo RestoreContext
    End If
    If rectangular Then minimized = squareResult Else square.Unpack squareResult, minimized
    mReducedFieldDetails = "восстановление полного поля" & hybridDetails
    If Not equations.TryMap(minimized, projected, True) Then GoTo RestoreContext
    If Not ReadEquationSystem(projected, False, raw, tangent, True) Then GoTo RestoreContext
    ReadEquationField projected, field, factor
    SetControlledLoad factor, load
    mReducedFieldDetails = "положительная нагрузка и радиус; lambda=" & CStr(factor) & ", радиус=" & CStr(fieldRadius) & hybridDetails
    If factor <= 0# Or SpatialFieldDistance(mAccepted, field) > fieldRadius Then GoTo RestoreContext
    If Not windowCorrector Is Nothing Then RetainPhaseWindowPosition field
    controlError = Abs(ControlResidual(field))
    mReducedFieldDetails = "управляющая координата; невязка=" & CStr(controlError) & ", допуск=" & CStr(controlTolerance) & hybridDetails
    If controlError > controlTolerance Then GoTo RestoreContext
    value = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
    mReducedFieldDetails = "полное равновесие и связи; допуск=" & CStr(value) & hybridDetails
    If EquilibriumNorm(load, field) > value Or Not GaugesVerified(value) Then GoTo RestoreContext
    ReDim solution(1 To size)
    For i = 1 To size: solution(i) = (mHybridSeed(i) + mHybridScales(i) * projected(i) - savedSeed(i)) / savedScales(i): Next i
    succeeded = True
    mReducedFieldDetails = "поправка принята" & hybridDetails
RestoreContext:
    If changed Then
        mHybridSeed = savedSeed: mHybridScales = savedScales: ActivateHybridContext
    End If
    TryReducedFieldCorrection = succeeded
    Exit Function
Failed:
    Dim number As Long, description As String, source As String
    number = Err.Number: source = Err.Source: description = Err.Description
    If changed Then mHybridSeed = savedSeed: mHybridScales = savedScales: ActivateHybridContext
    On Error GoTo 0
    Err.Raise number, source, description
End Function


' Готовит прогноз в тензорной метрике и минимизирует максимальную механическую невязку на точной фазе.
Private Function TryQuadraticPhase(ByVal exact As CCoupledReducedEquations, ByRef seed() As Double, _
        ByVal share As Double, ByVal loadScale As Double, ByVal mechanicalRows As Long, _
        ByVal hybrid As CCoupledHybridSolver, ByRef result() As Double, ByRef details As String) As Boolean
    Dim predictor As New CCoupledPhaseTrustEquations, equations As ICoupledEquationSystem
    Dim initial() As Double, projected() As Double, radius As Double, phaseRoot() As Double
    Set equations = predictor
    predictor.Initialize exact, seed, share, loadScale, initial, radius
    Call hybrid.TrySolveLeastSquaresTrust(equations, initial, 62, 55, 0#, projected, _
        relativeDifferenceStep:=0#, initialRadius:=radius, residualCount:=mechanicalRows + 1, useInputMetric:=True)
    If Not hybrid.HasBestPoint Then Exit Function
    predictor.Unpack projected, result
    details = details & "; прогноз с тензорным радиусом, норма " & CStr(hybrid.BestResidual)
    Dim correction As New CCoupledPhaseSQP
    TryQuadraticPhase = correction.TrySolve(exact, result, share, loadScale, mWallBudget, phaseRoot)
    details = details & "; квадратичная поправка " & correction.Details
    If TryQuadraticPhase Then result = phaseRoot
End Function

' Поправляет прогноз внутри ограниченной окрестности в координатах поля и нагрузки.
' Первую цель решает масштабированная доверительная поправка, следующую — минимакс после подбора начального множителя.
Private Function TryBoundedFieldForecast(ByVal system As CCoupledProjectedEquations, ByRef seed() As Double, _
        ByRef tangent() As Double, ByVal loadRadius As Double, ByVal gap As Double, ByVal controlTolerance As Double, _
        ByVal trustCalls As Long, ByVal correction As ECoupledForecastCorrection, ByRef result() As Double, _
        ByRef details As String) As Boolean
    Dim center() As Double, coordinate() As Double, moved() As Double, weight As Double
    Dim bounds As New CCoupledBoundedEquations, equations As ICoupledEquationSystem, acceptance As ICoupledEquationAcceptance
    Dim trust As CCoupledBoundedTrust, minimax As CCoupledBoundedMinimax, solved As Boolean
    If loadRadius <= 0# Then Exit Function
    center = seed: weight = 1#
    If correction = cfcBoundedTrust Then
        weight = controlTolerance / GeomMax(controlTolerance, 0.001 * gap)
    Else
        If Not TryFitForecastLoad(system, tangent, loadRadius, center) Then Exit Function
    End If
    bounds.Initialize system, center, loadRadius, weight, coordinate
    Set equations = bounds: Set acceptance = bounds
    If correction = cfcBoundedTrust Then
        Set trust = New CCoupledBoundedTrust
        solved = trust.TrySolve(equations, acceptance, coordinate, trustCalls, mWallBudget, moved)
        details = "доверительная поправка прогноза; " & trust.Details
    Else
        Set minimax = New CCoupledBoundedMinimax
        solved = minimax.TrySolve(equations, acceptance, coordinate, trustCalls, mWallBudget, moved)
        details = "минимакс с силовым прогнозом; " & minimax.Details
    End If
    If Not solved Then Exit Function
    bounds.Unpack moved, result
    TryBoundedFieldForecast = True
End Function

' При фиксированном поле вычисляет одномерный минимум квадратов силовых остатков.
Private Function TryFitForecastLoad(ByVal system As CCoupledProjectedEquations, ByRef tangent() As Double, _
        ByVal radius As Double, ByRef center() As Double) As Boolean
    Dim column As Long, row As Long, trial() As Double, residual() As Double, unused() As Double
    Dim weight As Double, numerator As Double, square As Double
    column = UBound(center): trial = center: trial(column) = 0#
    If Not system.TryEvaluate(trial, False, residual, unused) Then Exit Function
    For row = 1 To UBound(residual) - 1
        weight = tangent(column, row)
        numerator = numerator + weight * residual(row): square = square + weight * weight
    Next row
    If square <= 0# Then Exit Function
    center(column) = GeomMax(0#, GeomMin(radius, -numerator / square))
    TryFitForecastLoad = True
End Function

' Возвращает действующую строку управления и её производную в нормированных координатах владельца.
Friend Function TryReadFieldConstraint(ByRef normalized() As Double, ByVal withGradient As Boolean, _
        ByRef value As Double, ByRef gradient() As Double) As Boolean
    If Not mHybridActive Or mFieldConstraint Is Nothing Then Exit Function
    Dim field() As Double, factor As Double, physical() As Double, i As Long
    ReadEquationField normalized, field, factor
    value = ControlResidual(field)
    If withGradient Then
        mFieldConstraint.CopyGradient field, physical
        ReDim gradient(1 To mDegreeCount + 1)
        For i = 1 To mDegreeCount: gradient(i) = physical(i) * mReferenceModulus * mHybridScales(i): Next i
    Else
        Erase gradient
    End If
    TryReadFieldConstraint = True
End Function

' Читает аффинную фазу по деформациям, исключая реакции связей и координату нагрузки.
Friend Function TryReadLinearPhase(ByRef normalized() As Double, ByRef value As Double, ByRef gradient() As Double) As Boolean
    If Not TypeOf mFieldConstraint Is CCoupledFieldPhaseControl Then Exit Function
    If mFixedForceEquations Or mSpatialArcRadius <> 0# Or mArcLoadProjection <> 0# Or Not mScalarControl Is Nothing Then Exit Function
    If EquationContext = 0 Then Exit Function
    Dim field() As Double, factor As Double, physical() As Double, degree As Long
    ReadEquationField normalized, field, factor
    value = ControlResidual(field)
    mFieldConstraint.CopyGradient field, physical
    ReDim gradient(1 To mDegreeCount + 1)
    For degree = 1 To mGaugeStart - 1
        gradient(degree) = physical(degree) * mReferenceModulus
        gradient(degree) = gradient(degree) * mHybridScales(degree)
    Next degree
    TryReadLinearPhase = True
End Function

' Разрешает сохранить уже вычисленное поле одной короткой поправки, не принимая материал.
Friend Sub BeginFieldSeed(ByVal constraint As ICoupledFieldConstraint)
    DiscardFieldSeed
    If constraint Is Nothing Then Err.Raise 5, "CCoupledNewtonSolver", "Для численного прогноза нужно условие управления."
    mFieldSeedRevision = mAcceptedRevision: Set mFieldSeedConstraint = constraint
    mFieldSeedActive = True
End Sub

' Читает только готовые значения текущего вычисления; новых материальных проб здесь нет.
Private Sub RememberFieldSeed(ByRef field() As Double, ByVal factor As Double, ByVal norm As Double, ByVal tolerance As Double)
    If Not mControlActive Or mFieldConstraint Is Nothing Then Exit Sub
    If mAcceptedRevision <> mFieldSeedRevision Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Принятая история изменилась во время короткой поправки."
    If Not (mFieldConstraint Is mFieldSeedConstraint) Then Exit Sub
    If tolerance <= 0# Or Not IsFiniteDouble(norm) Or Not IsFiniteDouble(factor) Then _
        Err.Raise 5, "CCoupledNewtonSolver", "Не удалось сохранить конечный численный прогноз."
    If Not mFieldSeedReady Then mFieldSeedInitialUse = norm / tolerance
    If Not mFieldSeedReady Or norm / tolerance < mFieldSeedUse Then
        mFieldSeed = field: mFieldSeedLambda = factor: mFieldSeedUse = norm / tolerance
        mFieldSeedReady = True
    End If
End Sub

' Передаёт независимую копию старта и завершает его срок действия, освобождая ссылку на условие.
Friend Function TryCopyFieldSeed(ByVal constraint As ICoupledFieldConstraint, ByRef field() As Double, _
        ByRef factor As Double, ByRef use As Double, ByRef initialUse As Double) As Boolean
    mFieldSeedActive = False
    If mFieldSeedReady And mAcceptedRevision = mFieldSeedRevision Then
        If constraint Is mFieldSeedConstraint Then
            field = mFieldSeed: factor = mFieldSeedLambda: use = mFieldSeedUse: initialUse = mFieldSeedInitialUse
            TryCopyFieldSeed = True
        End If
    End If
    DiscardFieldSeed
End Function

' Удаляет только временный численный прогноз; принятое поле и материальная история сохраняются.
Friend Sub DiscardFieldSeed()
    mFieldSeedActive = False: mFieldSeedReady = False
    Set mFieldSeedConstraint = Nothing
    Erase mFieldSeed
End Sub

' Возвращает минимальный пробный прирост в долях предельной меры сжатия.
Friend Property Get MinimumCompressionAdvanceUse() As Double
    MinimumCompressionAdvanceUse = COMPRESSION_ADVANCE_MIN_USE
End Property

' Пробует рост сжатия после поворота поля. Полные равновесие, пределы и история проверяются перед принятием.
Friend Function TryCompressionAdvanceTrial(ByRef base() As Double, ByRef direction() As Double, ByRef previous() As Double, _
        ByVal last As Double, ByVal prior As Double, ByVal width As Double, ByVal absolute As Double, ByVal relative As Double, _
        ByRef field() As Double, ByRef factor As Double, ByVal guard As Boolean, _
        ByVal withBackbone As Boolean, ByRef backboneAvailable As Boolean) As Boolean
    If mHybridActive Or Not mUseSpatialHistory Or width <= 0# Or WallTimeExpired Then Exit Function
    If Not HasPrincipalBoundaries Then Exit Function
    Dim material As CCoupledFieldMaterialControl, previousUse As Double, limit As Double, kind As ECoupledPhysicalLimitKind
    Dim p As Long, side As Long, i As Long, j As Long, size As Long, movement() As Double, origin As Double, spacing As Double
    Dim x() As Double, load(1 To 6) As Double, aim As Double, physical As Long, free As Long, projection() As Double
    Dim tangent() As Double, raw() As Double, stepSize As Double, tolerance As Double
    Dim score As Double, iterations As Long
    score = 1E+20
    previousUse = GoverningMaterialUse(True, p, kind, criticalStation:=side)
    If kind <> cplConcreteCompression Or previousUse <= 0# Or previousUse >= 0.99 Then Exit Function
    ResetSolveState
    On Error GoTo Failed
    ConfigureControlledLoad base, direction
    mControlActive = True: mConsistentControl = False: mArcLoadProjection = 0#: mSpatialArcRadius = 0#
    physical = mGaugeStart - 1: free = physical - GAUGE_COUNT: size = mDegreeCount + 1
    movement = mAccepted
    For i = 1 To mDegreeCount: movement(i) = movement(i) - previous(i): Next i
    If Not SelectSpatialDirectionControl(previous, mAccepted, movement, mControlProjection, origin, spacing) Then GoTo Finish
    stepSize = spacing * width
    mTargetControl = origin + stepSize
    If Not PrepareHybridScales() Then GoTo Finish
    ReDim mHybridSeed(1 To size), x(1 To size), field(1 To mDegreeCount)
    For i = 1 To mDegreeCount
        mHybridSeed(i) = mAccepted(i)
        If i <= physical Then x(i) = width * movement(i) / mHybridScales(i)
        field(i) = mHybridSeed(i) + x(i) * mHybridScales(i)
    Next i
    mHybridSeed(size) = last: x(size) = width * (last - prior) / mHybridScales(size)
    mHybridOriginRevision = mAcceptedRevision
    mHybridAbsoluteTolerance = absolute: mHybridRelativeTolerance = relative
    SetControlledLoad last, load
    tolerance = EquilibriumTolerance(absolute, relative)
    If Not Evaluate(field, False) Then GoTo Finish
    aim = GoverningMaterialUse(False, p, kind, criticalStation:=side)
    If kind <> cplConcreteCompression Or p <= 0 Then GoTo Finish
    Set material = CreateFieldMaterialControl(p, side, kind)
    If material Is Nothing Then GoTo Finish
    limit = material.LimitValue
    aim = GeomMin(0.995, previousUse + GeomMax(COMPRESSION_ADVANCE_MIN_USE, 0.5 * (aim - previousUse)))
    material.SetTarget aim * limit
    Set mFieldConstraint = material
    ActivateHybridContext
    PrepareSpatialArcMetric
    mSection.CopyResultantResidualProjection projection
    Dim basis As New CCoupledMinimaxBasis, optimizer As New CCoupledMinimaxStep, radius As Double, delta() As Double
    Dim reserve As New CCoupledMinimaxStep, savedBasis As CCoupledMinimaxStep
    Dim residual() As Double, matrix() As Double, predicted As Double, nextScore As Double, measuredOK As Boolean
    Dim trust() As Double, planes() As Double, bounds() As Double, trial() As Double, trialVector() As Double
    Dim expanded() As Double, gain As Double, ratio As Double, columns As Long, trialResidual() As Double
    columns = size - GAUGE_COUNT
    ReDim trust(1 To columns + 4), planes(1 To columns + 4, 1 To 4), bounds(1 To 4)
    For i = free + 1 To columns + 4: trust(i) = -1#: Next i
    For j = 1 To 4: planes(columns + j, j) = -1#: Next j
    If mMinimaxBasis Is Nothing Then
        If Not ReadEquationSystem(x, True, raw, tangent, True) Then GoTo Finish
        If Not basis.Prepare(physical, GAUGE_COUNT, tangent, mSpatialArcMetric, mHybridScales) Then GoTo Finish
        Set mMinimaxBasis = basis
    End If
    radius = 0.25
    Dim touched() As Boolean, backboneTouched() As Byte
    Dim count As Long, pass As Long, best() As Double, bestScore As Double, bestRatio As Double
    Dim originStress() As Double, originSpectrum() As Double, originRead() As Byte, originCached As Boolean
    Dim sameOrigin As Boolean, actualTolerance As Double, mechanical As Double, normalized As Double, proposed As Double
    For iterations = 1 To 36
        If WallTimeExpired Then GoTo Finish
        ' Отклонённая проба меняет только радиус доверия. Матрица и невязка относятся к тем же координатам и истории.
        If Not sameOrigin Then
            If Not ReadCompressionAdvanceSystem(x, True, stepSize, tolerance, limit, projection, score, residual, matrix) Then GoTo Finish
        End If
        If radius < 0.0000001 Then Exit For
        If score <= 1# Then
            ' Внутри минимакса масштаб постоянен. Ранний выход проверяем по нагрузке самой пробы.
            proposed = mHybridSeed(size) + x(size) * mHybridScales(size)
            SetControlledLoad proposed, load
            actualTolerance = EquilibriumTolerance(absolute, relative)
            mechanical = 0#
            For i = 1 To physical + 6: mechanical = GeomMax(mechanical, Abs(residual(i))): Next i
            normalized = mechanical * tolerance / actualTolerance
            If normalized <= 1# Then Exit For
        End If
        For i = 1 To free: trust(i) = radius: Next i
        If Not optimizer.TryMinimizeConstrained(matrix, residual, trust, planes, bounds, 4, delta, predicted) Then Exit For
        gain = score - predicted
        If gain < 0.0000000001 Then Exit For
        ReDim trialVector(1 To columns)
        For i = 1 To columns: trialVector(i) = delta(i): Next i
        mMinimaxBasis.Expand trialVector, stepSize, expanded
        trial = x
        For i = 1 To size: trial(i) = trial(i) + expanded(i): Next i
        If Not ReadCompressionAdvanceSystem(trial, False, stepSize, tolerance, limit, projection, nextScore, trialResidual, matrix) Then GoTo Finish
        ratio = (score - nextScore) / gain
        count = 4
        If guard And ratio < 0.1 Then
            backboneAvailable = True ' Та же принятая история допускает отдельную поправку с ограничениями участков диаграмм.
            If Not originCached Then
                ReDim originStress(1 To 6, 1 To mSection.ConcretePointCount, -1 To 1)
                ReDim originSpectrum(1 To 3, 1 To mSection.ConcretePointCount, -1 To 1)
                ReDim originRead(1 To mSection.ConcretePointCount, -1 To 1)
                originCached = True
            End If
            ReDim touched(1 To 3, 1 To mSection.ConcretePointCount, -1 To 1)
            ReDim backboneTouched(1 To 2, 1 To mSection.PointCount, -1 To 1)
            best = trial: bestScore = nextScore: bestRatio = ratio
            For pass = 1 To 4
                measuredOK = AppendCrossedPrincipalPlanes(x, trial, stepSize, planes, bounds, count, touched, _
                    originStress, originSpectrum, originRead)
                ' В резервной пробе дополняем знаковые строки границами участков диаграмм.
                If withBackbone And (Not measuredOK Or pass > 1) Then
                    If AppendCrossedBackbonePlanes(x, trial, stepSize, planes, bounds, count, backboneTouched) Then measuredOK = True
                End If
                If Not measuredOK Then Exit For
                Dim reserveUsed As Boolean
                measuredOK = optimizer.TryExtendConstrainedWithReserve(reserve, matrix, residual, trust, planes, bounds, count, delta, predicted, reserveUsed)
                If measuredOK And reserveUsed Then
                    Set savedBasis = optimizer
                    Set optimizer = reserve
                    Set reserve = savedBasis
                    Set savedBasis = Nothing
                End If
                If Not measuredOK Then Exit For
                gain = score - predicted
                If gain < 0.0000000001 Then Exit For
                For i = 1 To columns: trialVector(i) = delta(i): Next i
                mMinimaxBasis.Expand trialVector, stepSize, expanded
                For i = 1 To size: trial(i) = x(i) + expanded(i): Next i
                If Not ReadCompressionAdvanceSystem(trial, False, stepSize, tolerance, limit, projection, nextScore, trialResidual, matrix) Then Exit For
                If nextScore < bestScore Then
                    best = trial: bestScore = nextScore: bestRatio = (score - nextScore) / gain
                    If bestRatio >= 0.1 Then Exit For
                End If
            Next pass
            trial = best: nextScore = bestScore: ratio = bestRatio
        End If
        sameOrigin = (nextScore >= score)
        If Not sameOrigin Then
            originCached = False
            x = trial: score = nextScore
            If score <= 1# And iterations < 36 Then
                ' Оценка включает все механические строки и дополнительные условия.
                ' Если она целиком помещается в новый допуск, повторная касательная не нужна.
                proposed = mHybridSeed(size) + x(size) * mHybridScales(size)
                SetControlledLoad proposed, load
                actualTolerance = EquilibriumTolerance(absolute, relative)
                If score * tolerance <= actualTolerance Then
                    Exit For
                End If
            End If
        End If
        If ratio < 0.1 Then
            radius = radius * 0.25
        ElseIf ratio > 0.7 Then
            radius = GeomMin(1#, radius * 1.6)
        End If
    Next iterations
    If score > 1# Or WallTimeExpired Then GoTo Finish
    ReadEquationField x, field, factor
    If factor <= 0# Then GoTo Finish
    mHybridActive = False: Set mFieldConstraint = Nothing
    For i = 1 To 6: load(i) = base(i) + factor * direction(i): Next i
    If Not TryCheckForceField(load, field, absolute, relative) Then GoTo Finish
    aim = GoverningMaterialUse(False, p, kind, criticalStation:=side)
    If aim > 1# Or aim <= previousUse + 0.0000001 Or kind <> cplConcreteCompression Then GoTo Finish
    TryCompressionAdvanceTrial = True
Finish:
    mHybridActive = False: Set mFieldConstraint = Nothing
    If Not TryCompressionAdvanceTrial Then mCandidateReady = False
    Exit Function
Failed:
    Dim number As Long, problem As String, budgetSource As String
    budgetSource = Err.Source
    number = Err.Number: problem = Err.Description
    mHybridActive = False: Set mFieldConstraint = Nothing: mCandidateReady = False
    Err.Raise number, budgetSource, problem
End Function

' Собирает невязки сил и односторонние условия радиуса, продвижения и сжатия.
Private Function ReadCompressionAdvanceSystem(ByRef x() As Double, ByVal withMatrix As Boolean, ByVal stepSize As Double, _
        ByVal tolerance As Double, ByVal limit As Double, ByRef projection() As Double, ByRef score As Double, _
        ByRef residual() As Double, ByRef matrix() As Double) As Boolean
    Dim raw() As Double, tangent() As Double, size As Long, physical As Long, columns As Long, rows As Long
    Dim i As Long, j As Long, k As Long, d() As Double, loc() As Double
    Dim length As Double, forward As Double, v As Double, scaled() As Double, reduced() As Double
    If Not ReadEquationSystem(x, withMatrix, raw, tangent, True) Then Exit Function
    size = mDegreeCount + 1: physical = mGaugeStart - 1: columns = size - GAUGE_COUNT: rows = physical + 6
    ReDim residual(1 To rows + 4), d(1 To mDegreeCount)
    For i = 1 To physical
        residual(i) = raw(i) / tolerance
        d(i) = x(i) * mHybridScales(i)
        forward = forward + mControlProjection(i) * d(i)
    Next i
    For k = 1 To 6
        For i = 1 To physical: residual(physical + k) = residual(physical + k) + projection(i, k) * residual(i): Next i
    Next k
    length = Sqr(GeomMax(0#, ArcPhysicalSquare(d, loc, True)))
    residual(rows + 1) = 100# * (length / stepSize - 1.98)
    residual(rows + 2) = 100# * (0.51 * length - forward) / stepSize
    residual(rows + 3) = 100# * (0.51 - forward / stepSize)
    residual(rows + 4) = -10000# * raw(size) / (mReferenceModulus * limit)
    score = 0#
    For i = 1 To rows: score = GeomMax(score, Abs(residual(i))): Next i
    For i = 1 To 4: score = GeomMax(score, residual(rows + i)): Next i
    If withMatrix Then
        ReDim scaled(1 To size, 1 To rows + 4)
        For j = 1 To size
            For i = 1 To physical: scaled(j, i) = tangent(j, i) / tolerance: Next i
            For k = 1 To 6
                For i = 1 To physical
                    If projection(i, k) <> 0# Then scaled(j, physical + k) = scaled(j, physical + k) + projection(i, k) * scaled(j, i)
                Next i
            Next k
            If j <= physical Then
                v = 100# * mHybridScales(j) / stepSize
                scaled(j, rows + 1) = v * loc(j) / GeomMax(length, 1E-20)
                scaled(j, rows + 2) = 0.51 * scaled(j, rows + 1) - v * mControlProjection(j)
                scaled(j, rows + 3) = -v * mControlProjection(j)
            End If
            scaled(j, rows + 4) = -10000# * tangent(j, size) / (mReferenceModulus * limit)
        Next j
        mMinimaxBasis.Reduce scaled, stepSize, reduced
        ReDim matrix(1 To columns + 4, 1 To rows + 4)
        For i = 1 To rows + 4
            For j = 1 To columns: matrix(j, i) = reduced(j, i): Next j
        Next i
        For i = 1 To 4: matrix(columns + i, rows + i) = 1#: Next i
    End If
    ReadCompressionAdvanceSystem = True
End Function

' Ограничивает знаковые переходы в поправке. Спектр исходного поля действителен только на этой итерации.
Private Function AppendCrossedPrincipalPlanes(ByRef x() As Double, ByRef trial() As Double, ByVal stepLength As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByRef count As Long, ByRef touched() As Boolean, _
        ByRef savedStress() As Double, ByRef savedSpectrum() As Double, ByRef readStatus() As Byte) As Boolean
    Dim a() As Double, b() As Double, factor As Double, stress(1 To 6) As Double, strain(1 To 6) As Double
    Dim principalB(1 To 3) As Double, norm As Double, pressure As Double, leftStrain(1 To 6) As Double
    Dim value As Double, gradient(1 To 6) As Double, physical() As Double, j As Long, strainRead As Boolean
    Dim side As Long, point As Long, branch As Long, response As CCoupledReinforcedResponse, prevCount As Long
    Dim full() As Double, reduced() As Double, size As Long, columns As Long
    size = mDegreeCount + 1: columns = size - GAUGE_COUNT
    ReadEquationField x, a, factor: ReadEquationField trial, b, factor
    prevCount = count: ReDim full(1 To size, 1 To 1)
    For side = -1 To 1
        Set response = YieldResponse(side)
        For point = 1 To mSection.ConcretePointCount
            If WallTimeExpired Then Exit Function
            strainRead = False
            If readStatus(point, side) = 0 Then
                YieldStrain point, side, a, leftStrain: strainRead = True
                readStatus(point, side) = 1
                If Not response.TryReadASDEffectiveStress(point, leftStrain, stress) Then GoTo NextPoint
                For j = 1 To 6: savedStress(j, point, side) = stress(j): Next j
                CoupledStressInvariants stress, pressure, norm, savedSpectrum(1, point, side), _
                    savedSpectrum(2, point, side), savedSpectrum(3, point, side)
                readStatus(point, side) = 2
            Else
                If readStatus(point, side) = 1 Then GoTo NextPoint
            End If
            YieldStrain point, side, b, strain
            If Not response.TryReadASDEffectiveStress(point, strain, stress) Then GoTo NextPoint
            If PrincipalSignsSeparated(stress, savedStress, savedSpectrum, point, side) Then GoTo NextPoint
            CoupledStressInvariants stress, pressure, norm, principalB(1), principalB(2), principalB(3)
            For branch = 1 To 3
                If (savedSpectrum(branch, point, side) > 0#) <> (principalB(branch) > 0#) Then
                    If Not touched(branch, point, side) Then
                        touched(branch, point, side) = True
                        If Not strainRead Then YieldStrain point, side, a, leftStrain: strainRead = True
                        If response.TryReadPrincipalBoundary(point, leftStrain, branch, value, gradient, True) Then
                            ReDim physical(1 To mDegreeCount)
                            mSection.AddStationStrainGradient point, side * SPATIAL_HALF_STEP, gradient, physical
                            For j = 1 To mGaugeStart - 1
                                full(j, 1) = -IIf(value > 0#, 1#, -1#) * physical(j) * mHybridScales(j)
                            Next j
                            mMinimaxBasis.Reduce full, stepLength, reduced
                            count = count + 1
                            If count > UBound(bounds) Then
                                ReDim Preserve bounds(1 To 2 * count), planes(1 To columns + 4, 1 To 2 * count)
                            End If
                            For j = 1 To columns: planes(j, count) = reduced(j, 1): Next j
                            bounds(count) = Abs(value)
                        End If
                    End If
                End If
            Next branch
NextPoint:
        Next point
    Next side
    AppendCrossedPrincipalPlanes = (count > prevCount)
End Function

' Удерживает численную поправку на текущих участках диаграмм, включая бетон, вытесненный сталью.
Private Function AppendCrossedBackbonePlanes(ByRef x() As Double, ByRef trial() As Double, ByVal stepLength As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByRef count As Long, ByRef touched() As Byte) As Boolean
    Dim origin() As Double, proposed() As Double, factor As Double, oldCount As Long
    Dim side As Long, point As Long, branch As Long, face As Long, direction As Double, target As Double
    Dim leftStrain(1 To 6) As Double, rightStrain(1 To 6) As Double, gradient(1 To 6) As Double
    Dim current As Double, candidate As Double, lower As Double, upper As Double, limits As Long
    Dim response As CCoupledReinforcedResponse, concrete As CCoupledConcreteResponse
    Dim size As Long, column As Long, columns As Long, compression As Boolean
    Dim physical() As Double, full() As Double, reduced() As Double
    ReadEquationField x, origin, factor: ReadEquationField trial, proposed, factor
    size = mDegreeCount + 1: columns = size - GAUGE_COUNT: oldCount = count
    ReDim full(1 To size, 1 To 1)
    For side = -1 To 1
        Set response = YieldResponse(side): Set concrete = response.OutputConcrete
        If Not concrete Is Nothing Then
            If concrete.SupportsASDCompressionDrive Then
                For point = 1 To mSection.PointCount
                    If WallTimeExpired Then Exit Function
                    YieldStrain point, side, origin, leftStrain
                    YieldStrain point, side, proposed, rightStrain
                    For branch = 1 To 2
                        compression = (branch = 2)
                        If Not concrete.TryReadASDBackboneCoordinate(point, leftStrain, compression, current, gradient, _
                            lower, upper, limits, needGradient:=False) Then GoTo NextBranch
                        If Not concrete.TryReadASDBackboneCoordinate(point, rightStrain, compression, candidate, gradient, _
                            lower, upper, limits, needGradient:=False, readLimits:=False) Then GoTo NextBranch
                        If (limits And 1) <> 0 And candidate < lower Then
                            face = 1: direction = -1#: target = lower
                        ElseIf (limits And 2) <> 0 And candidate > upper Then
                            face = 2: direction = 1#: target = upper
                        Else
                            GoTo NextBranch
                        End If
                        If (touched(branch, point, side) And face) <> 0 Then GoTo NextBranch
                        If Not concrete.TryReadASDBackboneCoordinate(point, leftStrain, compression, current, gradient, _
                            lower, upper, limits, readLimits:=False) Then GoTo NextBranch
                        touched(branch, point, side) = touched(branch, point, side) Or face
                        ReDim physical(1 To mDegreeCount)
                        mSection.AddStationStrainGradient point, side * SPATIAL_HALF_STEP, gradient, physical
                        For column = 1 To mGaugeStart - 1
                            full(column, 1) = direction * physical(column) * mHybridScales(column)
                        Next column
                        mMinimaxBasis.Reduce full, stepLength, reduced
                        count = count + 1
                        If count > UBound(bounds) Then
                            ReDim Preserve bounds(1 To 2 * count), planes(1 To columns + 4, 1 To 2 * count)
                        End If
                        For column = 1 To columns: planes(column, count) = reduced(column, 1): Next column
                        bounds(count) = GeomMax(0#, direction * (target - current))
NextBranch:
                    Next branch
                Next point
            End If
        End If
    Next side
    AppendCrossedBackbonePlanes = (count > oldCount)
End Function

' Проверяет, что норма изменения тензора меньше расстояния исходного спектра до нуля.
Private Function PrincipalSignsSeparated(ByRef stress() As Double, ByRef savedStress() As Double, _
        ByRef savedSpectrum() As Double, ByVal point As Long, ByVal side As Long) As Boolean
    Dim dx As Double, dy As Double, dz As Double, dxy As Double, dxz As Double, dyz As Double
    dx = Abs(stress(1) - savedStress(1, point, side)): dy = Abs(stress(2) - savedStress(2, point, side))
    dz = Abs(stress(3) - savedStress(3, point, side)): dxy = Abs(stress(4) - savedStress(4, point, side))
    dxz = Abs(stress(5) - savedStress(5, point, side)): dyz = Abs(stress(6) - savedStress(6, point, side))
    Dim bound As Double, distance As Double, tensorScale As Double
    bound = GeomMax(dx + dxy + dxz, GeomMax(dy + dxy + dyz, dz + dxz + dyz))
    distance = GeomMin(Abs(savedSpectrum(1, point, side)), _
        GeomMin(Abs(savedSpectrum(2, point, side)), Abs(savedSpectrum(3, point, side))))
    tensorScale = GeomMax(Abs(savedSpectrum(1, point, side)), Abs(savedSpectrum(3, point, side))) + bound
    PrincipalSignsSeparated = (distance > bound + 0.00000001 * tensorScale) ' Запас для вычисления собственных значений около кратности.
End Function

' Строит локальную задачу уменьшения вклада невязок с большой чувствительностью нагрузки.
Friend Function TryPrepareMaterialAdjoint(ByVal stepLength As Double, ByVal absolute As Double, ByVal relative As Double, _
        ByRef weighted() As Double, ByRef planes() As Double, ByRef bounds() As Double, ByRef widths() As Double, _
        ByRef strainTolerance As Double, _
        ByVal current As Double, ByVal prior As Double, ByVal remainderSlope As Double, ByRef objective As Double) As Boolean
    RequireCandidate
    If Not IsFiniteDouble(remainderSlope) Or remainderSlope < 0# Then Exit Function
    If Not mControlActive Or stepLength <= 0# Or WallTimeExpired Then Exit Function
    Dim size As Long, weak As Long, free As Long, reducedSize As Long, count As Long, variables As Long
    Dim i As Long, j As Long, k As Long, row As Long, weights() As Double, full() As Double, dual() As Double
    Dim adjoint As New CCoupledLinearSystem, projected() As Double, scaled() As Double, reduced() As Double
    Dim residual() As Double, cap As Double, norm As Double, total As Double, margin As Double, control As Double
    Dim difference As Double, normalizedSlope As Double
    size = mDegreeCount + 1: weak = mGaugeStart - 1: free = weak - GAUGE_COUNT
    reducedSize = size - GAUGE_COUNT: count = weak + 6: variables = reducedSize + weak + 1
    BuildControlledMatrix full, size, mCandidate
    If mMinimaxBasis Is Nothing Then
        ' Оценка нагрузки уже собрала full на этом поле. Для базиса нужны только строки кинематических связей.
        Dim constraints() As Double, basis As New CCoupledMinimaxBasis
        ReDim constraints(1 To weak, 1 To mDegreeCount)
        For i = mGaugeStart To mDegreeCount
            For j = 1 To weak
                constraints(j, i) = full(j, i) * mHybridScales(j) * mReferenceModulus
            Next j
        Next i
        PrepareSpatialArcMetric
        If Not basis.Prepare(weak, GAUGE_COUNT, constraints, mSpatialArcMetric, mHybridScales) Then Exit Function
        Set mMinimaxBasis = basis
    End If
    ReDim dual(1 To size, 1 To size), weights(1 To size), residual(1 To count)
    For i = 1 To size
        For j = 1 To size
            dual(i, j) = full(j, i)
            If i >= mGaugeStart And i <= mDegreeCount Then dual(i, j) = dual(i, j) * mReferenceModulus
        Next j
    Next i
    weights(size) = 1#
    If Not adjoint.Solve(dual, weights, size) Then Exit Function
    mSection.CopyResultantResidualProjection projected
    norm = EquilibriumTolerance(absolute, relative)
    strainTolerance = absolute / mReferenceModulus
    If norm <= absolute Then Exit Function
    ' Нулевая поправка должна быть допустима. Запас оставляем, только если он есть у текущей пробы.
    cap = 0.98 * norm
    For i = 1 To weak
        residual(i) = mResidual(i)
        cap = GeomMax(cap, Abs(residual(i)))
        total = total + Abs(weights(i))
        For k = 1 To 6
            residual(weak + k) = residual(weak + k) + projected(i, k) * residual(i)
        Next k
    Next i
    For k = 1 To 6: cap = GeomMax(cap, Abs(residual(weak + k))): Next k
    If total <= 0# Or cap > norm * (1# + 0.0000001) Or cap <= absolute Then Exit Function
    ReDim scaled(1 To size, 1 To count + 1)
    For j = 1 To size
        For i = 1 To weak
            scaled(j, i) = full(j, i) * mHybridScales(j) / cap
            For k = 1 To 6
                If projected(i, k) <> 0# Then scaled(j, weak + k) = scaled(j, weak + k) + projected(i, k) * scaled(j, i)
            Next k
        Next i
        scaled(j, count + 1) = full(j, size) * mHybridScales(j)
    Next j
    mMinimaxBasis.Reduce scaled, stepLength, reduced
    ReDim weighted(1 To variables, 1 To 1), widths(1 To variables)
    ReDim planes(1 To variables, 1 To 2 * count + weak + 4), bounds(1 To 2 * count + weak + 4)
    For j = free + 1 To reducedSize - 1: widths(j) = -1#: Next j ' Реакции связей свободны.
    ' Вводим запас y каждой слабой строки относительно cap. При 0 <= y <= 1 - absolute/cap
    ' минимум 1 - сумма |w| y / сумма |w| эквивалентен минимуму суммы взвешенных модулей с полом.
    margin = 1# - absolute / cap
    For i = 1 To count
        For j = 1 To reducedSize
            planes(j, i) = reduced(j, i): planes(j, i + count) = -reduced(j, i)
        Next j
        bounds(i) = GeomMax(0#, 1# - residual(i) / cap)
        bounds(i + count) = GeomMax(0#, 1# + residual(i) / cap)
        If i <= weak Then
            j = reducedSize + i: weighted(j, 1) = -Abs(weights(i)) / total
            widths(j) = margin: planes(j, i) = 1#: planes(j, i + count) = 1#
            planes(j, 2 * count + i) = -1#
        End If
    Next i
    ' Сохраняем достигнутую величину деформации в линейном прогнозе. Нелинейная проверка обязательна.
    row = 2 * count + weak + 1
    For j = 1 To reducedSize
        control = reduced(j, count + 1)
        planes(j, row) = control: planes(j, row + 1) = -control
    Next j
    ' При фиксированной материальной цели остаток пропорционален |lambda - prior|.
    ' Дополнительная переменная — уменьшение этого модуля в координатах множителя.
    difference = (current - prior) / mHybridScales(size)
    normalizedSlope = remainderSlope * mHybridScales(size) / (cap * total)
    objective = 1# + normalizedSlope * Abs(difference)
    weighted(variables, 1) = -normalizedSlope
    widths(variables) = -1#
    planes(reducedSize, row + 2) = 1#: planes(reducedSize, row + 3) = -1#
    planes(variables, row + 2) = 1#: planes(variables, row + 3) = 1#
    bounds(row + 2) = Abs(difference) - difference: bounds(row + 3) = Abs(difference) + difference
    TryPrepareMaterialAdjoint = True
End Function

' Предлагает поправку в области доверия. Полное нелинейное равновесие проверяет вызывающий метод.
Friend Function TryMaterialAdjointDirection(ByRef weighted() As Double, ByRef planes() As Double, ByRef bounds() As Double, _
        ByRef widths() As Double, ByVal stepLength As Double, ByVal radius As Double, ByRef move() As Double, _
        ByRef normals() As Double, ByRef margins() As Double, ByRef speeds() As Double, ByVal signCount As Long, ByVal objective As Double) As Boolean
    Dim optimizer As New CCoupledMinimaxStep, origin(1 To 1) As Double, delta() As Double, reduced() As Double
    Dim i As Long, size As Long, free As Long, prediction As Double
    If WallTimeExpired Then Exit Function
    size = mDegreeCount + 1 - GAUGE_COUNT: free = mGaugeStart - 1 - GAUGE_COUNT
    For i = 1 To free: widths(i) = radius: Next i
    widths(size) = 12# * radius / mHybridScales(mDegreeCount + 1)
    origin(1) = objective
    Dim activePlanes() As Double, activeBounds() As Double
    CopyReachablePrincipalPlanes planes, bounds, normals, margins, speeds, signCount, radius, activePlanes, activeBounds
    If Not optimizer.TryMinimizeConstrained(weighted, origin, widths, activePlanes, activeBounds, UBound(activeBounds), delta, prediction) Then Exit Function
    ReDim reduced(1 To size)
    For i = 1 To size: reduced(i) = delta(i): Next i
    mMinimaxBasis.Expand reduced, stepLength, move
    For i = 1 To mDegreeCount + 1: move(i) = move(i) * mHybridScales(i): Next i
    TryMaterialAdjointDirection = True
End Function

' Строит градиенты знаковых границ на всех материальных станциях текущей пробной истории.
Friend Function TryPrepareAdjointPrincipalPlanes(ByVal stepLength As Double, ByRef normals() As Double, _
        ByRef margins() As Double, ByRef speeds() As Double, ByRef count As Long) As Boolean
    RequireCandidate
    Dim side As Long, point As Long, principal As Long, degree As Long, column As Long, k As Long
    Dim free As Long, strain(1 To 6) As Double, gradient(1 To 6) As Double, value As Double, sign As Double
    Dim response As CCoupledReinforcedResponse, physical() As Double, projection() As Double, speed As Double
    If mMinimaxBasis Is Nothing Or Not mUseSpatialHistory Or Not HasPrincipalBoundaries Then Exit Function
    free = mGaugeStart - 1 - GAUGE_COUNT
    count = 0
    k = 9 * mSection.ConcretePointCount
    ReDim normals(1 To free, 1 To k), margins(1 To k), speeds(1 To k)
    mMinimaxBasis.CopyFieldLoadProjection stepLength, projection
    For degree = 1 To mGaugeStart - 1
        For column = 1 To free
            projection(degree, column) = projection(degree, column) * mHybridScales(degree)
        Next column
    Next degree
    For side = -1 To 1
        Set response = YieldResponse(side)
        For point = 1 To mSection.ConcretePointCount
            If WallTimeExpired Then Exit Function
            YieldStrain point, side, mCandidate, strain
            For principal = 1 To 3
                If response.TryReadPrincipalBoundary(point, strain, principal, value, gradient, True) Then
                    ReDim physical(1 To mDegreeCount)
                    mSection.AddStationStrainGradient point, side * SPATIAL_HALF_STEP, gradient, physical
                    count = count + 1
                    sign = -Sgn(value)
                    speed = 0#
                    For degree = 1 To mGaugeStart - 1
                        If physical(degree) <> 0# Then
                            For column = 1 To free
                                normals(column, count) = normals(column, count) + sign * physical(degree) * projection(degree, column)
                            Next column
                        End If
                    Next degree
                    For column = 1 To free
                        speed = speed + Abs(normals(column, count))
                    Next column
                    margins(count) = 0.9 * Abs(value)
                    speeds(count) = speed
                End If
            Next principal
        Next point
    Next side
    TryPrepareAdjointPrincipalPlanes = True
End Function

' Добавляет только знаковые границы, достижимые при текущем радиусе поправки.
Private Sub CopyReachablePrincipalPlanes(ByRef planes() As Double, ByRef bounds() As Double, _
        ByRef normals() As Double, ByRef margins() As Double, ByRef speeds() As Double, _
        ByVal count As Long, ByVal radius As Double, ByRef activePlanes() As Double, ByRef activeBounds() As Double)
    Dim row As Long, i As Long, j As Long, free As Long, variables As Long, base As Long, total As Long
    base = UBound(bounds): variables = UBound(planes, 1): total = base
    For i = 1 To count
        If speeds(i) * radius > margins(i) Then total = total + 1
    Next i
    ReDim activePlanes(1 To variables, 1 To total), activeBounds(1 To total)
    For i = 1 To base
        For j = 1 To variables
            activePlanes(j, i) = planes(j, i)
        Next j
        activeBounds(i) = bounds(i)
    Next i
    If count > 0 Then
        row = base: free = UBound(normals, 1)
        For i = 1 To count
            If speeds(i) * radius > margins(i) Then
                row = row + 1
                For j = 1 To free
                    activePlanes(j, row) = normals(j, i)
                Next j
                activeBounds(row) = margins(i)
            End If
        Next i
    End If
End Sub

' Уточняет правое плечо на той же фазе и предыстории; основное продолжение не принимает это поле.
Friend Function TryRefineDropEquilibrium(ByVal fields As Collection, ByVal factor As Double, ByVal estimate As Double, _
        ByVal absolute As Double, ByVal relative As Double, _
        ByRef corrected() As Double, ByRef reached As Double, ByRef uncertainty As Double) As Boolean
    If Not mControlActive Or Not mUseSpatialHistory Or WallTimeExpired Or fields.Count < 3 Then Exit Function
    Dim physical As Long, size As Long, width As Double, load(1 To COMPONENT_COUNT) As Double
    Dim field() As Double, prior() As Double, matrix() As Double, columns() As Double, projection() As Double
    Dim left() As Double, right() As Double, singular() As Double, tolerance As Double
    physical = mGaugeStart - 1: size = mDegreeCount + 1
    field = fields(fields.Count): prior = fields(fields.Count - 1)
    width = SpatialFieldDistance(field, prior)
    If width <= 0# Then Exit Function
    SetControlledLoad factor, load
    If Not Evaluate(field, True, recordTrial:=False, consistentBranch:=True, _
            refinedBranch:=True, forceEquationsOnly:=True) Then Exit Function
    tolerance = EquilibriumTolerance(absolute, relative)
    BuildControlledMatrix matrix, size, field
    If Not TryBuildPhaseTangentBasis(matrix, columns, projection) Then Exit Function
    If Not TryBuildPhaseSingularBasis(columns, projection, left, right, singular) Then Exit Function

    Dim state() As Double, soft As Long
    state = field: ReDim Preserve state(1 To size): state(size) = factor
    soft = CountWeakPhaseModes(left, right, singular, 0.5 * width)
    If soft = 0 Then Exit Function
    If Not TryBalanceStrongPhaseModes(state, field, left, right, soft, 0.5 * width, 0.000003 * tolerance) Then Exit Function
    Dim move() As Double, trial() As Double
    If Not TryWeakPhaseCorrection(state, left, right, soft, 0.1 * width, absolute, relative, move) Then Exit Function
    Dim i As Long, cut As Long, part As Double, previous() As Double, displacement() As Double, phase() As Double
    Dim coordinate As Double, advance As Double, length As Double
    previous = fields(fields.Count - 2): displacement = prior
    For i = 1 To mDegreeCount: displacement(i) = prior(i) - previous(i): Next i
    If Not SelectSpatialDirectionControl(previous, prior, displacement, phase, coordinate, advance) Then Exit Function
    ReDim trial(1 To size)
    For cut = 0 To 3
        If WallTimeExpired Then Exit Function
        part = 0.5 ^ cut
        For i = 1 To size: trial(i) = state(i) + part * move(i): Next i
        If TryBalanceStrongPhaseModes(trial, field, left, right, soft, 0.5 * width, 0.000003 * tolerance) Then
            corrected = trial: ReDim Preserve corrected(1 To mDegreeCount): reached = trial(size)
            length = SpatialFieldDistance(corrected, prior)
            advance = 0#
            For i = 1 To physical: advance = advance + (corrected(i) - prior(i)) * phase(i): Next i
            If length <= 2# * width And advance >= 0.5 * length And reached > 0# Then
                If VerifyDropEquilibrium(corrected, reached, width, absolute, relative, uncertainty) Then
                    If reached + uncertainty < factor + estimate Then Exit For
                End If
            End If
        End If
    Next cut
    If cut > 3 Then Exit Function
    TryRefineDropEquilibrium = True
End Function

' Берёт наибольший сильный блок, чья первая линейная поправка оставляет запас области доверия.
' Мерой служит длина поля, поэтому реакции связей и масштаб множителя не искажают выбор раздела.
Private Function CountWeakPhaseModes(ByRef left() As Double, ByRef right() As Double, ByRef singular() As Double, _
        ByVal radius As Double) As Long
    Dim physical As Long, first As Long, i As Long, j As Long, coefficient As Double, limitSquare As Double
    Dim movement() As Double, unused() As Double
    physical = UBound(left, 1): ReDim movement(1 To mDegreeCount)
    limitSquare = (0.3 * radius) ^ 2
    For j = physical To 2 Step -1
        If WallTimeExpired Then Exit Function
        coefficient = 0#
        For i = 1 To physical: coefficient = coefficient - left(i, j) * mResidual(i): Next i
        coefficient = coefficient / singular(j)
        For i = 1 To physical: movement(i) = movement(i) + coefficient * right(i, j): Next i
        If ArcPhysicalSquare(movement, unused) <= limitSquare Then first = j
    Next j
    If first > 1 And physical - first + 1 > physical \ 2 Then CountWeakPhaseModes = first - 1
End Function

' Условное движение по мягкому блоку сохраняет сильные уравнения в первом порядке.
Private Function TryWeakPhaseCorrection(ByRef state() As Double, ByRef left() As Double, ByRef right() As Double, _
        ByVal soft As Long, ByVal width As Double, ByVal absolute As Double, ByVal relative As Double, ByRef move() As Double) As Boolean
    Dim matrix() As Double, system() As Double, tangent() As Double, rhs() As Double, corrected() As Double
    Dim i As Long, j As Long, k As Long, row As Long, physical As Long, rank As Long, size As Long
    Dim algebra As New CCoupledLinearSystem
    If Not ReadPhaseTrial(state, True, matrix) Then Exit Function
    physical = UBound(left, 1): rank = physical - soft: size = UBound(state)
    BuildStrongPhaseBlock matrix, right, left, soft, system
    If Not algebra.Factor(system, rank) Then Exit Function
    ReDim tangent(1 To size, 1 To soft), corrected(1 To physical), rhs(1 To rank)
    For j = 1 To soft
        For row = 1 To physical
            corrected(row) = 0#
            For i = 1 To size: corrected(row) = corrected(row) + matrix(i, row) * right(i, j): Next i
        Next row
        For k = 1 To rank
            rhs(k) = 0#
            For row = 1 To physical: rhs(k) = rhs(k) - left(row, k + soft) * corrected(row): Next row
        Next k
        If Not algebra.SolveFactored(rhs) Then Exit Function
        For i = 1 To size
            tangent(i, j) = right(i, j)
            For k = 1 To rank: tangent(i, j) = tangent(i, j) + right(i, k + soft) * rhs(k): Next k
        Next i
    Next j
    Dim weights() As Double, stepSize() As Double
    If Not TryPhaseLoadAdjoint(matrix, weights) Then Exit Function
    If Not TryWeightedPhaseCorrection(matrix, tangent, weights, width, absolute, relative, stepSize) Then Exit Function
    ReDim move(1 To size)
    For j = 1 To soft
        For i = 1 To size: move(i) = move(i) + tangent(i, j) * stepSize(j): Next i
    Next j
    TryWeakPhaseCorrection = True
End Function

' Решает сопряжённую систему для чувствительности множителя к остаткам уравнений.
Private Function TryPhaseLoadAdjoint(ByRef matrix() As Double, ByRef weights() As Double) As Boolean
    Dim dual() As Double, size As Long, i As Long, j As Long, algebra As New CCoupledLinearSystem
    size = UBound(matrix, 1): ReDim dual(1 To size, 1 To size), weights(1 To size)
    For j = 1 To size
        For i = 1 To size: dual(i, j) = matrix(j, i): Next i
    Next j
    weights(size) = 1#
    TryPhaseLoadAdjoint = algebra.Solve(dual, weights, size)
End Function

' Даёт нижний уровень оценки от абсолютного допуска в текущей линеаризации. Используется только для выбора пробы.
Friend Function TryEstimateAbsoluteLoadUncertainty(ByVal absolute As Double, ByRef estimate As Double) As Boolean
    Dim matrix() As Double, weights() As Double, i As Long
    If Not mControlActive Or WallTimeExpired Then Exit Function
    BuildControlledMatrix matrix, mDegreeCount + 1, mCandidate
    If Not TryPhaseLoadAdjoint(matrix, weights) Then Exit Function
    estimate = 0#
    For i = 1 To UBound(weights): estimate = estimate + Abs(weights(i)) * absolute: Next i
    TryEstimateAbsoluteLoadUncertainty = (estimate > 0#)
End Function

' Минимизирует сумму взвешенных остатков с нижней границей абсолютного допуска.
' Дополнительная координата строки показывает оставшийся запас от общей границы до её модуля.
Private Function TryWeightedPhaseCorrection(ByRef matrix() As Double, ByRef tangent() As Double, ByRef weights() As Double, _
        ByVal width As Double, ByVal absolute As Double, ByVal relative As Double, ByRef movement() As Double) As Boolean
    Dim physical As Long, soft As Long, rows As Long, vars As Long, planesCount As Long, i As Long, j As Long, k As Long
    Dim force() As Double, weak() As Double, norm() As Double, total As Double, cap As Double
    Dim inequalities() As Double, limits() As Double, widths() As Double, objective() As Double, residual(1 To 1) As Double
    Dim optimizer As New CCoupledMinimaxStep, prediction As Double
    If WallTimeExpired Then Exit Function
    physical = mGaugeStart - 1: soft = UBound(tangent, 2): rows = physical + COMPONENT_COUNT: vars = soft + physical
    planesCount = 2 * rows + physical
    mSection.CopyResultantResidualProjection force
    cap = 0.999 * EquilibriumTolerance(absolute, relative)
    If cap <= absolute Then Exit Function
    ReDim weak(1 To soft, 1 To rows), norm(1 To rows)
    For i = 1 To physical
        total = total + Abs(weights(i)): norm(i) = mResidual(i) / cap
        For k = 1 To COMPONENT_COUNT: norm(physical + k) = norm(physical + k) + force(i, k) * norm(i): Next k
        For j = 1 To soft
            For k = 1 To UBound(tangent, 1): weak(j, i) = weak(j, i) + matrix(k, i) * tangent(k, j) / cap: Next k
            For k = 1 To COMPONENT_COUNT: weak(j, physical + k) = weak(j, physical + k) + force(i, k) * weak(j, i): Next k
        Next j
    Next i
    If total <= 0# Then Exit Function
    ReDim inequalities(1 To vars, 1 To planesCount), limits(1 To planesCount), widths(1 To vars), objective(1 To vars, 1 To 1)
    For j = 1 To soft: widths(j) = width: Next j
    For i = 1 To rows
        If Abs(norm(i)) > 1# Then Exit Function
        limits(i) = 1# - norm(i): limits(i + rows) = 1# + norm(i)
        For j = 1 To soft: inequalities(j, i) = weak(j, i): inequalities(j, i + rows) = -weak(j, i): Next j
        If i <= physical Then
            j = soft + i
            widths(j) = 1# - absolute / cap: objective(j, 1) = -Abs(weights(i)) / total
            inequalities(j, i) = 1#: inequalities(j, i + rows) = 1#: inequalities(j, 2 * rows + i) = -1#
        End If
    Next i
    residual(1) = 1#
    TryWeightedPhaseCorrection = optimizer.TryMinimizeConstrained(objective, residual, widths, inequalities, limits, planesCount, movement, prediction)
End Function

' Проверяет полные материалы и усилия на построенном поле, прежде чем передать его проверке спада.
Private Function VerifyDropEquilibrium(ByRef field() As Double, ByVal factor As Double, ByVal width As Double, _
        ByVal absolute As Double, ByVal relative As Double, ByRef estimate As Double) As Boolean
    Dim load(1 To COMPONENT_COUNT) As Double, tolerance As Double
    SetControlledLoad factor, load
    If Not Evaluate(field, True) Then Exit Function
    tolerance = EquilibriumTolerance(absolute, relative)
    If EquilibriumNorm(load, field) > tolerance Or Not GaugesVerified(tolerance) Then Exit Function
    If Abs(ControlResidual(field)) > GeomMin(absolute, 0.1 * width * mReferenceModulus) Then Exit Function
    If GoverningMaterialUse(False) > 1# Then Exit Function
    mCandidate = field: mTrialLambda = factor
    VerifyDropEquilibrium = TryEstimateFromTrialEquations(absolute, 0#, estimate, componentwise:=True)
End Function

' Исходный базис ортонормирован по полной метрике деформаций и удовлетворяет связям.
' Следующие координаты — нагрузка и реакции. Масштаб каждой из них задаёт норма её слабых уравнений.
Private Function TryBuildPhaseTangentBasis(ByRef matrix() As Double, ByRef columns() As Double, ByRef projection() As Double) As Boolean
    Dim physical As Long, free As Long, size As Long, row As Long, col As Long, i As Long, j As Long
    Dim basis As New CCoupledMinimaxBasis, phase As New CCoupledNullSpace, scales() As Double, tangent() As Double
    Dim raw() As Double, weak() As Double, normal() As Double, reduced() As Double, rms As Double, norm As Double
    physical = mGaugeStart - 1: free = physical - GAUGE_COUNT: size = mDegreeCount + 1
    ReDim scales(1 To mDegreeCount), raw(1 To size, 1 To physical + 1)
    ReDim weak(1 To physical, 1 To physical + 1), normal(1 To 1, 1 To physical + 1)
    For i = 1 To mDegreeCount: scales(i) = 1#: Next i
    PrepareSpatialArcMetric
    If Not basis.Prepare(physical, GAUGE_COUNT, matrix, mSpatialArcMetric, scales) Then Exit Function
    basis.CopyFieldLoadProjection 1#, tangent
    For col = 1 To free
        For row = 1 To physical: raw(row, col) = tangent(row, col): Next row
    Next col
    raw(size, free + 1) = 1#
    For col = 1 To GAUGE_COUNT: raw(physical + col, free + 1 + col) = 1#: Next col

    For col = 1 To free
        For i = 1 To physical
            normal(1, col) = normal(1, col) + raw(i, col) * mControlProjection(i)
            For row = 1 To physical: weak(row, col) = weak(row, col) + raw(i, col) * matrix(i, row): Next row
        Next i
        For row = 1 To physical: rms = rms + weak(row, col) ^ 2: Next row
    Next col
    If rms <= 0# Then Exit Function
    rms = Sqr(rms / free)
    For col = free + 1 To physical + 1
        If col = free + 1 Then i = size Else i = physical + col - free - 1
        norm = 0#
        For row = 1 To physical: norm = norm + matrix(i, row) ^ 2: Next row
        If norm <= 0# Then Exit Function
        raw(i, col) = rms / Sqr(norm)
        For row = 1 To physical: weak(row, col) = matrix(i, row) * raw(i, col): Next row
    Next col
    If Not phase.Prepare(normal, physical + 1, 1) Then Exit Function
    phase.CopyNullBasis reduced
    ReDim columns(1 To physical, 1 To physical), projection(1 To size, 1 To physical)
    For col = 1 To physical
        For j = 1 To physical + 1
            For row = 1 To size: projection(row, col) = projection(row, col) + raw(row, j) * reduced(col, j): Next row
            For row = 1 To physical: columns(row, col) = columns(row, col) + weak(row, j) * reduced(col, j): Next row
        Next j
    Next col
    TryBuildPhaseTangentBasis = True
End Function

' Уравнения сильного блока уточняются в его собственных координатах при фиксированном мягком поле.
Private Function TryBalanceStrongPhaseModes(ByRef state() As Double, ByRef origin() As Double, ByRef left() As Double, _
        ByRef right() As Double, ByVal soft As Long, ByVal radius As Double, ByVal bound As Double) As Boolean
    Const PASSES As Long = 12
    Const CUTS As Long = 4
    Dim rank As Long, size As Long, i As Long, j As Long, cut As Long, iteration As Long
    Dim before() As Double, after() As Double, system() As Double, raw() As Double, increment() As Double
    Dim trial() As Double, field() As Double, part As Double, maximum As Double, norm As Double, score As Double
    Dim algebra As New CCoupledLinearSystem
    size = UBound(state): rank = UBound(left, 2) - soft
    If rank < 1 Then Exit Function
    ReDim increment(1 To size), trial(1 To size)
    For iteration = 1 To PASSES
        If WallTimeExpired Then Exit Function
        If Not ReadPhaseTrial(state, True, raw) Then Exit Function
        norm = ReadStrongPhaseResidual(left, soft, before, maximum)
        If maximum <= bound Then TryBalanceStrongPhaseModes = True: Exit Function
        BuildStrongPhaseBlock raw, right, left, soft, system
        For i = 1 To rank: before(i) = -before(i): Next i
        If Not algebra.Solve(system, before, rank) Then Exit Function
        For i = 1 To size
            increment(i) = 0#
            For j = 1 To rank: increment(i) = increment(i) + right(i, soft + j) * before(j): Next j
        Next i
        For cut = 0 To CUTS
            part = 0.5 ^ cut
            For i = 1 To size: trial(i) = state(i) + part * increment(i): Next i
            field = trial: ReDim Preserve field(1 To mDegreeCount)
            If SpatialFieldDistance(field, origin) <= radius Then
                If ReadPhaseTrial(trial, False, raw) Then
                    score = ReadStrongPhaseResidual(left, soft, after, maximum)
                    If score < norm Then Exit For
                End If
            End If
        Next cut
        If cut > CUTS Then Exit Function
        state = trial
    Next iteration
End Function

' Читает нелинейные остатки при фиксированной фазе и без записи истории.
Private Function ReadPhaseTrial(ByRef state() As Double, ByVal tangent As Boolean, ByRef matrix() As Double) As Boolean
    Dim load(1 To COMPONENT_COUNT) As Double, field() As Double
    SetControlledLoad state(mDegreeCount + 1), load
    field = state: ReDim Preserve field(1 To mDegreeCount)
    If Not Evaluate(field, tangent, recordTrial:=False, consistentBranch:=True, _
            refinedBranch:=True, forceEquationsOnly:=True) Then Exit Function
    If tangent Then BuildControlledMatrix matrix, mDegreeCount + 1, field
    ReadPhaseTrial = True
End Function

' Измеряет невязку в подпространстве хорошо обусловленных уравнений.
Private Function ReadStrongPhaseResidual(ByRef left() As Double, ByVal soft As Long, ByRef residual() As Double, ByRef maximum As Double) As Double
    Dim physical As Long, rank As Long, i As Long, j As Long
    physical = UBound(left, 1): rank = physical - soft
    ReDim residual(1 To rank): maximum = 0#
    For j = 1 To rank
        For i = 1 To physical: residual(j) = residual(j) + left(i, soft + j) * mResidual(i): Next i
        maximum = GeomMax(maximum, Abs(residual(j)))
        ReadStrongPhaseResidual = ReadStrongPhaseResidual + residual(j) ^ 2
    Next j
End Function

' Проецирует текущую касательную на сохранённые базисы сильных уравнений и приращений.
Private Sub BuildStrongPhaseBlock(ByRef matrix() As Double, ByRef right() As Double, ByRef left() As Double, _
        ByVal soft As Long, ByRef system() As Double)
    Dim i As Long, j As Long, k As Long, row As Long, physical As Long, rank As Long, size As Long
    Dim reduced() As Double
    physical = UBound(left, 1): rank = physical - soft: size = UBound(matrix, 1)
    ReDim reduced(1 To physical), system(1 To rank, 1 To rank)
    For j = 1 To rank
        For row = 1 To physical
            reduced(row) = 0#
            For i = 1 To size: reduced(row) = reduced(row) + matrix(i, row) * right(i, soft + j): Next i
        Next row
        For k = 1 To rank
            For row = 1 To physical: system(j, k) = system(j, k) + left(row, soft + k) * reduced(row): Next row
        Next k
    Next j
End Sub

' Применяет существующее одностороннее вращение Якоби. Левые векторы восстанавливаются умножением исходной касательной.
Private Function TryBuildPhaseSingularBasis(ByRef columns() As Double, ByRef projection() As Double, _
        ByRef left() As Double, ByRef right() As Double, ByRef singular() As Double) As Boolean
    Dim rotated() As Double, axes() As Double, count As Long, size As Long, row As Long, i As Long, j As Long, norm As Double
    rotated = columns: count = UBound(columns, 2): size = UBound(projection, 1)
    If Not FindWeakTangentModes(rotated, count, axes) Then Exit Function
    ReDim left(1 To count, 1 To count), right(1 To size, 1 To count), singular(1 To count)
    For j = 1 To count
        For i = 1 To count
            For row = 1 To size: right(row, j) = right(row, j) + projection(row, i) * axes(i, j): Next row
            For row = 1 To count: left(row, j) = left(row, j) + columns(row, i) * axes(i, j): Next row
        Next i
        norm = 0#
        For row = 1 To count: norm = norm + left(row, j) ^ 2: Next row
        If norm <= 0# Then Exit Function
        singular(j) = Sqr(norm)
        For row = 1 To count: left(row, j) = left(row, j) / singular(j): Next row
    Next j
    TryBuildPhaseSingularBasis = True
End Function

' Ищет ближайшее проверяемое равновесие на той же фазе и истории при фиксированной нагрузке.
' Пробные поля уточняют нижнюю опору пика и остаются вне основной траектории.
Friend Function TryRefinePeakCompressionSwitch(ByRef origin() As Double, ByVal factor As Double, _
        ByVal width As Double, ByVal absolute As Double, ByVal relative As Double, ByVal target As Double, _
        ByRef corrected() As Double, ByRef errorBound As Double) As Boolean
    If Not mControlActive Or Not HasPrincipalBoundaries Or width <= 0# Or target <= 0# Then Exit Function
    Dim matrix() As Double, basis() As Double, current() As Double, best() As Double, trial() As Double
    Dim movement() As Double, switches() As Double, order() As Long, coordinates(1 To 6) As Double
    Dim dofs As Long, i As Long, pass As Long, side As Long, point As Long, rank As Long, candidate As Long
    Dim improved As Boolean, count As Long, phaseError As Double
    Dim gap As Double, prior As Double, drive As Double, value As Double, share As Double
    Dim cut As Long, limit As Double, load(1 To COMPONENT_COUNT) As Double, forceTolerance As Double
    Dim localDerivative(1 To 6) As Double
    dofs = mDegreeCount
    ReDim trial(1 To dofs)
    current = origin
    If Not VerifyDropEquilibrium(origin, factor, width, absolute, relative, errorBound) Then Exit Function
    BuildControlledMatrix matrix, dofs + 1, origin
    forceTolerance = EquilibriumTolerance(absolute, relative)
    SetControlledLoad factor, load
    If Not TryBuildPeakCompressionBasis(matrix, width, forceTolerance, basis) Then Exit Function
    ReDim reduced(1 To UBound(basis, 2))
    limit = 0.15 * width
    For pass = 1 To 3
        improved = False
        CollectPeakCompressionSwitches current, basis, limit, movement, switches, order, count
        For rank = 1 To count
            If WallTimeExpired Then Exit Function
            candidate = order(rank)
            point = CLng(switches(1, candidate)): side = CLng(switches(2, candidate))
            prior = switches(3, candidate): gap = switches(4, candidate)
            For cut = 0 To 1
                If WallTimeExpired Then Exit Function
                share = 1.1 + 0.4 * cut
                For i = 1 To dofs: trial(i) = current(i) + share * movement(i, candidate): Next i
                If SpatialFieldDistance(origin, trial) > limit Then GoTo NextProbe
                phaseError = 0#
                For i = 1 To dofs: phaseError = phaseError + mControlProjection(i) * (trial(i) - origin(i)): Next i
                If Abs(phaseError) > 0.00000001 * width Then GoTo NextProbe
                YieldStrain point, side, trial, coordinates
                If Not TryReadASDCompressionDriveAtStation(point, side, coordinates, drive, localDerivative, False) Then GoTo NextProbe
                If gap * (drive - prior) >= 0# Then GoTo NextProbe
                If Not Evaluate(trial, False, recordTrial:=False, forceEquationsOnly:=True) Then GoTo NextProbe
                If EquilibriumNorm(load, trial) > forceTolerance Or Not GaugesVerified(forceTolerance) Then GoTo NextProbe
                If Not VerifyDropEquilibrium(trial, factor, width, absolute, relative, value) Then GoTo NextProbe
                If value < errorBound Then
                    errorBound = value: best = trial: improved = True
                    If value <= target Then GoTo SufficientSupport
                End If
NextProbe:
            Next cut
        Next rank
        If Not improved Then Exit Function
        current = best
    Next pass
    Exit Function
SufficientSupport:
    corrected = best
    TryRefinePeakCompressionSwitch = True
End Function

' Сортирует линеаризованные переходы сжатия по длине требуемого изменения поля.
Private Sub CollectPeakCompressionSwitches(ByRef current() As Double, ByRef basis() As Double, ByVal limit As Double, _
        ByRef movement() As Double, ByRef switches() As Double, ByRef order() As Long, ByRef count As Long)
    Dim physical As Long, dofs As Long, total As Long, side As Long, point As Long, i As Long, j As Long, place As Long
    Dim x As Double, y As Double, area As Double, prior As Double, drive As Double, gap As Double, square As Double, distance As Double
    Dim gradient() As Double, reduced() As Double, neighbor() As Double, strain(1 To 6) As Double, localDerivative(1 To 6) As Double
    dofs = mDegreeCount: physical = mGaugeStart - 1: total = 3 * mSection.ConcretePointCount
    ReDim movement(1 To dofs, 1 To total), switches(1 To 5, 1 To total), order(1 To total)
    ReDim gradient(1 To dofs), reduced(1 To UBound(basis, 2)), neighbor(1 To dofs)
    count = 0
    For side = -1 To 1
        For point = 1 To mSection.ConcretePointCount
            If WallTimeExpired Then count = 0: Exit Sub
            mSection.point point, x, y, area
            If area <= 0# Then GoTo NextPoint ' Точка нулевого веса не меняет силовую касательную при переключении.
            If Not TryReadAcceptedASDCompression(point, side, prior) Then GoTo NextPoint
            YieldStrain point, side, current, strain
            If Not TryReadASDCompressionDriveAtStation(point, side, strain, drive, localDerivative) Then GoTo NextPoint
            gap = drive - prior
            If gap = 0# Then GoTo NextPoint
            For i = 1 To physical: gradient(i) = 0#: Next i
            mSection.AddStationStrainGradient point, side * SPATIAL_HALF_STEP, localDerivative, gradient
            square = 0#
            For j = 1 To UBound(reduced)
                reduced(j) = 0#
                For i = 1 To physical: reduced(j) = reduced(j) + gradient(i) * basis(i, j): Next i
                square = square + reduced(j) ^ 2
            Next j
            If square <= 0# Then GoTo NextPoint
            ' Минимальная поправка в выбранных координатах достигает границы.
            For i = 1 To dofs
                drive = 0#
                For j = 1 To UBound(reduced): drive = drive + basis(i, j) * reduced(j): Next j
                movement(i, count + 1) = -gap * drive / square
                neighbor(i) = current(i) + movement(i, count + 1)
            Next i
            distance = SpatialFieldDistance(current, neighbor)
            If distance > 2# * limit Then GoTo NextPoint
            count = count + 1
            switches(1, count) = point: switches(2, count) = side: switches(3, count) = prior
            switches(4, count) = gap: switches(5, count) = distance
            place = count
            For j = count - 1 To 1 Step -1
                If distance >= switches(5, order(j)) Then Exit For
                order(j + 1) = order(j): place = j
            Next j
            order(place) = count
NextPoint:
        Next point
    Next side
End Sub

' Строит мягкие направления касательной при фиксированных нагрузке и фазе с учётом кинематических связей.
Private Function TryBuildPeakCompressionBasis(ByRef matrix() As Double, ByVal width As Double, _
        ByVal forceTolerance As Double, ByRef basis() As Double) As Boolean
    Const SOFT_MODES As Long = 24
    Dim physical As Long, free As Long, columns As Long, dofs As Long, i As Long, j As Long, k As Long
    Dim scales() As Double, field() As Double, plane() As Double, reduced() As Double, normalized() As Double
    Dim tangent() As Double, modes() As Double, norm As Double, count As Long
    Dim kinematic As New CCoupledMinimaxBasis, phase As New CCoupledNullSpace
    dofs = mDegreeCount: physical = mGaugeStart - 1: free = physical - GAUGE_COUNT
    If free <= 1 Or forceTolerance <= 0# Then Exit Function
    ReDim scales(1 To dofs), plane(1 To 1, 1 To free)
    For i = 1 To dofs: scales(i) = 1#: Next i
    PrepareSpatialArcMetric
    If Not kinematic.Prepare(physical, GAUGE_COUNT, matrix, mSpatialArcMetric, scales) Then Exit Function
    kinematic.CopyFieldLoadProjection width, field
    For j = 1 To free
        For i = 1 To physical: plane(1, j) = plane(1, j) + mControlProjection(i) * field(i, j): Next i
    Next j
    If Not phase.Prepare(plane, free, 1) Then Exit Function
    phase.CopyNullBasis reduced
    columns = free - 1 + GAUGE_COUNT
    ReDim normalized(1 To dofs, 1 To columns), tangent(1 To physical, 1 To columns)
    For j = 1 To free - 1
        For i = 1 To physical
            For k = 1 To free: normalized(i, j) = normalized(i, j) + field(i, k) * reduced(j, k): Next k
        Next i
    Next j
    For j = 1 To GAUGE_COUNT
        norm = 0#
        For i = 1 To physical: norm = norm + matrix(physical + j, i) ^ 2: Next i
        If norm <= 0# Then Exit Function
        normalized(physical + j, free - 1 + j) = forceTolerance / Sqr(norm)
    Next j
    For j = 1 To columns
        For i = 1 To physical
            For k = 1 To dofs: tangent(i, j) = tangent(i, j) + matrix(k, i) * normalized(k, j): Next k
        Next i
    Next j
    count = CLng(GeomMin(SOFT_MODES, columns))
    If Not FindWeakTangentModes(tangent, count, modes) Then Exit Function
    ReDim basis(1 To dofs, 1 To count)
    For j = 1 To count
        For i = 1 To dofs
            For k = 1 To columns: basis(i, j) = basis(i, j) + normalized(i, k) * modes(k, j): Next k
        Next i
    Next j
    TryBuildPeakCompressionBasis = True
End Function

' Разрешает подбор реакций по максимуму невязки при различимом снижении принятой нагрузки.
Friend Property Let RecoverPostPeakReactions(ByVal enabled As Boolean)
    mRecoverPostPeakReactions = enabled
End Property

Friend Property Get RecoverPostPeakReactions() As Boolean
    RecoverPostPeakReactions = mRecoverPostPeakReactions
End Property

' Собирает непрерывную оценку у предела сжатия на текущей принятой истории.
Friend Function TryCompressionTerminalInterval(ByVal material As CCoupledFieldMaterialControl, ByRef anchor() As Double, _
        ByVal anchorFactor As Double, ByVal radius As Double, ByVal absolute As Double, ByVal relative As Double, _
        ByVal maximum As Double, ByRef lower As Double, ByRef upper As Double) As Boolean
    If mWallBudget Is Nothing Or Not mCandidateReady Or Not mUseSpatialHistory Or mJointGradientBlend Or WallTimeExpired Then Exit Function
    If material.Kind <> cplConcreteCompression Or radius <= 0# Or mTrialLambda <= 0# Then Exit Function
    On Error GoTo Unavailable
    Dim tangent() As Double, linear() As Double, residual() As Double, widths() As Double, center() As Double
    Dim tolerance As Double, physical() As Double, sectionRows() As Double, scales() As Double
    Dim fieldBasis As New CCoupledMinimaxBasis, weak As Long, i As Long, j As Long, row As Long, degree As Long
    Dim materialValue As Double, field() As Double, factor As Double, revision As Long
    factor = mTrialLambda: field = mCandidate: revision = AcceptedRevision
    If Not material.TryValueAt(field, materialValue) Then Exit Function
    If materialValue > material.LimitValue Then Exit Function
    If Not TryPrepareCompressionIntervalRows(material, anchorFactor, radius, absolute, relative, tolerance, _
            tangent, linear, residual, widths, center) Then Exit Function
    weak = mGaugeStart - 1: degree = UBound(field)
    Dim rows As Long, last As Long, free As Long, side As Long, x() As Double
    rows = UBound(residual): last = degree + 1: free = UBound(tangent, 1)
    ReDim scales(1 To weak)
    For i = 1 To weak: scales(i) = 1#: Next i
    BuildControlledMatrix sectionRows, last, field
    If Not fieldBasis.Prepare(weak, GAUGE_COUNT, sectionRows, mSpatialArcMetric, scales) Then Exit Function
    fieldBasis.CopyFieldLoadProjection radius, physical
    ReadCompressionIntervalCoordinates field, anchor, physical, radius, x
    Dim upperPhase As Double
    upperPhase = (material.LimitValue - materialValue) * mReferenceModulus / tolerance
    For row = 1 To rows - 1: widths(row) = 1#: Next row
    widths(rows) = 0.5 * upperPhase: center(rows) = widths(rows)
    For row = 1 To rows
        For j = 1 To free: center(row) = center(row) - tangent(j, row) * x(j): Next j
    Next row
    Dim kinematics() As Double, weights() As Double, remaining As Double
    Dim bound As Double, candidate As New CCoupledTerminalDualWeights
    mSection.CopySpatialStrainCoefficients SPATIAL_HALF_STEP, kinematics
    For side = -1 To 1 Step 2
        If WallTimeExpired Then Exit Function
        If side < 0 Then
            If Not candidate.Initialize(tangent, linear, widths, center, side) Then Exit Function
        Else
            candidate.UseOppositeDirection
        End If
        remaining = mWallBudget.SecondsRemainingAt(Timer)
        candidate.Fit GeomMin(8#, remaining)
        candidate.CopyWeights weights
        If WallTimeExpired Then Exit Function
        If Not TryCompressionIntervalPrice(material, anchor, field, radius, physical, kinematics, weights, residual, _
                linear, side, tolerance, absolute, relative, maximum, factor, upperPhase, bound) Then Exit Function
        If side < 0 Then lower = bound Else upper = bound
    Next side
    If AcceptedRevision <> revision Then Err.Raise 5, "CCoupledNewtonSolver", "Проверка интервала изменила историю."
    TryCompressionTerminalInterval = Not WallTimeExpired
    Exit Function
Unavailable:
    If Err.Number <> 6 And Err.Number <> 11 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

' Пересобирает взвешенную строку по точным переносам напряжений и ограничивает нелинейный остаток.
Private Function TryCompressionIntervalPrice(ByVal material As CCoupledFieldMaterialControl, ByRef anchor() As Double, _
        ByRef field() As Double, ByVal radius As Double, ByRef physical() As Double, ByRef kinematics() As Double, _
        ByRef weights() As Double, ByRef residual() As Double, ByRef linear() As Double, ByVal polarity As Long, _
        ByVal tolerance As Double, ByVal absolute As Double, ByVal relative As Double, ByVal maximum As Double, _
        ByVal factor As Double, ByVal upperPhase As Double, ByRef bound As Double) As Boolean
    Dim weak As Long, free As Long, rows As Long, row As Long, column As Long, j As Long, i As Long
    weak = mGaugeStart - 1: free = UBound(physical, 2) - 1: rows = UBound(weights)
    Dim station As Long, point As Long, position As Double, centroidX As Double, centroidY As Double, weight As Double
    Dim response As CCoupledReinforcedResponse, concrete As CCoupledConcreteResponse, reader As ICoupledPointResponse
    Dim candidate(1 To 6) As Double, center(1 To 6) As Double, tangent(1 To 6, 1 To 6) As Double, stress(1 To 6) As Double
    Dim covariance(1 To 6, 1 To 6) As Double, materialGradient(1 To 6) As Double
    Dim transfer() As Double, mapped() As Double, stressWeight(1 To 6) As Double, concreteWeight(1 To 6) As Double
    Dim slope(1 To 6) As Double, globalRow() As Double, weakEnvelope() As Double
    Dim phaseWeight As Double, phaseCoefficient As Double, phaseValue As Double, reference As Double, part As Double
    Dim sumPrice As Double, weightedResidual As Double, magnitude As Double
    Dim price As Double, envelope As Double, steelEnvelope As Double, shift As Double, support As Double, value As Double, maximumStress As Double
    Dim beta(1 To 6) As Long, positive(1 To 6) As Long, index As Long, first As Long, last As Long
    beta(1) = 1: beta(2) = 2: beta(3) = 4: beta(4) = 3: beta(5) = 6: beta(6) = 8
    positive(1) = 1: positive(2) = 2: positive(3) = 5: positive(4) = 3: positive(5) = 7: positive(6) = 9
    ReDim mapped(1 To free, 1 To 6), globalRow(1 To free), weakEnvelope(1 To weak)
    phaseCoefficient = weights(rows) * mReferenceModulus * material.LimitValue / tolerance
    For station = -1 To 1
        Set response = ReinforcedResponseAtStation(station)
        If response Is Nothing Then Exit Function
        Set reader = response: Set concrete = response.OutputConcrete
        If concrete Is Nothing Then Exit Function
        position = station * SPATIAL_HALF_STEP
        For point = 1 To mPointCount
            If point Mod 32 = 0 And WallTimeExpired Then Exit Function
            mSection.Point point, centroidX, centroidY, weight
            If weight <> 0# Or (point = material.Point And station = material.Side) Then
                mSection.PointStrainAtStation point, field, position, candidate
                mSection.PointStrainAtStation point, anchor, position, center
                If reader.EvaluatePoint(point, candidate, stress, tangent, ctmRefinedBranchConsistent, False) <> sfcNone Then Exit Function
                mSection.CopyTerminalStressTransfer point, station, SPATIAL_HALF_STEP, tolerance, transfer
                For i = 1 To 6
                    value = 0#
                    For row = 1 To rows - 1: value = value + transfer(i, row) * weights(row): Next row
                    stressWeight(i) = value
                    If point <= mSection.ConcretePointCount Then concreteWeight(i) = value Else concreteWeight(i) = -value
                Next i
                phaseWeight = 0#: phaseValue = 0#
                If point = material.Point And station = material.Side Then
                    phaseWeight = phaseCoefficient
                    If Not response.TryReadASDCompressionDrive(point, candidate, phaseValue, materialGradient) Then Exit Function
                End If
                reference = -phaseWeight * phaseValue / material.LimitValue
                For i = 1 To 6
                    value = phaseWeight * materialGradient(i) / material.LimitValue
                    For j = 1 To 6: value = value + tangent(j, i) * stressWeight(j): Next j
                    slope(i) = -value
                    reference = reference + slope(i) * (center(i) - candidate(i)) - stressWeight(i) * stress(i)
                Next i
                index = 9 * (point - 1)
                For i = 1 To 6
                    first = index + beta(i): last = index + positive(i)
                    For column = 1 To free
                        value = 0#
                        For j = 1 To weak
                            part = kinematics(j, first)
                            part = part + 0.5 * (1# + station) * (kinematics(j, last) - part)
                            value = value + physical(j, column) * part
                        Next j
                        mapped(column, i) = value
                        globalRow(column) = globalRow(column) - slope(i) * value
                    Next column
                Next i
                For i = 1 To 6
                    For j = i To 6
                        value = 0#
                        For column = 1 To free: value = value + mapped(column, i) * mapped(column, j): Next column
                        covariance(i, j) = value: covariance(j, i) = value
                    Next j
                Next i
                If Not concrete.TryCompressionIntervalPrice(point, center, material.LimitValue, covariance, concreteWeight, _
                        slope, reference, phaseWeight, price, envelope) Then Exit Function
                If point > mSection.ConcretePointCount Then
                    price = price + response.ReadSteelIntervalPrice(point, center, covariance, stressWeight, steelEnvelope)
                    envelope = envelope + steelEnvelope
                End If
                sumPrice = sumPrice + price
                maximumStress = 0#
                For i = 1 To 6: maximumStress = GeomMax(maximumStress, Abs(stress(i))): Next i
                For row = 1 To weak
                    value = 0#
                    For i = 1 To 6: value = value + Abs(transfer(i, row)): Next i
                    weakEnvelope(row) = weakEnvelope(row) + value * (envelope + maximumStress)
                Next row
            End If
        Next point
    Next station
    Dim x() As Double, forceMagnitude As Double, errorReaction As Double, actualGain As Double, forceWidth As Double
    Dim gain As Double, forceSlope As Double, currentForce() As Double, eqDirection() As Double
    Dim area As Double, length As Double, rowScale As Double, absoluteRange As Double, proportional As Boolean
    ReadCompressionIntervalCoordinates field, anchor, physical, radius, x
    For i = 1 To free: shift = shift + globalRow(i) * x(i): support = support + globalRow(i) ^ 2: Next i
    For row = 1 To rows - 1
        forceMagnitude = forceMagnitude + Abs(weights(row))
        weightedResidual = weightedResidual - weights(row) * residual(row)
    Next row
    ReDim currentForce(1 To weak), eqDirection(1 To weak)
    For row = 1 To weak
        currentForce(row) = mBaseEquations(row) + factor * mDirectionEquations(row)
        eqDirection(row) = mDirectionEquations(row)
        actualGain = actualGain - weights(row) * mDirectionEquations(row) / tolerance
    Next row
    proportional = (StressScale(mBaseEquations) = 0#)
    mSection.CopyResultantResidualScales area, length
    For i = 1 To COMPONENT_COUNT
        rowScale = area * tolerance
        If i >= 2 And i <= 4 Then rowScale = rowScale * length
        actualGain = actualGain - weights(weak + i) * mLoadDirection(i) / rowScale
    Next i
    forceWidth = (absolute + relative * StressScale(currentForce)) / tolerance
    forceSlope = relative * StressScale(eqDirection) / tolerance
    gain = polarity * actualGain - forceSlope * forceMagnitude
    If proportional Then gain = polarity * (actualGain - forceSlope * forceMagnitude)
    If gain < 0.5 Then Exit Function
    absoluteRange = GeomMax(factor, Abs(maximum - factor))
    For row = 1 To weak
        weakEnvelope(row) = weakEnvelope(row) + Abs(residual(row)) + forceWidth + _
                            absoluteRange * (forceSlope + Abs(mDirectionEquations(row) / tolerance))
    Next row
    If Not TryBoundCompressionIntervalReactions(linear, weights, weakEnvelope, errorReaction) Then Exit Function
    magnitude = weightedResidual + forceWidth * forceMagnitude + GeomMax(0#, weights(rows) * upperPhase) _
              - shift + Sqr(support) - sumPrice + errorReaction
    bound = magnitude / (factor * gain)
    TryCompressionIntervalPrice = IsFiniteDouble(bound) And bound >= 0#
End Function

' Оценивает остаточный вклад свободных реакций после округления сопряжённых весов.
Private Function TryBoundCompressionIntervalReactions(ByRef linear() As Double, ByRef weight() As Double, _
        ByRef weakEnvelope() As Double, ByRef bound As Double) As Boolean
    Dim weak As Long, i As Long, j As Long, row As Long, value As Double
    Dim b() As Double, unit(1 To GAUGE_COUNT) As Double, inverseRow() As Double, remainder As Double
    Dim space As New CCoupledNullSpace, envelope As Double, coefficient As Double, sumEnvelope As Double, sumCoeff As Double
    weak = UBound(weakEnvelope)
    ReDim b(1 To GAUGE_COUNT, 1 To weak)
    For j = 1 To GAUGE_COUNT
        coefficient = 0#
        For row = 1 To weak
            b(j, row) = linear(j + 1, row)
            coefficient = coefficient + b(j, row) * weight(row)
        Next row
        sumCoeff = sumCoeff + coefficient * coefficient
    Next j
    If Not space.Prepare(b, weak, GAUGE_COUNT) Then Exit Function
    For j = 1 To GAUGE_COUNT
        unit(j) = 1#: space.SolveTranspose unit, inverseRow: unit(j) = 0#
        envelope = 0#
        For row = 1 To weak: envelope = envelope + Abs(inverseRow(row)) * weakEnvelope(row): Next row
        sumEnvelope = sumEnvelope + envelope * envelope
        For i = 1 To GAUGE_COUNT
            value = 0#
            For row = 1 To weak: value = value + b(i, row) * inverseRow(row): Next row
            If i = j Then value = value - 1#
            remainder = remainder + value * value
        Next i
    Next j
    remainder = Sqr(remainder)
    If remainder > 0.01 Then Exit Function
    bound = Sqr(sumCoeff * sumEnvelope) / (1# - remainder) + 0.000000001
    TryBoundCompressionIntervalReactions = IsFiniteDouble(bound)
End Function


Private Function TryPrepareCompressionIntervalRows(ByVal material As CCoupledFieldMaterialControl, ByVal previousLambda As Double, _
        ByVal radius As Double, ByVal absolute As Double, ByVal relative As Double, ByRef tolerance As Double, _
        ByRef mechanical() As Double, ByRef linear() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef center() As Double) As Boolean
    Dim augmented() As Double, reduced() As Double, scales() As Double, reference() As Double
    Dim projection() As Double, gradient() As Double, fieldBasis As New CCoupledMinimaxBasis
    Dim weak As Long, free As Long, rows As Long, last As Long, i As Long, j As Long, k As Long
    weak = mGaugeStart - 1: free = weak - GAUGE_COUNT: last = mDegreeCount + 1
    rows = weak + COMPONENT_COUNT + 1
    If free <= 0 Or WallTimeExpired Then Exit Function
    ReDim reference(1 To weak), scales(1 To weak)
    For i = 1 To weak
        reference(i) = mBaseEquations(i) + previousLambda * mDirectionEquations(i)
        scales(i) = 1#
    Next i
    tolerance = absolute + relative * StressScale(reference)
    If tolerance <= 0# Then Exit Function
    If Not Evaluate(mCandidate, True, True, recordTrial:=False, consistentBranch:=mConsistentControl, _
            refinedBranch:=(mEnvelopeControl Or mRefinedControlTangent)) Then Exit Function
    BuildControlledMatrix augmented, last, mCandidate
    Dim activeConstraint As ICoupledFieldConstraint
    Set activeConstraint = material
    activeConstraint.CopyGradient mCandidate, gradient
    For i = 1 To weak: augmented(i, last) = gradient(i) * mReferenceModulus: Next i
    For i = weak + 1 To last: augmented(i, last) = 0#: Next i
    PrepareSpatialArcMetric
    If Not fieldBasis.Prepare(weak, GAUGE_COUNT, augmented, mSpatialArcMetric, scales) Then Exit Function
    fieldBasis.Reduce augmented, radius, reduced
    mSection.CopyResultantResidualProjection projection
    Dim area As Double, length As Double, result As Double, projected As Double, factor As Double
    mSection.CopyResultantResidualScales area, length
    If area <= 0# Or length <= 0# Then Exit Function
    ReDim mechanical(1 To free, 1 To rows), linear(1 To GAUGE_COUNT + 1, 1 To rows)
    ReDim residual(1 To rows), widths(1 To rows), center(1 To rows)
    For i = 1 To weak
        residual(i) = mResidual(i) / tolerance
        For j = 1 To free: mechanical(j, i) = reduced(j, i) / tolerance: Next j
        linear(1, i) = reduced(UBound(reduced, 1), i) / tolerance
        For j = 1 To GAUGE_COUNT: linear(j + 1, i) = reduced(free + j, i) / tolerance: Next j
    Next i
    For k = 1 To COMPONENT_COUNT
        i = weak + k: projected = 0#
        For j = 1 To weak
            factor = projection(j, k)
            If factor <> 0# Then
                projected = projected + factor * residual(j)
                Dim column As Long
                For column = 1 To free: mechanical(column, i) = mechanical(column, i) + factor * mechanical(column, j): Next column
                For column = 1 To GAUGE_COUNT + 1: linear(column, i) = linear(column, i) + factor * linear(column, j): Next column
            End If
        Next j
        result = (mTrialResultants(k) - (mBaseLoad(k) + mTrialLambda * mLoadDirection(k))) / (area * tolerance)
        If k >= 2 And k <= 4 Then result = result / length
        If Abs(projected - result) > 0.001 Then Exit Function
        residual(i) = result
    Next k
    For i = 1 To rows - 1
        widths(i) = 1#: center(i) = -residual(i)
    Next i
    For j = 1 To free: mechanical(j, rows) = reduced(j, last) / tolerance: Next j
    center(rows) = 0.5 * (material.LimitValue - material.ValueAt(mCandidate)) * mReferenceModulus / tolerance
    If center(rows) < 0# Then Exit Function
    widths(rows) = center(rows)
    TryPrepareCompressionIntervalRows = True
End Function

Private Sub ReadCompressionIntervalCoordinates(ByRef base() As Double, ByRef field() As Double, _
        ByRef projection() As Double, ByVal radius As Double, ByRef reduced() As Double)
    Dim induced() As Double, value As Double, dofs As Long, i As Long, j As Long
    dofs = mGaugeStart - 1
    ReDim induced(1 To dofs), reduced(1 To UBound(projection, 2) - 1)
    For j = 1 To dofs
        value = (field(j) - base(j)) / (radius * radius)
        For i = 1 To dofs: induced(i) = induced(i) + mSpatialArcMetric(j, i) * value: Next i
    Next j
    For j = 1 To UBound(reduced)
        For i = 1 To dofs: reduced(j) = reduced(j) + projection(i, j) * induced(i): Next i
    Next j
End Sub

' Готовит промежуточную фазу перед пределом. Принятие остаётся в продолжении поля.
Friend Function TryCompressionTerminalBridge(ByRef offset() As Double, ByRef direction() As Double, _
        ByRef coarse() As Double, ByVal prior As Double, ByVal coarseLoad As Double, _
        ByVal point As Long, ByVal station As Long, ByVal absolute As Double, ByVal relative As Double, _
        ByRef bridge() As Double, ByRef bridgeLoad As Double, ByRef hint() As Double, ByRef hintLoad As Double, _
        ByVal target As Double, ByRef referenceRadius As Double) As Boolean
    If mWallBudget Is Nothing Or WallTimeExpired Then Exit Function
    Dim material As CCoupledFieldMaterialControl, seed As Variant, anchor() As Double, motion() As Double
    Dim projection() As Double, coordinate As Double, span As Double, actual() As Double, load(1 To COMPONENT_COUNT) As Double
    Dim i As Long, coarseUse As Double, targetUse As Double, nearUse As Double, anchorUse As Double, fraction As Double
    seed = coarse
    Set material = CreateFieldMaterialControl(point, station, cplConcreteCompression, seed)
    If material Is Nothing Then Exit Function
    CopyAccepted anchor
    If Not material.TryValueAt(coarse, coarseUse) Or Not material.TryValueAt(anchor, anchorUse) Then Exit Function
    coarseUse = coarseUse / material.LimitValue
    anchorUse = anchorUse / material.LimitValue
    If anchorUse >= coarseUse Or coarseUse >= target Then Exit Function
    referenceRadius = SpatialFieldDistance(anchor, coarse)
    If referenceRadius <= 0# Then Exit Function
    motion = coarse
    For i = 1 To UBound(motion): motion(i) = coarse(i) - anchor(i): Next i
    If Not SelectSpatialDirectionControl(anchor, coarse, motion, projection, coordinate, span) Then Exit Function
    Dim parent As CCoupledWallBudget, budget As New CCoupledWallBudget, stamp As Long, guess As Double
    Set parent = mWallBudget: stamp = AcceptedRevision
    budget.Initialize 9#, parent
    SetWallBudget budget
    On Error GoTo Failed
    material.SetTarget target * material.LimitValue
    motion = coarse: DiscardStep
    If Not TryGuidedEquilibrium(offset, direction, projection, coordinate, coarseLoad, hintLoad, motion, _
            referenceRadius, absolute, relative, 48, constraint:=material, refinedControl:=True, _
            acceptedFieldRadius:=2# * referenceRadius, acceptedLambda:=prior, rectangularFieldCorrection:=True, _
            trustOnlyCalls:=72, exactMaterialPhase:=True) Then GoTo RestoreCoarse
    CopyTrial hint, actual
    If Not IsLocalCompressionStep(anchor, coarse, hint, point, station, target, 2# * referenceRadius) Then GoTo RestoreCoarse
    If SpatialFieldDistance(coarse, hint) > referenceRadius Then GoTo RestoreCoarse
    If Not material.TryValueAt(hint, nearUse) Then GoTo RestoreCoarse
    nearUse = nearUse / material.LimitValue
    targetUse = nearUse - 0.125 * (nearUse - coarseUse)
    fraction = (nearUse - targetUse) / (nearUse - anchorUse)
    motion = hint
    For i = 1 To UBound(motion): motion(i) = hint(i) + fraction * (anchor(i) - hint(i)): Next i
    guess = hintLoad + fraction * (prior - hintLoad)
    material.SetTarget targetUse * material.LimitValue
    DiscardStep
    If Not TryGuidedEquilibrium(offset, direction, projection, coordinate, guess, bridgeLoad, motion, _
            referenceRadius, absolute, relative, 48, constraint:=material, refinedControl:=True, _
            acceptedFieldRadius:=2# * referenceRadius, acceptedLambda:=prior, rectangularFieldCorrection:=True, _
            trustOnlyCalls:=72, exactMaterialPhase:=True) Then GoTo RestoreCoarse
    CopyTrial bridge, actual
    If Not IsLocalCompressionStep(anchor, coarse, bridge, point, station, targetUse, 2# * referenceRadius) Then GoTo RestoreCoarse
    If SpatialFieldDistance(coarse, bridge) > referenceRadius Then GoTo RestoreCoarse
    If AcceptedRevision <> stamp Then Err.Raise 5, "CCoupledNewtonSolver", "Материальная поправка изменила принятую историю."
    SetWallBudget parent
    TryCompressionTerminalBridge = True
    Exit Function
RestoreCoarse:
    SetWallBudget parent
    If parent.IsExpired Then Exit Function
    DiscardStep
    For i = 1 To COMPONENT_COUNT: load(i) = offset(i) + coarseLoad * direction(i): Next i
    If Not TryCheckForceField(load, coarse, absolute, relative) Then Err.Raise 5, "CCoupledNewtonSolver", "Не восстановлено исходное равновесие."
    Exit Function
Failed:
    Dim number As Long, origin As String, description As String
    number = Err.Number: origin = Err.Source: description = Err.Description
    If number = vbObjectError + 1874 And budget.IsExpired Then Resume RestoreCoarse
    SetWallBudget parent
    Err.Raise number, origin, description
End Function

' Решает короткое продолжение после фактического принятия промежуточного поля.
Friend Function TryCompressionTerminalStep(ByRef offset() As Double, ByRef direction() As Double, _
        ByRef past() As Double, ByRef anchor() As Double, ByVal pastLoad As Double, ByVal prior As Double, _
        ByRef hint() As Double, ByVal hintLoad As Double, ByVal radius As Double, _
        ByVal point As Long, ByVal station As Long, ByVal absolute As Double, ByVal relative As Double, _
        ByVal target As Double, ByRef field() As Double, ByRef factor As Double) As Boolean
    If mWallBudget Is Nothing Or WallTimeExpired Then Exit Function
    Dim material As CCoupledFieldMaterialControl, materialSeed As Variant, prediction() As Double, motion() As Double
    materialSeed = anchor
    Set material = CreateFieldMaterialControl(point, station, cplConcreteCompression, materialSeed)
    If material Is Nothing Then Exit Function
    Dim materialValue As Double
    If Not material.TryValueAt(anchor, materialValue) Then Exit Function
    If materialValue >= target * material.LimitValue Then Exit Function
    Dim projection() As Double, coordinate As Double, span As Double, distance As Double
    Dim i As Long, guess As Double, actual() As Double, portion As Double, stamp As Long
    motion = anchor
    For i = 1 To UBound(motion): motion(i) = anchor(i) - past(i): Next i
    If Not SelectSpatialDirectionControl(past, anchor, motion, projection, coordinate, span) Then Exit Function
    If radius <= 0# Then Exit Function
    material.SetTarget target * material.LimitValue
    Dim parent As CCoupledWallBudget, budget As New CCoupledWallBudget
    Set parent = mWallBudget: stamp = AcceptedRevision
    budget.Initialize 10#, parent
    SetWallBudget budget
    On Error GoTo Failed
    Dim trialMode As Long
    For trialMode = 1 To 2
        If budget.IsExpired Then Exit For
        prediction = anchor
        If trialMode = 1 Then
            portion = (0.65 * radius) / span
            For i = 1 To UBound(prediction): prediction(i) = anchor(i) + portion * motion(i): Next i
            guess = prior + portion * (prior - pastLoad)
        Else
            distance = SpatialFieldDistance(anchor, hint)
            If distance <= 0# Then Exit For
            portion = GeomMin(1#, 0.85 * radius / distance)
            For i = 1 To UBound(prediction): prediction(i) = anchor(i) + portion * (hint(i) - anchor(i)): Next i
            guess = prior + portion * (hintLoad - prior)
        End If
        DiscardStep
        If TryGuidedEquilibrium(offset, direction, projection, coordinate, guess, factor, prediction, _
                radius, absolute, relative, 48, constraint:=material, refinedControl:=True, _
                acceptedFieldRadius:=radius, acceptedLambda:=prior, rectangularFieldCorrection:=True, _
                trustOnlyCalls:=72, exactMaterialPhase:=True) Then
            CopyTrial field, actual
            If IsLocalCompressionStep(past, anchor, field, point, station, target, radius, True) Then
                TryCompressionTerminalStep = True
                GoTo Finished
            End If
        End If
    Next trialMode
    DiscardStep
Finished:
    If AcceptedRevision <> stamp Then Err.Raise 5, "CCoupledNewtonSolver", "Короткая проба изменила принятую историю."
    SetWallBudget parent
    Exit Function
Failed:
    Dim number As Long, origin As String, description As String
    number = Err.Number: origin = Err.Source: description = Err.Description
    If number = vbObjectError + 1874 And budget.IsExpired Then
        DiscardStep
        Resume Finished
    End If
    SetWallBudget parent
    Err.Raise number, origin, description
End Function

' Проверяет материал и направление хода в общей физической метрике.
Private Function IsLocalCompressionStep(ByRef past() As Double, ByRef anchor() As Double, _
        ByRef field() As Double, ByVal point As Long, ByVal station As Long, ByVal target As Double, ByVal radius As Double, _
        Optional ByVal radiusFromAnchor As Boolean = False) As Boolean
    Dim advance As Double, extent As Double, length As Double, use As Double, checkPoint As Long, checkStation As Long
    Dim kind As ECoupledPhysicalLimitKind
    use = GoverningMaterialUse(False, checkPoint, kind, criticalStation:=checkStation)
    If kind <> cplConcreteCompression Or checkPoint <> point Or checkStation <> station Or use > 1# Then Exit Function
    If Abs(use - target) > GeomMin(0.0000002, 0.2 * (1# - target)) Then Exit Function
    SpatialIncrementAdvances past, anchor, field, advance, extent
    If radiusFromAnchor Then
        length = SpatialFieldDistance(anchor, field)
    Else
        length = SpatialFieldDistance(past, field)
        advance = advance + extent
    End If
    IsLocalCompressionStep = (extent > 0# And length > 0# And length <= radius And advance >= 0.5 * length)
End Function
