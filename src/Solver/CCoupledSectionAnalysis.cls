Attribute VB_Name = "CCoupledSectionAnalysis"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' ==========================================================================
' Связанное НДС для пакета сочетаний одного сечения
' ==========================================================================
' Подготавливает геометрические операторы один раз на запуск. Материальные
' параметры берутся из выбранного набора характеристик и явной калибровки.
' Каждое сочетание начинает нагружение с нулевой материальной историей.

Private Const INITIAL_STEPS As Long = 4
Private Const STEP_ATTEMPTS As Long = 64
Private Const STRESS_TOLERANCE As Double = 0.0001 ' Нормированная невязка равновесия, МПа.
Private Const RELATIVE_TOLERANCE As Double = 0.001
Private Const JOINT_HANDOFF_DROP_PERCENT As Double = 5# ' Внутренняя контрольная точка полной траектории.
Private Const STEEL_TAIL_START_USE As Double = 0.9 ' Доля физического предела для передачи позднего участка в совместную дугу.

' Снимок цели существует в пределах одного парного вызова. Решатель и история остаются локальными.
Private Type TTargetSnapshot
    Requested As Boolean
    Meta As CResultMeta
    State As CSectionStateResult
    Trace As CCoupledLoadTrace
    Resultants() As Double
    Seconds As Double
End Type
Private mTargetSnapshot As TTargetSnapshot
Private mOnDesignRamp As Boolean ' До смены направления все шесть компонент масштабируются одним множителем.

Private mSection As CSectionModel, mTransverse As CTransverseRebarLayout
Private mProvider As CMaterialModelProvider, mOperators As CCoupledElasticState
Private mFlatAssemblyKernel As CCoupledFlatAssemblyKernel
Private mRevision As Long, mProviderRevision As Long, mMaxIterations As Long
Private mPoisson As Double, mGt As Double, mGc As Double, mLength As Double
Private mYieldRatio As Double, mPeakStrain As Double, mSteelClass As String
Private mEb As Double, mCenterX As Double, mCenterY As Double
Private mSupplementarySteel As Object, mSteelReferences As Object ' Модели по набору характеристик, ссылки применённых классов.
Private mSteelCache As Object, mOperatorCache As Object ' Неизменяемые модели и операторы по точному набору характеристик в пределах запуска.
Private mContourPlan As CCoupledContourQuadrature ' Отдельный неизменяемый план фиксированного ASD, общий для профилей.
Private mPrepareUserContourPlan As Boolean
Private mDiagramCache As Object ' Точки фактических диаграмм для публикации одного набора характеристик.
Private mConcreteLimits As CCoupledASDStrainLimits
Private mASDFlow As CCoupledASDFlow ' Необязательный неизменяемый закон по явно подготовленным таблицам.
Private mCalibratedASD As Boolean, mASDFlowCache As Object ' Табличные законы разных наборов характеристик одного запуска не разделяют историю.
Private mAutomaticIntegration As Boolean, mAutomaticActive As Boolean, mAutomaticMaximumSeconds As Double
Private mUserForcePointTarget As Long
Private Const COMBINATION_MAXIMUM_SECONDS As Double = 600#
Private mCombinationBudget As CCoupledWallBudget
Private mAutomaticBudget As CCoupledWallBudget, mAutomaticObserver As CCoupledQuadratureProgress
Private mCapacityBudget As CCoupledWallBudget, mCapacityStopAfterPeak As Boolean, mCapacityPeakDropPercent As Double
Private mCapacityActiveBranch As CCoupledLoadContinuation, mCapacityPolicy As CCoupledSearchAccuracy, mCapacityFullSeconds As Double
Private Const CAPACITY_GUIDE_TIME_SHARE As Double = 0.43 ' Оставляет больше половины общего срока целевой квадратуре.
Private mBuildingAdaptiveGuide As Boolean
Private mBuildingQuadratureGuide As Boolean, mFollowingQuadratureGuide As Boolean
Private Const CAPACITY_GUIDE_READY As Long = vbObjectError + 1879
Private Const CAPACITY_GUIDE_READY_SOURCE As String = "CCoupledSectionAnalysis.GuideReady"
Private mCompletedGuideFields As Collection, mCompletedGuideTrace As CCoupledLoadTrace
Private mShortRecoveredTurn As Boolean ' Короткий шаг относится к одному независимому повтору после отказа.
Private mRefinedPeakProducer As CCoupledNewtonSolver ' Принятый снимок пика после подтверждения всей правой ветви.
Private mAutomaticGuide As CCoupledIntegrationGuide, mAutomaticPath As CLoadPathVector
Private mAutomaticLastFields As Collection, mAutomaticLastTrace As CCoupledLoadTrace
Private mAutomaticReachedLambda As Double, mAutomaticReachedTrace As CCoupledLoadTrace
Private mAutomaticRebuilds As Long, mAutomaticChecks As Long, mAutomaticRatio As Double, mAutomaticVerified As Boolean
Private mAutomaticControlSeconds As Double, mAutomaticRecordedSeconds As Double, mAutomaticRecordedChecks As Long
Private mAutomaticStartedAt As Double, mAutomaticStartedChecks As Long, mAutomaticRecordedStartedChecks As Long
Private mAutomaticDeferredAmplitude As Double
Private mAutomaticFieldPrediction As Boolean, mAutomaticWarmUses As Long
Private mAutomaticFieldPredictor As CCoupledFieldPredictor
Private mAutomaticExternal As ICoupledContinuationProgress
Private mDiscretization As CCoupledDiscretization ' Общая неизменяемая точность всех сочетаний одного запуска.
Private mTestCapturePeak As Boolean
Private mTestArcProbeRecords As Collection ' ДЛЯ ТЕСТОВ: запись численных проб без изменения рабочих параметров.

' Принимает калибровку в мм, МПа и Н/мм, а размеры деформаций в долях единицы.
' Геометрия и диаграммы остаются неизменными между строками текущего пакета.
Friend Sub Initialize(ByVal section As CSectionModel, ByVal transverse As CTransverseRebarLayout, _
        ByVal provider As CMaterialModelProvider, ByVal poisson As Double, ByVal gt As Double, ByVal gc As Double, _
        ByVal localizationLength As Double, ByVal yieldRatio As Double, ByVal peakStrain As Double, _
        ByVal steelClass As String, ByVal maxIterations As Long, Optional ByVal supplementarySteel As Object = Nothing, _
        Optional ByVal asdFlow As CCoupledASDFlow = Nothing, Optional ByVal discretization As CCoupledDiscretization = Nothing, _
        Optional ByVal concreteLaw As String = "CDP", Optional ByVal concreteLimits As CCoupledASDStrainLimits = Nothing, _
        Optional ByVal automaticIntegration As Boolean = False, Optional ByVal automaticMaximumSeconds As Double = COMBINATION_MAXIMUM_SECONDS, _
        Optional ByVal automaticFieldPrediction As Boolean = False, Optional ByVal flatAssemblyKernel As CCoupledFlatAssemblyKernel = Nothing)
    mUserForcePointTarget = 0: Set mContourPlan = Nothing: mPrepareUserContourPlan = False
    mBuildingQuadratureGuide = False: mFollowingQuadratureGuide = False
    Set mTestArcProbeRecords = Nothing: mTestCapturePeak = False
    mAutomaticFieldPrediction = automaticFieldPrediction
    mAutomaticIntegration = automaticIntegration: mAutomaticMaximumSeconds = automaticMaximumSeconds
    If automaticMaximumSeconds <= 0# Or automaticMaximumSeconds >= 86400# Then Err.Raise 5, "CCoupledSectionAnalysis", "Предел времени автоматического расчёта должен быть положительным и меньше суток."
    concreteLaw = UCase$(Trim$(concreteLaw))
    If concreteLaw <> "CDP" And concreteLaw <> "ASD" Then Err.Raise 5, "CCoupledSectionAnalysis", "Выберите закон пространственного бетона CDP или ASD."
    If section Is Nothing Or transverse Is Nothing Or provider Is Nothing Then _
        Err.Raise 5, "CCoupledSectionAnalysis", "Передайте сечение, поперечное армирование и параметры материалов."
    If Not transverse.IsSpecified Then _
        Err.Raise 5, "CCoupledSectionAnalysis", "В блоке Transverse задайте поперечную арматуру или выберите «Нет»."
    If poisson < 0# Or poisson >= 0.5 Or maxIterations < 1 Then _
        Err.Raise 5, "CCoupledSectionAnalysis", "Проверьте коэффициент Пуассона и число итераций связанного расчёта."
    If asdFlow Is Nothing Then
        If gt <= 0# Or gc <= 0# Or localizationLength <= 0# Or yieldRatio <= 0# Or yieldRatio >= 1# Or peakStrain <= 0# Then _
            Err.Raise 5, "CCoupledSectionAnalysis", "Проверьте энергии, характерную длину и параметры пика бетона."
    ElseIf asdFlow.modulus <= 0# Or asdFlow.poisson <> poisson Then
        Err.Raise 5, "CCoupledSectionAnalysis", "Упругие параметры подготовленного спектрального закона не согласованы с расчётом."
    End If
    Set mSection = section: Set mTransverse = transverse: Set mProvider = provider
    Set mFlatAssemblyKernel = flatAssemblyKernel
    mRevision = section.revision: mProviderRevision = provider.revision
    mPoisson = poisson: mGt = gt: mGc = gc: mLength = localizationLength
    mYieldRatio = yieldRatio: mPeakStrain = peakStrain
    mSteelClass = Trim$(steelClass): mMaxIterations = maxIterations
    Set mSupplementarySteel = supplementarySteel
    Set mASDFlow = asdFlow: Set mConcreteLimits = concreteLimits
    mCalibratedASD = (concreteLaw = "ASD" And asdFlow Is Nothing)
    Set mASDFlowCache = CreateObject("Scripting.Dictionary")
    If discretization Is Nothing Then
        Set discretization = New CCoupledDiscretization
        discretization.Initialize 1, 1, 5
    ElseIf Not discretization.IsReady Then
        Err.Raise 5, "CCoupledSectionAnalysis", "Подготовьте дискретизацию пространственного поля перед расчётом."
    End If
    Set mDiscretization = discretization
    Set mSteelCache = CreateObject("Scripting.Dictionary")
    Set mOperatorCache = CreateObject("Scripting.Dictionary")
    Set mDiagramCache = CreateObject("Scripting.Dictionary")
    Set mSteelReferences = CreateObject("Scripting.Dictionary"): mSteelReferences.CompareMode = vbTextCompare
    Dim i As Long
    For i = 1 To section.rebarCount
        RegisterSteelClass section.RebarSteelClassForMaterial(i, mSteelClass), "rngNDMSectionGeometry, стержень " & section.RebarID(i)
    Next i
    For i = 1 To transverse.count
        RegisterSteelClass transverse.steelClass(i), transverse.sourceReference(i)
    Next i
    Set mOperators = Nothing
    Dim area As Double
    section.ConcreteMeshCentroid mCenterX, mCenterY, area
End Sub

' Число различных применённых классов для предварительной проверки таблиц.
Friend Property Get SteelClassCount() As Long
    SteelClassCount = mSteelReferences.count
End Property

' Передаёт неизменяемые пути подготовленных групп для вывода принятого НДС.
Friend Property Get TransverseLayout() As CTransverseRebarLayout
    Set TransverseLayout = mTransverse
End Property

' Решает в выбранной точке траектории и возвращает только подтверждённое
' состояние заданных усилий. Численный отказ не публикует итоги промежуточной ступени.
Private Function SolveTargetFixed(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByRef field() As Double, ByRef resultants() As Double, _
        Optional ByVal captureFields As Boolean = False, Optional ByRef acceptedState As CSectionStateResult = Nothing, _
        Optional ByRef acceptedTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing) As CResultMeta
    Erase field: Erase resultants
    Set acceptedState = Nothing
    Set acceptedTrace = Nothing
    Dim concrete As New CCoupledConcreteResponse, fc As Double, ft As Double
    Dim meta As CResultMeta, response As New CCoupledReinforcedResponse, models As Object
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Set SolveTargetFixed = meta: Exit Function

    Dim activeProgress As ICoupledContinuationProgress: Set activeProgress = AutomaticProgress(progress)
    Dim solver As CCoupledNewtonSolver, continuation As New CCoupledLoadContinuation, path As CLoadPathVector
    Dim descriptor As New CLoadPathDescriptor
    Dim sharedRamp As Boolean
    Set path = BuildPath(loads, loadPath)
    If mCalibratedASD And Not mAutomaticIntegration Then
        Set path = BuildPath(loads, descriptor.KeyForComponentMask(63))
        Dim offset() As Double, forces() As Double, i As Long
        path.Components offset, forces
        For i = 1 To 6
            If forces(i) <> 0# Then sharedRamp = True: Exit For
        Next i
    End If
    Set solver = CreateNewtonSolver(response, fc, ft, models, jointCheckpoint:=True)
    continuation.Initialize solver, path, INITIAL_STEPS, STEP_ATTEMPTS, mMaxIterations, _
        STRESS_TOLERANCE, RELATIVE_TOLERANCE, (captureFields Or mCalibratedASD Or Not activeProgress Is Nothing)
    If mAutomaticActive Then continuation.SetProgressObserver activeProgress
    Dim reached As Boolean, earlyField As CCoupledFieldContinuation
    If sharedRamp Then
        Const DIRECT_LAMBDA_TOLERANCE As Double = 0.0001
        Dim policy As New CCoupledSearchAccuracy
        policy.Initialize DIRECT_LAMBDA_TOLERANCE
        solver.EnableFullASDRecovery
        solver.EnableLocalPrincipalSeedRecovery
        FollowDesignRamp continuation, solver, response, path, policy, policy, mCombinationBudget, _
            1#, 2#, DIRECT_LAMBDA_TOLERANCE, mMaxIterations, activeProgress, earlyField
        reached = continuation.HasTargetCheckpoint
        If reached Then continuation.SelectPathAtTarget path
    Else
        reached = continuation.advance(1#, response)
        If Not reached And mCalibratedASD Then reached = continuation.TryRecoverDirectByDeformation(activeProgress)
    End If
    If reached Then
        Set meta = ReadTargetState(continuation, solver, path, spec, concrete, response, models, fc, ft, _
            field, resultants, captureFields, acceptedState)
    ElseIf Not earlyField Is Nothing Then
        Dim completed As Collection
        Set meta = DirectInterruption(earlyField, spec, path, policy)
        earlyField.CopyAccepted completed, acceptedTrace
        acceptedTrace.MeasureStrainPath solver, completed
        ReportAcceptedProgress activeProgress, completed, acceptedTrace, meta
        Set SolveTargetFixed = meta
        Exit Function
    Else
        Set meta = continuation.ResultMeta
        If sharedRamp Then meta.SetResult meta.InternalStatus, meta.ResultCode, rkDirectState, meta.ResultComment, meta.DiagnosticDetails
    End If
    Set acceptedTrace = continuation.SavedTrace
    If Not acceptedTrace Is Nothing Then acceptedTrace.MeasureStrainPath solver, continuation.AcceptedFields
    KeepAutomaticHistory continuation.AcceptedFields, acceptedTrace
    ReportAcceptedProgress activeProgress, continuation.AcceptedFields, acceptedTrace, meta
    Set SolveTargetFixed = meta
End Function

' Доводит все усилия до общей цели. После отказа силового шага продолжает принятую историю
' под управлением полем. Достижение единицы всегда проверяется отдельным равновесием по шести усилиям.
Private Sub FollowDesignRamp(ByVal branch As CCoupledLoadContinuation, ByVal solver As CCoupledNewtonSolver, _
        ByVal response As CCoupledReinforcedResponse, ByVal path As CLoadPathVector, _
        ByVal forcePolicy As CCoupledSearchAccuracy, ByVal fieldPolicy As CCoupledSearchAccuracy, _
        ByVal budget As CCoupledWallBudget, ByVal initial As Double, ByVal maximum As Double, _
        ByVal tolerance As Double, ByVal iterations As Long, ByVal progress As ICoupledContinuationProgress, _
        ByRef earlyField As CCoupledFieldContinuation)
    Set earlyField = Nothing
    branch.TraceMaterialLimit response, 0.25 * initial, GeomMin(maximum, GeomMax(2#, 2# * initial)), _
        tolerance, preferDeformationOnStall:=True, searchAccuracy:=forcePolicy, captureTarget:=True
    If branch.HasTargetCheckpoint Or branch.ResultMeta.InternalStatus <> rsNumericalFailure Then Exit Sub
    If Not branch.HasAcceptedVariableState Or branch.SavedFieldCount < 2 Or branch.HasMaterialBoundary Then Exit Sub
    Set earlyField = New CCoupledFieldContinuation
    earlyField.Initialize solver, path, fieldPolicy, budget, maximum, STRESS_TOLERANCE, _
        RELATIVE_TOLERANCE, iterations, progress, tryOrdinaryCorrection:=True
    earlyField.Follow branch.AcceptedFields, branch.SavedTrace, branch
    If branch.HasTargetCheckpoint Then Set earlyField = Nothing
End Sub

' Если цель не достигнута, только подтверждённый максимум с верхней оценкой ниже единицы означает отказ.
Private Function DirectInterruption(ByVal branch As CCoupledFieldContinuation, ByVal spec As CMaterialModelSpec, _
        ByVal path As CLoadPathVector, ByVal policy As CCoupledSearchAccuracy) As CResultMeta
    Dim meta As CResultMeta: Set meta = branch.ResultMeta
    Dim check As New CCoupledFieldPeakSearch, confirmed As Boolean, peak As Double, bound As Double
    Dim actual() As Double, verified As Boolean, fields As Collection, byDrop As Boolean
    check.Initialize Me, spec, path, policy, mCombinationBudget, mMaxIterations
    confirmed = check.Confirm(branch)
    If confirmed Then confirmed = check.CopyPeak(peak, actual, bound, verified, fields, byDrop)
    mCombinationBudget.RequireAvailable
    If confirmed And peak + bound < 1# Then
        meta.SetResult rsCheckFailed, rcPhysicalLimitExceeded, rkDirectState, _
            "Материальный предел достигнут до заданной нагрузки.", meta.DiagnosticDetails
    ElseIf confirmed Or meta.InternalStatus = rsSuccess Then
        meta.SetSolverFailure sfcNumericalFailure, rkDirectState, "Положение предела относительно заданной нагрузки не подтверждено.", True
    Else
        meta.SetResult meta.InternalStatus, meta.ResultCode, rkDirectState, meta.ResultComment, meta.DiagnosticDetails
    End If
    Set DirectInterruption = meta
End Function

' Публикует только принятое НДС. Состояние, статусы и контроль хомута едины для обоих вариантов запуска.
Private Function ReadTargetState(ByVal continuation As CCoupledLoadContinuation, ByVal solver As CCoupledNewtonSolver, _
        ByVal path As CLoadPathVector, ByVal spec As CMaterialModelSpec, ByVal concrete As CCoupledConcreteResponse, _
        ByVal response As CCoupledReinforcedResponse, ByVal models As Object, ByVal fc As Double, ByVal ft As Double, _
        ByRef field() As Double, ByRef resultants() As Double, ByVal captureFields As Boolean, _
        ByRef acceptedState As CSectionStateResult) As CResultMeta
    Dim meta As CResultMeta
    continuation.CopyAccepted field, resultants
    Set meta = continuation.ResultMeta
    Dim uncertain As ECoupledSteelUncertainty: uncertain = continuation.DirectSteelUncertainty
    Dim longitudinalMeta As CResultMeta, hoopMeta As CResultMeta
    Dim point As Long, side As Long, utilization As Double
    utilization = solver.AcceptedSteelControl(False, point, side)
    Set longitudinalMeta = DirectSteelCriterion(utilization, point, (uncertain And csuLongitudinal) <> 0, rcPhysicalLimitExceeded, side)
    utilization = solver.AcceptedSteelControl(True, point, side)
    Set hoopMeta = DirectSteelCriterion(utilization, point, (uncertain And csuTransverse) <> 0, rcTransverseStrainExceeded, side)
    If hoopMeta.InternalStatus = rsCheckFailed Then
        meta.SetResult rsCheckFailed, hoopMeta.ResultCode, rkDirectState, hoopMeta.resultComment, meta.diagnosticDetails
    ElseIf longitudinalMeta.InternalStatus = rsCheckFailed Then
        meta.SetResult rsCheckFailed, longitudinalMeta.ResultCode, rkDirectState, longitudinalMeta.resultComment, meta.diagnosticDetails
    ElseIf uncertain <> csuNone Then
        meta.SetResult rsNumericalFailure, rcCoupledSteelLimitUnresolved, rkDirectState, _
            "Равновесие по шести усилиям подтверждено. Сторона предела деформации арматуры численно не различима.", meta.diagnosticDetails
    Else
        meta.resultComment = "Связанное равновесие подтверждено по шести усилиям."
    End If

    If captureFields Then
        Dim target() As Double, warning As String
        path.TargetSix 1#, target
        Set acceptedState = CaptureAcceptedState(solver, sstStrengthState, spec, continuation.AcceptedFields, _
            concrete, response, models, target, resultants, fc, ft, meta, warning, transverseMeta:=hoopMeta)
        If Len(warning) > 0 Then AppendStateWarning meta, warning
    End If
    Set ReadTargetState = meta
End Function

' Ищет физический предел на независимой ветви, при необходимости управляя
' деформацией. Вектор относится к пользовательской точке приложения.
Private Function SolveCapacityFixed(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByVal initialLambda As Double, ByVal maximumLambda As Double, _
        ByVal LambdaTolerance As Double, ByVal maxIterations As Long, _
        Optional ByRef acceptedTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing, _
        Optional ByVal relativeLambdaTolerance As Double = 0#, _
        Optional ByVal startFromAcceptedPrincipalSeeds As Boolean = False, _
        Optional ByVal prepareJointArc As Boolean = False) As CCapacityResult
    Dim result As CCapacityResult, originalFields As Collection, governingLower As Double, unresolvedMaterial As Boolean
    Dim failedPrincipalDeparture As Boolean, provisionalPeakOutgrown As Boolean
    Dim normalizedDeparture As Boolean
    Set result = SolveCapacityAttempt(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, _
        acceptedTrace, progress, AcceptedFields:=originalFields, relativeLambdaTolerance:=relativeLambdaTolerance, _
        governingLower:=governingLower, unresolvedMaterial:=unresolvedMaterial, failedPrincipalDeparture:=failedPrincipalDeparture, _
        useAcceptedPrincipalSeeds:=startFromAcceptedPrincipalSeeds, directShearContinuation:=startFromAcceptedPrincipalSeeds, _
        prepareJointArc:=prepareJointArc, provisionalPeakOutgrown:=provisionalPeakOutgrown, _
        selectTargetDeparture:=True, normalizedDeparture:=normalizedDeparture)
    Set SolveCapacityFixed = result
    KeepAutomaticHistory originalFields, acceptedTrace
    If mOnDesignRamp Then
        result.AppendCoupledSearchDiagnostic "Остановка до заданного НДС. Масштабировались все шесть усилий."
        Exit Function
    End If
    If Not mCalibratedASD Or result.HasSteelLimitPoint Or result.HasUltimatePoint Then Exit Function
    If Not result.HasConfirmedLowerBound Then Exit Function
    Dim meta As CResultMeta: Set meta = result.ResultMeta
    If meta.InternalStatus <> rsNumericalFailure Then Exit Function
    Dim postTargetRetry As Boolean
    postTargetRetry = Not mAutomaticIntegration And Not prepareJointArc And maximumLambda > 1# And _
        Not mBuildingQuadratureGuide And Not mFollowingQuadratureGuide And Not provisionalPeakOutgrown
    If meta.ResultCode = rcLoadPathReturnedToZero Then
        ' В полном User проверяем также нормированный старт, если к нулю вернулся обычный.
        If Not normalizedDeparture And (Not postTargetRetry Or mCapacityStopAfterPeak) Then Exit Function
    ElseIf Not CapacityRetryCode(meta.ResultCode) Then
        Exit Function
    End If
    Dim repeated As CCapacityResult, repeatedTrace As CCoupledLoadTrace, repeatedFields As Collection
    Dim retryInitial As Double, retryTolerance As Double
    Dim retryRecoveredTurn As Boolean
    ' В User повторяем исходную историю до заданного НДС. Уменьшение шага касается только продолжения за единицей.
    If postTargetRetry Then
        governingLower = GeomMax(governingLower, result.ConfirmedLowerLambda)
    ElseIf Not provisionalPeakOutgrown And Not mCapacityStopAfterPeak And Not unresolvedMaterial And Not acceptedTrace Is Nothing Then
        Dim retryAccuracy As New CCoupledSearchAccuracy
        retryAccuracy.Initialize LambdaTolerance, relativeLambdaTolerance
        retryRecoveredTurn = acceptedTrace.HasRecoveredTurn(retryAccuracy, currentOnly:=False)
    End If
    ' Принятый прогноз знакового перехода проверяется первым; независимое начало используется при отказе выхода.
    Dim useAcceptedSeeds As Boolean: useAcceptedSeeds = Not postTargetRetry And Not provisionalPeakOutgrown And Not mCapacityStopAfterPeak And _
        Not unresolvedMaterial And Not retryRecoveredTurn
    Dim retryWithSmallerStart As Boolean: retryWithSmallerStart = useAcceptedSeeds And failedPrincipalDeparture
    Dim retryInterrupted As Boolean, retryDescription As String
    Dim physicalFieldRetry As Boolean, normalizeRetry As Boolean
RetryCapacity:
    retryInitial = initialLambda: retryTolerance = LambdaTolerance: retryInterrupted = False
    physicalFieldRetry = Not useAcceptedSeeds And Not provisionalPeakOutgrown And Not mCapacityStopAfterPeak And _
        Not mBuildingQuadratureGuide And Not mFollowingQuadratureGuide
    If Not postTargetRetry And Not useAcceptedSeeds And Not provisionalPeakOutgrown And Not physicalFieldRetry Then retryInitial = initialLambda / 10#
    If retryInitial <= 0# Or retryTolerance <= 0# Then
        result.AppendCoupledSearchDiagnostic "Уточняющий повтор ASD не выполнен: уменьшенный начальный шаг или допуск lambda не представим положительным Double."
        Exit Function
    End If
    If retryRecoveredTurn Or provisionalPeakOutgrown Then governingLower = GeomMax(governingLower, result.ConfirmedLowerLambda)
    normalizeRetry = Not useAcceptedSeeds And Not provisionalPeakOutgrown
    If postTargetRetry And normalizedDeparture Then normalizeRetry = False ' Независимый повтор использует другую исходящую секущую.
    On Error GoTo RetryFailed
    Set repeated = SolveCapacityAttempt(loads, loadPath, spec, retryInitial, maximumLambda, retryTolerance, maxIterations, _
        repeatedTrace, progress, normalizeRetry, repeatedFields, relativeLambdaTolerance, _
        useAcceptedPrincipalSeeds:=useAcceptedSeeds, shortRecoveredTurn:=retryRecoveredTurn)
    On Error GoTo 0
    GoTo FinishRetry
RetryFailed:
    Dim retryFailureNumber As Long, retryFailureSource As String, retryFailure As String
    retryFailureNumber = Err.number: retryFailureSource = Err.source: retryFailure = Err.description: Err.Clear
    On Error GoTo 0
    If retryFailureNumber <> vbObjectError + 1874 Or retryFailureSource <> "CCoupledWallBudget" Then _
        Err.Raise retryFailureNumber, retryFailureSource, retryFailure
    retryInterrupted = True
    Set repeated = InterruptedCapacity(loadPath, retryFailure, repeatedTrace, repeatedFields)
FinishRetry:
    mShortRecoveredTurn = False
    If provisionalPeakOutgrown Then
        retryDescription = "После превышения оценки раннего максимума выполнен штатный полный поиск от исходной нагрузки. "
    ElseIf postTargetRetry And Not normalizeRetry Then
        retryDescription = "Повтор ASD по исходной пропорциональной истории до единицы, далее силовое продолжение до штатной передачи полю. "
    ElseIf postTargetRetry Then
        retryDescription = "Повтор ASD по исходной пропорциональной истории до единицы, далее один нормированный шаг и продолжение по полю. "
    ElseIf useAcceptedSeeds Then
        retryDescription = "Повтор ASD с нулевой историей от исходной нагрузки. Начальное приближение знаковой границы берётся из принятого равновесия и найденного поля границы. "
    ElseIf physicalFieldRetry Then
        retryDescription = "Независимый повтор ASD с нулевой историей: поле продолжается после первого силового шага, ограниченного масштабом внешних уравнений E·10^-5; допуск lambda сохранён. " & _
            "Диаграммы, силовые допуски, путь, максимальный lambda и общий срок поиска сохраняются. "
    Else
        retryDescription = "Независимый уточняющий повтор ASD с нулевой историей: начальный множитель уменьшен в 10 раз; допуск поиска lambda сохранён. " & _
            "Начальный шаг дополнительно ограничен масштабом внешних уравнений E·10^-5; диаграммы, силовые допуски, путь, максимальный lambda и лимит итераций одного равновесия сохраняются. "
        If failedPrincipalDeparture Then retryDescription = retryDescription & "После принятия знакового перехода не подтверждено направление выхода. "
    End If
    If retryRecoveredTurn Then retryDescription = retryDescription & "После восстановления нагрузки используется короткий пространственный шаг. "
    If governingLower > 0# And repeated.HasUltimatePoint Then
        Dim factor As Double: factor = repeated.LambdaCapacity
        Dim policy As New CCoupledSearchAccuracy: policy.Initialize LambdaTolerance, relativeLambdaTolerance
        If factor > 0# Then
            Dim difference As Double: difference = GeomMax(0#, governingLower - factor) + repeated.PeakAccuracy
            retryDescription = retryDescription & "Выдержанная нагрузка до повтора: " & CStr(governingLower) & _
                "; совместная оценка отклонения пика: " & CStr(difference) & "; допуск: " & CStr(policy.PeakTolerance(factor)) & ". "
            If difference > policy.PeakTolerance(factor) Then
                Dim lower As Double
                If postTargetRetry And Not mCapacityStopAfterPeak Then
                    lower = VerifyRetryLowerSupport(spec, BuildPath(loads, loadPath), repeatedFields, repeatedTrace, _
                        GeomMax(factor, governingLower) - policy.PeakTolerance(factor), maxIterations)
                End If
                If mCapacityBudget.IsExpired Then
                    Dim expired As CCapacityResult
                    Set expired = RetrySupportTimeOut(repeated, loadPath, repeatedTrace)
                    Set repeated = expired: retryInterrupted = True
                ElseIf lower > 0# Then
                    retryDescription = retryDescription & " Проверенная нижняя опора " & CStr(lower) & ". "
                Else
                    result.AppendCoupledSearchDiagnostic "Независимый предел расходится с выдержанной нагрузкой первой ветви. Достигнуто " & _
                        CStr(governingLower) & "; в повторе " & CStr(factor) & "; погрешность пика " & CStr(repeated.PeakAccuracy) & "."
                    result.StoreCoupledStopComment "NumFail: подтверждённые нагрузки двух попыток не согласуются с точностью поиска."
                    ReportAcceptedProgress progress, originalFields, acceptedTrace, result.ResultMeta
                    Exit Function
                End If
            End If
        End If
    End If
    Set result = CompleteCapacityRetry(result, repeated, retryDescription, retryInterrupted, acceptedTrace)
    If result Is repeated Then
        Set acceptedTrace = repeatedTrace: Set originalFields = repeatedFields
        If retryInterrupted And Not mAutomaticActive Then ReportAcceptedProgress progress, repeatedFields, repeatedTrace, result.ResultMeta
    Else
        ReportAcceptedProgress progress, originalFields, acceptedTrace, result.ResultMeta
    End If
    Set SolveCapacityFixed = result
    If result.ResultMeta.ResultCode = rcLoadPathReturnedToZero Then
        KeepAutomaticHistory originalFields, acceptedTrace
        Exit Function
    End If
    If Not mCapacityStopAfterPeak And result.ResultMeta.InternalStatus = rsNumericalFailure Then
        If Not result.HasUltimatePoint And Not result.HasSteelLimitPoint And Not mCapacityBudget.IsExpired Then
            Dim beforeRecovery As CCapacityResult: Set beforeRecovery = result
            RecoverGuidedCapacity loads, loadPath, spec, maximumLambda, maxIterations, result, originalFields, acceptedTrace, progress, useAcceptedSeeds
            If Not result Is beforeRecovery Then result.AppendCoupledSearchDiagnostic retryDescription
        End If
    End If
    Set SolveCapacityFixed = result
    If retryWithSmallerStart And Not mCapacityBudget.IsExpired And Not result.HasUltimatePoint And Not result.HasSteelLimitPoint Then
        If result.ResultMeta.InternalStatus = rsNumericalFailure Then
            If CapacityRetryCode(result.ResultMeta.ResultCode) Then
                ' Обе попытки входят в общий срок. Уже выдержанная нагрузка остаётся нижней границей для нового предела.
                If result.HasConfirmedLowerBound Then governingLower = GeomMax(governingLower, result.ConfirmedLowerLambda)
                useAcceptedSeeds = False: retryWithSmallerStart = False
                GoTo RetryCapacity
            End If
        End If
    End If
    KeepAutomaticHistory originalFields, acceptedTrace
End Function


' Разрешает независимую попытку при численной остановке или возврате одной ветви к нулевой переменной нагрузке.
Private Function CapacityRetryCode(ByVal code As EResultCode) As Boolean
    CapacityRetryCode = (code = rcNumericalFailure Or code = rcSingularTangent Or code = rcLoadPathReturnedToZero)
End Function

' Сравнивает подтверждённые нижние границы двух незавершённых попыток.
' Физический результат, неопределённый материальный предел и ошибки ввода повторной попытки не подменяются этим выбором.
Friend Function KeepConfirmedCapacityAttempt(ByVal original As CCapacityResult, ByVal repeated As CCapacityResult) As Boolean
    If original Is Nothing Or repeated Is Nothing Then Err.Raise 5, "CCoupledSectionAnalysis", "Для сравнения передайте два результата поиска."
    If original.HasUltimatePoint Or original.HasSteelLimitPoint Or repeated.HasUltimatePoint Or repeated.HasSteelLimitPoint Then Exit Function
    If Not original.HasConfirmedLowerBound Then Exit Function
    Dim firstMeta As CResultMeta, secondMeta As CResultMeta
    Set firstMeta = original.ResultMeta: Set secondMeta = repeated.ResultMeta
    If firstMeta.InternalStatus <> rsNumericalFailure Then Exit Function
    If secondMeta.InternalStatus <> rsNumericalFailure And secondMeta.InternalStatus <> rsTimeOut Then Exit Function
    If Not CapacityRetryCode(firstMeta.ResultCode) Then Exit Function
    If Not CapacityRetryCode(secondMeta.ResultCode) And secondMeta.ResultCode <> rcTimeLimitReached Then Exit Function
    If repeated.HasConfirmedLowerBound Then
        KeepConfirmedCapacityAttempt = (original.ConfirmedLowerLambda > repeated.ConfirmedLowerLambda)
        If original.ConfirmedLowerLambda = repeated.ConfirmedLowerLambda And firstMeta.ResultCode = rcLoadPathReturnedToZero Then _
            KeepConfirmedCapacityAttempt = (secondMeta.InternalStatus = rsNumericalFailure And secondMeta.ResultCode <> rcLoadPathReturnedToZero)
    Else
        KeepConfirmedCapacityAttempt = True
    End If
End Function

' Выполняет одну независимую попытку поиска: новые отклики бетона и стали создаются внутри вызова.
' Начальный шаг или прогноз материального перехода задаётся явно. Каждая попытка начинает с нулевой истории.
Private Function SolveCapacityAttempt(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByVal initialLambda As Double, ByVal maximumLambda As Double, _
        ByVal LambdaTolerance As Double, ByVal maxIterations As Long, _
        Optional ByRef acceptedTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing, _
        Optional ByVal normalizeInitialStep As Boolean = False, Optional ByRef AcceptedFields As Collection = Nothing, _
        Optional ByVal relativeLambdaTolerance As Double = 0#, Optional ByRef governingLower As Double = 0#, _
        Optional ByVal useAcceptedPrincipalSeeds As Boolean = False, Optional ByRef unresolvedMaterial As Boolean = False, _
        Optional ByVal shortRecoveredTurn As Boolean = False, Optional ByRef failedPrincipalDeparture As Boolean = False, _
        Optional ByVal directShearContinuation As Boolean = False, Optional ByVal prepareJointArc As Boolean = False, _
        Optional ByRef provisionalPeakOutgrown As Boolean = False, Optional ByVal selectTargetDeparture As Boolean = False, _
        Optional ByRef normalizedDeparture As Boolean = False) As CCapacityResult
    Dim capacity As New CCapacityResult, meta As CResultMeta, reason As String
    Set SolveCapacityAttempt = capacity
    Set mRefinedPeakProducer = Nothing
    Set mCapacityActiveBranch = Nothing
    mShortRecoveredTurn = shortRecoveredTurn
    provisionalPeakOutgrown = False
    normalizedDeparture = False
    Set acceptedTrace = Nothing: Set AcceptedFields = Nothing
    If initialLambda <= 0# Then reason = "Capacity.InitialLambda"
    If maximumLambda <= 0# Then reason = "Capacity.MaxLambda"
    If LambdaTolerance <= 0# Then reason = "Capacity.ToleranceLambda"
    If maxIterations < 1 Then reason = "Capacity.SolverMaxIterations"
    If Len(reason) > 0 Then
        capacity.InitializeUnsupportedConfiguration "На Config укажите положительное значение " & reason & "."
        Exit Function
    End If

    Dim path As CLoadPathVector
    Set path = BuildPath(loads, loadPath, reason)
    If Len(reason) > 0 Then
        capacity.InitializeSkipped reason, loadPath
        Exit Function
    End If
    Dim accuracyPolicy As New CCoupledSearchAccuracy, dropPercent As Double, materialDirected As Boolean
    dropPercent = mCapacityPeakDropPercent
    If prepareJointArc Then
        materialDirected = UsesProportionalMaterialContinuation(loads, path)
        dropPercent = JOINT_HANDOFF_DROP_PERCENT
        If materialDirected And relativeLambdaTolerance > 0# Then _
            dropPercent = GeomMin(dropPercent, 100# * relativeLambdaTolerance)
    End If
    accuracyPolicy.Initialize LambdaTolerance, relativeLambdaTolerance, stopAtFirstPeak:=(mCapacityStopAfterPeak Or prepareJointArc), _
        requiredDropPercent:=dropPercent, fullBranchSeconds:=mCapacityPolicy.MaximumSearchSeconds, _
        directShearContinuation:=directShearContinuation, materialDirectedHandoff:=materialDirected, _
        smallReboundContinuation:=UsesSmallReboundContinuation(loads, path, useAcceptedPrincipalSeeds And Not directShearContinuation), _
        biaxialShearTurn:=UsesBiaxialShearTurn(loads, path), userPeakRegrowth:=(mCalibratedASD And mCapacityStopAfterPeak)

    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse
    Dim models As Object, fc As Double, ft As Double
    Dim wholeFieldRetry As Boolean, previousPeakFields As Collection, previousPeakTrace As CCoupledLoadTrace, handoffSeconds As Double
PrepareCapacityResponse:
    If wholeFieldRetry Then On Error GoTo InterruptedHandoff
    Set concrete = New CCoupledConcreteResponse: Set response = New CCoupledReinforcedResponse
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then
        capacity.InitializeCoupledUnresolved meta, loadPath
        Exit Function
    End If

    Dim activeProgress As ICoupledContinuationProgress: Set activeProgress = AutomaticProgress(progress)
    Dim solver As CCoupledNewtonSolver, branch As New CCoupledLoadContinuation
    Set branch = New CCoupledLoadContinuation
    Set solver = CreateNewtonSolver(response, fc, ft, models, prepareJointArc)
    If useAcceptedPrincipalSeeds Then solver.UseAcceptedPrincipalSeeds
    If directShearContinuation Then solver.UseAssembledShearFace
    Dim proportionalStart As Boolean, firstPath As CLoadPathVector, descriptor As New CLoadPathDescriptor
    proportionalStart = mCalibratedASD And Not mAutomaticIntegration And Not prepareJointArc And _
        maximumLambda > 1# And Not mBuildingQuadratureGuide And Not mFollowingQuadratureGuide
    Set firstPath = path
    If proportionalStart Then Set firstPath = BuildPath(loads, descriptor.KeyForComponentMask(63))
    If mCalibratedASD Then
        If prepareJointArc Or HasShearWithFixedLoads(firstPath) Then
            solver.PrepareMeanTensionEquation concrete, mEb
        Else
            solver.EnableLocalPrincipalSeedRecovery
        End If
    End If
    branch.Initialize solver, firstPath, INITIAL_STEPS, STEP_ATTEMPTS, maxIterations, STRESS_TOLERANCE, RELATIVE_TOLERANCE, True
    If Not mTestArcProbeRecords Is Nothing Then branch.TestSetArcProbeCapture mTestArcProbeRecords, mTestCapturePeak
    If mAutomaticActive Then branch.SetProgressObserver activeProgress
    Set mCapacityActiveBranch = branch
    Dim fullFieldStart As Boolean
    fullFieldStart = mCalibratedASD And Not prepareJointArc And _
        Not mBuildingQuadratureGuide And Not mFollowingQuadratureGuide
    If fullFieldStart Then
        If normalizeInitialStep And Not proportionalStart Then
            branch.TraceMaterialLimit response, initialLambda, GeomMin(maximumLambda, GeomMax(2#, 2# * initialLambda)), _
                LambdaTolerance, preferDeformationOnStall:=True, preferDeformationAfterInitial:=True, normalizeInitialStep:=True, searchAccuracy:=accuracyPolicy
        Else
            Dim captureTarget As Boolean: captureTarget = mTargetSnapshot.Requested
            mTargetSnapshot.Requested = False
            mOnDesignRamp = proportionalStart
            If proportionalStart Then
                Dim earlyField As CCoupledFieldContinuation
                FollowDesignRamp branch, solver, response, firstPath, accuracyPolicy, mCapacityPolicy, mCapacityBudget, _
                    initialLambda, maximumLambda, LambdaTolerance, maxIterations, activeProgress, earlyField
            Else
                branch.TraceMaterialLimit response, 0.25 * initialLambda, GeomMin(maximumLambda, GeomMax(2#, 2# * initialLambda)), _
                    LambdaTolerance, preferDeformationOnStall:=True, searchAccuracy:=accuracyPolicy
            End If
            If proportionalStart Then
                If branch.HasTargetCheckpoint Then
                    branch.SelectPathAtTarget path
                    mOnDesignRamp = False
                    If captureTarget Then SaveRequestedTarget branch, solver, firstPath, spec, concrete, response, models, fc, ft
                    If HasShearWithFixedLoads(path) Then solver.PrepareMeanTensionEquation concrete, mEb
                    If normalizeInitialStep Then
                        branch.ContinueAfterTarget initialLambda / 10#
                    ElseIf selectTargetDeparture Then
                        branch.ContinueAfterTarget directionLimitedStart:=initialLambda / 10#
                    Else
                        branch.ContinueAfterTarget
                    End If
                    normalizedDeparture = branch.NormalizedDeparture
                    Set earlyField = Nothing
                Else
                    Set path = firstPath
                    loadPath = descriptor.KeyForComponentMask(63)
                End If
            End If
        End If
    Else
        branch.TraceMaterialLimit response, initialLambda, maximumLambda, LambdaTolerance, preferDeformationOnStall:=True, preferDeformationAfterInitial:=mCalibratedASD, normalizeInitialStep:=normalizeInitialStep, searchAccuracy:=accuracyPolicy
    End If
    If wholeFieldRetry Then
        mCapacityBudget.RequireAvailable
        On Error GoTo 0
    End If
    Set acceptedTrace = branch.SavedTrace
    If Not acceptedTrace Is Nothing Then
        Dim traceFields As Collection, traceForces() As Double
        If Not branch.CopyLimitState(traceFields, traceForces) Then Set traceFields = branch.AcceptedFields
        acceptedTrace.MeasureStrainPath solver, traceFields
    End If
    If Not activeProgress Is Nothing Then Set AcceptedFields = branch.AcceptedFields
    Set meta = branch.ResultMeta
    Dim low As Double, high As Double, onOffset As Boolean, ultimate() As Double, criticalPoint As Long
    Dim hasMaterial As Boolean, controlled As CCoupledDeformationContinuation
    Dim criticalKind As ECoupledPhysicalLimitKind
    Dim limitHistory As Collection, actual() As Double, limitTarget() As Double, producer As CCoupledNewtonSolver
    hasMaterial = branch.CopyMaterialLimit(low, high, onOffset, criticalPoint, criticalKind)
    If hasMaterial And meta.InternalStatus = rsNumericalFailure Then
        unresolvedMaterial = True
        meta.resultComment = meta.resultComment & " " & MaterialControlDescription(criticalPoint, criticalKind) & "."
        If onOffset Then low = -1# ' Доля постоянной нагрузки ещё не задаёт точку выбранного пути.
        capacity.InitializeCoupledUnresolved meta, loadPath, low
        Exit Function
    End If
    If Not hasMaterial Then
        If Not prepareJointArc Then
            If TryFullFieldCapacity(branch, solver, path, loads, loadPath, spec, response, concrete, models, _
                    fc, ft, maximumLambda, maxIterations, activeProgress, capacity, AcceptedFields, acceptedTrace, _
                    previousPeakFields, previousPeakTrace, earlyField, selectTargetDeparture And Not wholeFieldRetry) Then
                If wholeFieldRetry Then capacity.AppendCoupledSearchDiagnostic _
                    "Уточнение всего пути запрошено на " & CStr(handoffSeconds) & " с общего срока."
                Exit Function
            End If
        End If
        Set controlled = branch.ContinueByDeformation(maximumLambda, activeProgress, _
            mCalibratedASD And Not (normalizeInitialStep Or normalizedDeparture), governingLower, Me, spec)
        If Not controlled Is Nothing Then
            If controlled.RequiresWholeFieldPeak And Not wholeFieldRetry And Not mCapacityBudget.IsExpired Then
                controlled.CopyWholeFieldRequest previousPeakFields, previousPeakTrace
                handoffSeconds = mCapacityBudget.ElapsedSeconds: wholeFieldRetry = True
                Set controlled = Nothing: Set AcceptedFields = Nothing: Set acceptedTrace = Nothing
                GoTo PrepareCapacityResponse ' Общие часы и физический путь сохраняются; создаются отдельные материальные истории.
            End If
            Set acceptedTrace = controlled.SavedTrace
            If Not acceptedTrace Is Nothing Then acceptedTrace.MeasureStrainPath solver, controlled.AcceptedFields
            If Not activeProgress Is Nothing Then Set AcceptedFields = controlled.AcceptedFields
            Dim forceDetails As String: forceDetails = meta.diagnosticDetails
            Set meta = controlled.ResultMeta
            failedPrincipalDeparture = controlled.PrincipalDepartureFailed
            If Len(forceDetails) > 0 Then meta.diagnosticDetails = forceDetails & " | " & meta.diagnosticDetails
            provisionalPeakOutgrown = controlled.ProvisionalPeakOutgrown
            If provisionalPeakOutgrown Then
                capacity.InitializeCoupledUnresolved meta, loadPath, controlled.BestAdmissibleLambda
                ReportAcceptedProgress activeProgress, AcceptedFields, acceptedTrace, capacity.ResultMeta
                Exit Function
            End If
            hasMaterial = controlled.CopyMaterialLimit(low, high, criticalPoint, criticalKind)
            Dim peak As Double, accuracy As Double, designVerified As Boolean
            If controlled.CopyPeak(peak, accuracy, designVerified) Then
                Dim continuedJointArc As Boolean, endPoint As Long, endKind As ECoupledPhysicalLimitKind
                Dim limitTrace As CCoupledLoadTrace
                If prepareJointArc And controlled.FirstPeakDropReached Then
                    continuedJointArc = ContinueJointAfterPeak(controlled, path, loadPath, spec, peak, accuracy, designVerified, _
                        maximumLambda, maxIterations, capacity, meta, AcceptedFields, acceptedTrace, endPoint, endKind, _
                        limitHistory, limitTrace, actual, materialDirected)
                    If Not continuedJointArc Then
                        ReportAcceptedProgress activeProgress, AcceptedFields, acceptedTrace, capacity.ResultMeta
                        Exit Function
                    End If
                End If
                path.TargetSix peak, limitTarget
                ultimate = limitTarget
                loads.MoveResultantsToLoadPoint mCenterX, mCenterY, ultimate
                Dim firstPeakDrop As Double
                If controlled.FirstPeakDropReached And Not continuedJointArc Then firstPeakDrop = accuracyPolicy.PeakDropPercent
                capacity.InitializeCoupledPeak peak, accuracy, designVerified, ultimate, loadPath, meta.diagnosticDetails, firstPeakDrop
                If capacity.ResultMeta.InternalStatus = rsNumericalFailure Then
                    capacity.StoreCoupledStopComment "Пик не отделён от заданной нагрузки."
                ElseIf continuedJointArc Then
                    capacity.StoreCoupledStopComment "Пик ветви; " & LCase$(ShortMaterialStop(endPoint, endKind))
                ElseIf controlled.FirstPeakDropReached Then
                    capacity.StoreCoupledStopComment "Первый пик: спад " & format$(controlled.FirstPeakActualDropPercent, "0.00") & _
                        "% (порог " & CStr(firstPeakDrop) & "%)."
                ElseIf controlled.MaterialEventKind <> cplNone Then
                    capacity.StoreCoupledStopComment "Пик ветви; " & LCase$(ShortMaterialStop(controlled.MaterialEventPoint, controlled.MaterialEventKind))
                Else
                    capacity.StoreCoupledStopComment "Подтверждён максимум нагрузки."
                End If
                If limitHistory Is Nothing Then controlled.CopyLimitState limitHistory, actual
                SaveCapacityFields capacity, solver, spec, limitHistory, response, concrete, models, limitTarget, actual, fc, ft
                If continuedJointArc Then
                    If limitTrace Is Nothing Then Set limitTrace = controlled.SavedTrace
                    ReportAcceptedProgress activeProgress, AcceptedFields, acceptedTrace, capacity.ResultMeta
                    ReportAcceptedProgress activeProgress, limitHistory, limitTrace, capacity.ResultMeta
                Else
                    ReportAcceptedProgress activeProgress, limitHistory, acceptedTrace, capacity.ResultMeta
                End If
                Exit Function
            End If
            If Not hasMaterial Then
                If TryCompleteFastMaterialPeak(controlled, path, loads, loadPath, spec, accuracyPolicy, maximumLambda, _
                        maxIterations, solver, response, concrete, models, fc, ft, activeProgress, capacity, _
                        AcceptedFields, acceptedTrace) Then
                    Set SolveCapacityAttempt = capacity
                    Exit Function
                End If
            End If
        End If
    End If
    If hasMaterial Then
        reason = MaterialLimitComment(criticalPoint, criticalKind)
        If Not controlled Is Nothing Then
            If controlled.MaterialProximityReached Then reason = controlled.ResultMeta.resultComment
        End If
        Dim transverseLimit As Boolean
        If criticalKind = cplSteel Then transverseLimit = (mOperators.TransverseGroupAt(criticalPoint) > 0)
        If onOffset Then
            capacity.InitializeCoupledBaseFail reason, loadPath, meta.diagnosticDetails, transverseLimit
        Else
            path.TargetSix low, limitTarget
            ultimate = limitTarget
            loads.MoveResultantsToLoadPoint mCenterX, mCenterY, ultimate
            Dim limitDesignVerified As Boolean: limitDesignVerified = True
            If Not controlled Is Nothing Then limitDesignVerified = controlled.DesignLoadVerified
            capacity.InitializeCoupledLimit low, ultimate, loadPath, reason, Nothing, meta.diagnosticDetails, transverseLimit, criticalKind, response.HasConcreteLimits, limitDesignVerified
            If capacity.ResultMeta.InternalStatus = rsNumericalFailure Then
                capacity.StoreCoupledStopComment "Предел не отделён от заданной нагрузки."
            Else
                capacity.StoreCoupledStopComment ShortMaterialStop(criticalPoint, criticalKind)
            End If
            If controlled Is Nothing Then
                branch.CopyLimitState limitHistory, actual
            Else
                controlled.CopyLimitState limitHistory, actual, producer
            End If
            If Not transverseLimit Then criticalPoint = 0
            SaveCapacityFields capacity, solver, spec, limitHistory, response, concrete, models, limitTarget, actual, fc, ft, criticalPoint, producer
            ReportAcceptedProgress activeProgress, limitHistory, acceptedTrace, capacity.ResultMeta
        End If
    Else
        low = -1#
        If branch.HasAcceptedVariableState Then low = branch.acceptedLambda
        If Not controlled Is Nothing Then
            low = controlled.BestAdmissibleLambda
            criticalPoint = controlled.MaterialEventPoint: criticalKind = controlled.MaterialEventKind
            unresolvedMaterial = (criticalKind <> cplNone)
            If prepareJointArc Then ApplyFullJointStopComment meta, acceptedTrace, unresolvedMaterial
            If criticalPoint > 0 Then meta.resultComment = meta.resultComment & " " & MaterialControlDescription(criticalPoint, criticalKind) & "."
        End If
        capacity.InitializeCoupledUnresolved meta, loadPath, low
        If AcceptedFields Is Nothing And mCalibratedASD And Not mCapacityStopAfterPeak Then
            If controlled Is Nothing Then Set AcceptedFields = branch.AcceptedFields Else Set AcceptedFields = controlled.AcceptedFields
        End If
        If Not mAutomaticActive Then ReportAcceptedProgress activeProgress, AcceptedFields, acceptedTrace, capacity.ResultMeta
    End If
    Exit Function
InterruptedHandoff:
    Dim interruptedNumber As Long, interruptedSource As String, interruptedDetails As String
    interruptedNumber = Err.Number: interruptedSource = Err.Source: interruptedDetails = Err.Description
    On Error GoTo 0
    If interruptedNumber <> vbObjectError + 1874 Or interruptedSource <> "CCoupledWallBudget" Then _
        Err.Raise interruptedNumber, interruptedSource, interruptedDetails
    ' Во время подготовки нового префикса активный решатель уже сменился. Сохраняем лучшую из двух целых историй.
    Set capacity = InterruptedCapacity(loadPath, interruptedDetails, acceptedTrace, AcceptedFields, previousPeakFields, previousPeakTrace)
    capacity.AppendCoupledSearchDiagnostic "Уточнение всего пути запрошено на " & CStr(handoffSeconds) & " с общего срока."
    If Not mAutomaticActive Then ReportAcceptedProgress activeProgress, AcceptedFields, acceptedTrace, capacity.ResultMeta
    Set SolveCapacityAttempt = capacity
End Function

' Оба режима ASD продолжают одну историю от силового начала. Критерий спада не задаёт шаг или способ решения.
Private Function TryFullFieldCapacity(ByVal branch As CCoupledLoadContinuation, ByVal solver As CCoupledNewtonSolver, _
        ByVal path As CLoadPathVector, ByVal loads As CSectionLoadState, ByVal loadPath As String, ByVal spec As CMaterialModelSpec, _
        ByVal response As CCoupledReinforcedResponse, ByVal concrete As CCoupledConcreteResponse, ByVal models As Object, _
        ByVal fc As Double, ByVal ft As Double, ByVal maximum As Double, ByVal iterations As Long, _
        ByVal progress As ICoupledContinuationProgress, ByVal capacity As CCapacityResult, _
        ByRef fields As Collection, ByRef trace As CCoupledLoadTrace, _
        Optional ByVal previousFields As Collection = Nothing, Optional ByVal previousTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal earlyField As CCoupledFieldContinuation = Nothing, Optional ByVal allowSlowWindowRetry As Boolean = False) As Boolean
    If Not mCalibratedASD Or mBuildingQuadratureGuide Or mFollowingQuadratureGuide Then Exit Function
    If Not branch.HasAcceptedVariableState Then Exit Function
    If branch.AcceptedLambda >= maximum Then Exit Function
    If branch.AcceptedFields.Count < 2 Then Exit Function
    Dim controlled As CCoupledFieldContinuation, meta As CResultMeta
    Dim started As Double: started = mCapacityBudget.ElapsedSeconds
    On Error GoTo Interrupted
    If earlyField Is Nothing Then
        Set controlled = New CCoupledFieldContinuation
        controlled.Initialize solver, path, mCapacityPolicy, mCapacityBudget, maximum, STRESS_TOLERANCE, RELATIVE_TOLERANCE, _
            iterations, progress, tryOrdinaryCorrection:=True, allowPhaseWindow:=Not mAutomaticIntegration
        controlled.Follow branch.AcceptedFields, branch.SavedTrace, _
            allowSlowWindowRetry:=(allowSlowWindowRetry And branch.NormalizedDeparture)
    Else
        Set controlled = earlyField ' При остановке до единицы сохраняем уже пройденную ветвь и причину завершения.
    End If
    Dim factor As Double, uncertainty As Double, designVerified As Boolean, actual() As Double, target() As Double, ultimate() As Double
    Dim kind As ECoupledPhysicalLimitKind, point As Long, side As Long, use As Double, measure As Double, limit As Double
    Dim confirmed As Boolean, peakFields As Collection, pointDetails As String, materialError As Double, awaitingPeak As Boolean
    Dim stoppedByDrop As Boolean, check As New CCoupledFieldPeakSearch
    check.Initialize Me, spec, path, mCapacityPolicy, mCapacityBudget, iterations
    confirmed = check.Confirm(controlled)
    If confirmed Then confirmed = check.CopyPeak(factor, actual, uncertainty, designVerified, peakFields, stoppedByDrop)
    pointDetails = check.DiagnosticDetails
    controlled.CopyAccepted fields, trace: Set meta = controlled.ResultMeta
    meta.DiagnosticDetails = meta.DiagnosticDetails & " | Начальная силовая ветвь: полей " & CStr(branch.AcceptedFields.Count) & _
        ", общий счётчик на входе " & CStr(started) & " с; дальнейшее продолжение " & CStr(mCapacityBudget.ElapsedSeconds - started) & " с."
    If Len(branch.TargetDepartureDetails) > 0 Then meta.DiagnosticDetails = meta.DiagnosticDetails & " | " & branch.TargetDepartureDetails
    If Len(pointDetails) > 0 Then meta.DiagnosticDetails = meta.DiagnosticDetails & " | " & pointDetails
    awaitingPeak = controlled.ReadMaterialEnd(kind, point, side, use, materialError)
    If Not confirmed And mCapacityBudget.IsExpired Then
        Dim observedPeak As Double, declinedBeforeStop As Boolean, descendingAtStop As Boolean
        trace.ReadAcceptedStage RELATIVE_TOLERANCE, observedPeak, declinedBeforeStop, descendingAtStop
        meta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, _
            mCapacityPolicy.UnfinishedComment(mCapacityBudget.LimitComment, declinedBeforeStop, descendingAtStop, False, materialAwaitingPeak:=awaitingPeak), meta.DiagnosticDetails
    End If
    If confirmed Then
        If Not stoppedByDrop Then
            If Not controlled.ReadMaterialEnd(kind, point, side, use, materialError, measure, limit) Then _
                Err.Raise 5, "CCoupledSectionAnalysis", "Не прочитано материальное окончание принятой ветви."
        End If
        path.TargetSix factor, target: ultimate = target
        loads.MoveResultantsToLoadPoint mCenterX, mCenterY, ultimate
        Dim dropPercent As Double
        If stoppedByDrop Then dropPercent = mCapacityPolicy.PeakDropPercent
        capacity.InitializeCoupledPeak factor, uncertainty, designVerified, ultimate, loadPath, meta.DiagnosticDetails, dropPercent, check.SupportedLowerLambda
        If capacity.ResultMeta.InternalStatus = rsNumericalFailure Then
            capacity.StoreCoupledStopComment "Предел не отделён от заданной нагрузки."
        ElseIf stoppedByDrop Then
            capacity.StoreCoupledStopComment "Первый пик; подтверждён спад " & CStr(dropPercent) & "%."
        Else
            Dim steelStrain As Double
            If kind = cplSteel Then steelStrain = measure
            capacity.StoreCoupledStopComment "Пик ветви; " & LCase$(ShortMaterialStop(point, kind, steelStrain))
        End If
        SaveCapacityFields capacity, solver, spec, peakFields, response, concrete, models, target, actual, fc, ft, _
            producer:=check.RecordedObserver
    Else
        Dim reached As Double: reached = controlled.BestLambda
        If meta.InternalStatus = rsSuccess Then
            Dim unconfirmedPeak As Double, declinedBeforeFailure As Boolean, descendingAtFailure As Boolean
            trace.ReadAcceptedStage RELATIVE_TOLERANCE, unconfirmedPeak, declinedBeforeFailure, descendingAtFailure
            meta.SetResult rsNumericalFailure, rcNumericalFailure, rkCapacity, _
                mCapacityPolicy.UnfinishedComment("NumFail", declinedBeforeFailure, descendingAtFailure, False, _
                    materialAwaitingPeak:=awaitingPeak), meta.DiagnosticDetails
        End If
        If mCapacityStopAfterPeak Then
            KeepHigherReachedHistory previousFields, previousTrace, fields, trace, reached
        End If
        capacity.InitializeCoupledUnresolved meta, loadPath, reached, materialEndObserved:=awaitingPeak
    End If
    If Not trace Is Nothing Then trace.MeasureStrainPath solver, fields
    ReportAcceptedProgress progress, fields, trace, capacity.ResultMeta
    If confirmed Then
        If peakFields.Count < fields.Count Then _
            ReportAcceptedProgress progress, peakFields, trace.CopyPrefix(peakFields.Count), capacity.ResultMeta
    End If
    TryFullFieldCapacity = True
    Exit Function
Interrupted:
    Dim number As Long, source As String, reason As String
    number = Err.Number: source = Err.Source: reason = Err.Description
    If source <> "CCoupledWallBudget" Then Err.Raise number, source, reason
    controlled.CopyAccepted fields, trace
    If Not trace Is Nothing Then trace.MeasureStrainPath solver, fields
    Dim best As Double, declined As Boolean, descending As Boolean
    If Not trace Is Nothing Then trace.ReadAcceptedStage RELATIVE_TOLERANCE, best, declined, descending
    Set meta = New CResultMeta
    awaitingPeak = controlled.ReadMaterialEnd(kind, point, side, use, materialError)
    reason = reason & " | " & controlled.Diagnostics()
    pointDetails = check.DiagnosticDetails
    If Len(pointDetails) > 0 Then reason = reason & " | " & pointDetails
    meta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, _
        mCapacityPolicy.UnfinishedComment(mCapacityBudget.LimitComment, declined, descending, False, materialAwaitingPeak:=awaitingPeak), reason
    best = controlled.BestLambda
    If mCapacityStopAfterPeak Then
        KeepHigherReachedHistory previousFields, previousTrace, fields, trace, best
    End If
    capacity.InitializeCoupledUnresolved meta, loadPath, best, materialEndObserved:=awaitingPeak
    ReportAcceptedProgress progress, fields, trace, capacity.ResultMeta
    TryFullFieldCapacity = True
End Function

' При незавершённой проверке сохраняет наибольшую уже выдержанную нагрузку вместе с её целой историей.
' Это нижняя достигнутая граница, а не подтверждённая предельная несущая способность.
Private Sub KeepHigherReachedHistory(ByVal candidateFields As Collection, ByVal candidateTrace As CCoupledLoadTrace, _
        ByRef fields As Collection, ByRef trace As CCoupledLoadTrace, ByRef factor As Double)
    If candidateFields Is Nothing Or candidateTrace Is Nothing Then Exit Sub
    If candidateFields.Count <> candidateTrace.Count Then Err.Raise 5, "CCoupledSectionAnalysis", _
        "Достигнутая история и её нагрузки не согласованы."
    Dim i As Long, fraction As Double, load As Double, maximum As Double
    For i = 1 To candidateTrace.Count
        candidateTrace.ReadPoint i, fraction, load
        If fraction = 1# And load > maximum Then maximum = load
    Next i
    If maximum <= factor Then Exit Sub
    factor = maximum: Set fields = candidateFields: Set trace = candidateTrace
End Sub

' Уточняет предшествующий максимум на принятой материальной ветви быстрого поиска.
' Поиски с уже наблюдённым требуемым спадом продолжают проверку первого пика штатным путём.
Private Function TryCompleteFastMaterialPeak(ByVal controlled As CCoupledDeformationContinuation, _
        ByVal path As CLoadPathVector, ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByVal policy As CCoupledSearchAccuracy, ByVal maximum As Double, _
        ByVal iterations As Long, ByVal solver As CCoupledNewtonSolver, ByVal response As CCoupledReinforcedResponse, _
        ByVal concrete As CCoupledConcreteResponse, ByVal models As Object, ByVal fc As Double, ByVal ft As Double, _
        ByVal progress As ICoupledContinuationProgress, ByRef capacity As CCapacityResult, _
        ByRef accepted As Collection, ByRef trace As CCoupledLoadTrace) As Boolean
    If Not policy.StopAfterFirstPeak Or Not mCalibratedASD Or mCapacityBudget.IsExpired Then Exit Function
    If controlled.MaterialEventKind = cplNone Or Not controlled.DesignLoadVerified Then Exit Function
    If trace Is Nothing Then Exit Function
    If trace.Count < 6 Or HasObservedFastDrop(trace, policy) Then Exit Function
    Dim candidate As Collection: Set candidate = accepted
    If candidate Is Nothing Then Set candidate = controlled.AcceptedFields
    If candidate Is Nothing Then Exit Function
    If candidate.Count <> trace.Count Then Exit Function
    ReportAcceptedProgress progress, candidate, trace, controlled.ResultMeta

    Dim offset() As Double, direction() As Double, fine As CCoupledASDGuidedContinuation
    Dim prefix As Collection, peakTrace As CCoupledLoadTrace, actual() As Double, point As Long
    Dim errorEstimate As Double, details As String
    path.Components offset, direction
    If Not RefinedMaterialPeak(spec, offset, direction, candidate, trace, policy, maximum, iterations, _
            controlled.BestAdmissibleLambda, fine, prefix, peakTrace, actual, point, errorEstimate, details) Then Exit Function
    Dim material As ECoupledPhysicalLimitKind, utilization As Double, materialError As Double, station As Long
    If Not fine.ReadMaterialEnd(material, utilization, materialError, station) Then Exit Function
    If material <> controlled.MaterialEventKind Or Not policy.IsMaterialStrainLocalized(utilization) Then Exit Function
    If material = cplSteel Then
        If mOperators.TransverseGroupAt(point) <> mOperators.TransverseGroupAt(controlled.MaterialEventPoint) Then Exit Function
    End If
    Dim tail As Collection, tailTrace As CCoupledLoadTrace
    fine.CopyAccepted tail, tailTrace
    If tailTrace Is Nothing Then Exit Function
    If tailTrace.Count = 0 Or HasObservedFastDrop(tailTrace, policy) Or mCapacityBudget.IsExpired Then Exit Function
    Dim fraction As Double, terminal As Double
    tailTrace.ReadPoint tailTrace.Count, fraction, terminal
    If fraction <> 1# Or terminal <= 0# Then Exit Function
    If materialError > policy.MaterialTolerance(terminal, terminal, verifiedDesignLoad:=controlled.DesignLoadVerified) Then Exit Function

    Dim factor As Double, target() As Double, ultimate() As Double, result As New CCapacityResult
    factor = fine.BestLambda: path.TargetSix factor, target: ultimate = target
    loads.MoveResultantsToLoadPoint mCenterX, mCenterY, ultimate
    result.InitializeCoupledPeak factor, errorEstimate, (fine.VerifiedDesignIndex > 0 And fine.VerifiedDesignIndex <= prefix.Count), _
        ultimate, loadPath, controlled.ResultMeta.diagnosticDetails & " | Уточнение принятой материальной ветви. " & details
    If Not result.HasUltimatePoint Then Exit Function
    result.StoreCoupledStopComment "Пик ветви; " & LCase$(ShortMaterialStop(point, material))
    SaveCapacityFields result, solver, spec, prefix, response, concrete, models, target, actual, fc, ft
    Set capacity = result: Set accepted = prefix: Set trace = peakTrace
    ReportAcceptedProgress progress, tail, tailTrace, result.ResultMeta
    ReportAcceptedProgress progress, accepted, trace, result.ResultMeta
    TryCompleteFastMaterialPeak = True
End Function

' Отмечает уже наблюдённый порог спада как основание сохранить обычную проверку первого пика.
Private Function HasObservedFastDrop(ByVal trace As CCoupledLoadTrace, ByVal policy As CCoupledSearchAccuracy) As Boolean
    Dim index As Long, fraction As Double, factor As Double, best As Double
    For index = 1 To trace.Count
        trace.ReadPoint index, fraction, factor
        If fraction = 1# Then
            If best > 0# Then
                If policy.HasRequiredPeakDrop(best, 0#, factor, 0#) Then HasObservedFastDrop = True: Exit Function
            End If
            best = GeomMax(best, factor)
        End If
    Next index
End Function

' Внутренняя проверка спада сохраняет причину остановки полного поиска перед передачей истории.
Private Sub ApplyFullJointStopComment(ByVal meta As CResultMeta, ByVal trace As CCoupledLoadTrace, ByVal nearMaterial As Boolean)
    Dim cause As String
    Select Case meta.InternalStatus
        Case rsTimeOut: cause = mCapacityBudget.LimitComment
        Case rsNumericalFailure
            If Not CapacityRetryCode(meta.ResultCode) Or meta.ResultCode = rcLoadPathReturnedToZero Then Exit Sub
            cause = "NumFail"
        Case Else: Exit Sub
    End Select
    Dim greatest As Double, afterPeak As Boolean, descending As Boolean
    If Not trace Is Nothing Then trace.ReadAcceptedStage RELATIVE_TOLERANCE, greatest, afterPeak, descending
    meta.resultComment = mCapacityPolicy.UnfinishedComment(cause, afterPeak, descending, False, nearMaterial)
End Sub

' Продолжает проверенный спад на отдельном экземпляре материала. Пик публикуется только после материального окончания.
Private Function ContinueJointAfterPeak(ByVal controlled As CCoupledDeformationContinuation, ByVal path As CLoadPathVector, _
        ByVal loadPath As String, ByVal spec As CMaterialModelSpec, ByRef peak As Double, ByRef peakError As Double, _
        ByRef designVerified As Boolean, ByVal maximumLambda As Double, ByVal maxIterations As Long, _
        ByVal capacity As CCapacityResult, ByRef meta As CResultMeta, _
        ByRef fields As Collection, ByRef trace As CCoupledLoadTrace, ByRef endPoint As Long, _
        ByRef endKind As ECoupledPhysicalLimitKind, ByRef peakFields As Collection, ByRef peakTrace As CCoupledLoadTrace, _
        ByRef peakResultants() As Double, ByVal materialDirected As Boolean) As Boolean
    Dim lastLambda As Double, reached As Double, utilization As Double, lambdaError As Double, station As Long
    Dim returnedToZero As Boolean, stopReason As String, diagnostic As String
    reached = peak: lastLambda = peak
    Dim shoulder As Collection, shoulderTrace As CCoupledLoadTrace
    If Not controlled.CopyFirstPeakShoulder(shoulder, shoulderTrace) Then
        stopReason = "Не восстановлена проверенная ветвь после пика."
        GoTo Unresolved
    End If
    Set fields = shoulder: Set trace = shoulderTrace
    Dim fraction As Double: trace.ReadPoint trace.Count, fraction, lastLambda
    If fraction <> 1# Then
        stopReason = "На входе совместной дуги не приложена постоянная часть."
        GoTo Unresolved
    End If
    On Error GoTo Interrupted
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse
    Dim calibration As CResultMeta, models As Object, fc As Double, ft As Double, corrector As CCoupledNewtonSolver
    Set calibration = PrepareResponse(spec, concrete, response, fc, ft, models)
    If calibration.InternalStatus <> rsUnset Then
        capacity.InitializeCoupledUnresolved calibration, loadPath, reached
        Exit Function
    End If
    Set corrector = CreateNewtonSolver(response, fc, ft, models, jointCheckpoint:=materialDirected)
    Dim offset() As Double, direction() As Double, weight As Double
    path.Components offset, direction
    Dim guide As CCoupledASDGuidedContinuation, materialConfirmed As Boolean, highest As Double
    Dim deferred As Boolean, terminalActual() As Double, terminalDetails As String, terminalDesign As Boolean
    Dim terminalLambda As Double, guidedFields As Collection, guidedTrace As CCoupledLoadTrace
    Dim materialSegmentActive As Boolean
    If materialDirected Then
        Set guide = New CCoupledASDGuidedContinuation
        guide.UseMaterialDirectedTurn
        Dim directedStart As Double: directedStart = mCapacityBudget.ElapsedSeconds
        materialSegmentActive = True
        guide.FollowSpatialTurn corrector, offset, direction, fields, trace, mCapacityPolicy, mCapacityBudget, maximumLambda, maxIterations, _
            STRESS_TOLERANCE, RELATIVE_TOLERANCE, False, deferred, verifyInitialLoad:=True, keepAcceptedFields:=True
        materialSegmentActive = False
        guide.CopyAccepted guidedFields, guidedTrace
        If guidedFields.Count >= fields.Count Then
            Set fields = guidedFields: Set trace = guidedTrace
            trace.ReadPoint trace.Count, fraction, lastLambda
            reached = GeomMax(reached, guide.BestLambda)
            materialConfirmed = guide.CopyLimit(terminalLambda, terminalActual, terminalDesign, endPoint, terminalDetails)
            If materialConfirmed Then materialConfirmed = guide.ReadMaterialEnd(endKind, utilization, lambdaError, station)
        End If
        diagnostic = "Пространственное продолжение ASD от " & CStr(directedStart) & " до " & CStr(mCapacityBudget.ElapsedSeconds) & _
            " с. Полей " & CStr(fields.Count) & ", последний lambda " & CStr(lastLambda) & "." & guide.MaterialTurnDetails & " " & terminalDetails
        If materialConfirmed Then GoTo CertifyMaterialEnd
        If mCapacityBudget.IsExpired Then GoTo Unresolved
        Set guide = Nothing
        corrector.EnableFullASDRecovery
    End If
    If Not corrector.ReplayAcceptedFields(fields, fields.Count) Then
        stopReason = "Не воспроизведена материальная история совместной дуги."
        GoTo Unresolved
    End If
    weight = ElasticArcWeight(corrector, direction)
    If weight <= 0# Then
        stopReason = "Не определён масштаб нагрузки совместной дуги."
        GoTo Unresolved
    End If
    Dim continuation As New CCoupledASDJointContinuation
    Dim arcStart As Double: arcStart = mCapacityBudget.ElapsedSeconds
    continuation.Follow corrector, path, fields, trace, mCapacityPolicy, weight, STRESS_TOLERANCE, RELATIVE_TOLERANCE, _
        maximumLambda, peak + peakError
    materialConfirmed = continuation.ReadEnd(highest, lastLambda, utilization, lambdaError, endPoint, endKind, station, returnedToZero)
    reached = GeomMax(reached, highest)
    diagnostic = diagnostic & " Совместная дуга ASD; полей " & CStr(fields.Count) & "; последний lambda " & CStr(lastLambda) & _
        "; наибольший lambda " & CStr(reached) & "; использование материала " & CStr(utilization) & _
        "; оценка ошибки конечного lambda " & CStr(lambdaError) & "; точка " & CStr(endPoint) & "; станция " & CStr(station) & _
        "; начало дуги на " & CStr(arcStart) & " с; конец дуги на " & CStr(mCapacityBudget.ElapsedSeconds) & " с."
    If continuation.ReachedHigherShoulder Then
        Dim handoffIndex As Long: handoffIndex = fields.Count
        diagnostic = diagnostic & " Повторный рост выше первого максимума, передача поля " & CStr(handoffIndex) & "."
        Set guide = New CCoupledASDGuidedContinuation
        FollowSpatialTurn guide, spec, offset, direction, fields, trace, mCapacityPolicy, maximumLambda, maxIterations, _
            False, deferred, verifyInitialLoad:=True
        materialConfirmed = guide.CopyLimit(terminalLambda, terminalActual, terminalDesign, endPoint, terminalDetails)
        guide.CopyAccepted guidedFields, guidedTrace
        If Not guidedFields Is Nothing And Not guidedTrace Is Nothing Then
            If guidedFields.Count >= handoffIndex Then
                Set fields = guidedFields: Set trace = guidedTrace
                trace.ReadPoint trace.Count, fraction, lastLambda
                reached = GeomMax(reached, guide.BestLambda)
            End If
        End If
        diagnostic = diagnostic & " После передачи: полей " & CStr(fields.Count) & "; последний lambda " & CStr(lastLambda) & _
            "; наибольший lambda " & CStr(reached) & "; материальное ограничение подтверждено " & CStr(materialConfirmed) & ". " & terminalDetails
        If materialConfirmed Then endKind = cplConcreteCompression
    End If
CertifyMaterialEnd:
    If materialConfirmed Then
        If reached <= peak And lastLambda + lambdaError <= peak + peakError Then
            meta.diagnosticDetails = meta.diagnosticDetails & " | " & diagnostic
            ContinueJointAfterPeak = True
            Exit Function
        End If
        If Not guide Is Nothing Then
            Dim terminalError As Double, terminalPoint As Long, terminalStation As Long
            If guide.TerminalPeakError(terminalError, terminalPoint, terminalStation) Then
                If terminalLambda = reached And terminalLambda - terminalError > peak + peakError And _
                        terminalError <= mCapacityPolicy.PeakTolerance(terminalLambda) Then
                    peak = terminalLambda: peakError = terminalError
                    designVerified = terminalDesign
                    Set peakFields = fields: Set peakTrace = trace: peakResultants = terminalActual
                    endPoint = terminalPoint
                    meta.diagnosticDetails = meta.diagnosticDetails & " | " & diagnostic & " Максимум на материальном окончании."
                    ContinueJointAfterPeak = True
                    Exit Function
                End If
            End If
        End If
        If endKind = cplConcreteCompression Then
            Dim fine As CCoupledASDGuidedContinuation, refinedPoint As Long, refinedError As Double, peakDetails As String
            If RefinedMaterialPeak(spec, offset, direction, fields, trace, mCapacityPolicy, maximumLambda, maxIterations, _
                    reached, fine, peakFields, peakTrace, peakResultants, refinedPoint, refinedError, peakDetails, guide) Then
                peak = fine.BestLambda: peakError = refinedError
                designVerified = (fine.VerifiedDesignIndex > 0 And fine.VerifiedDesignIndex <= peakFields.Count)
                fine.CopyAccepted fields, trace
                endPoint = refinedPoint: endKind = cplConcreteCompression
                meta.diagnosticDetails = meta.diagnosticDetails & " | " & diagnostic & " | " & peakDetails
                ContinueJointAfterPeak = True
                Exit Function
            End If
        End If
        stopReason = "NumFail"
    End If
    GoTo Unresolved
Interrupted:
    Dim number As Long, origin As String, description As String
    number = Err.Number: origin = Err.Source: description = Err.Description
    If number <> vbObjectError + 1874 Or origin <> "CCoupledWallBudget" Then Err.Raise number, origin, description
    Resume Unresolved
Unresolved:
    On Error GoTo 0
    If materialSegmentActive Then
        guide.CopyAccepted guidedFields, guidedTrace
        If Not guidedFields Is Nothing And Not guidedTrace Is Nothing Then
            If guidedFields.Count >= fields.Count Then Set fields = guidedFields: Set trace = guidedTrace
        End If
        diagnostic = "Пространственное продолжение ASD остановлено после поля " & CStr(fields.Count) & "." & guide.MaterialTurnDetails
    End If
    Dim afterPeak As Boolean, descending As Boolean, greatest As Double
    If Not trace Is Nothing Then trace.ReadAcceptedStage RELATIVE_TOLERANCE, greatest, afterPeak, descending
    reached = GeomMax(reached, greatest)
    If Len(diagnostic) = 0 Then diagnostic = "Совместная дуга ASD. " & stopReason
    Set meta = New CResultMeta
    If mCapacityBudget.IsExpired Then
        meta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, _
            mCapacityPolicy.UnfinishedComment(mCapacityBudget.LimitComment, afterPeak, descending, False, materialAwaitingPeak:=materialConfirmed), diagnostic
    ElseIf returnedToZero Then
        meta.SetResult rsNumericalFailure, rcLoadPathReturnedToZero, rkCapacity, _
            mCapacityPolicy.UnfinishedComment("Достигнуто " & ChrW$(&H3BB) & " = 0. Приложена постоянная часть.", afterPeak, descending, False), diagnostic
    Else
        If Len(stopReason) = 0 Then stopReason = "NumFail"
        meta.SetSolverFailure sfcNumericalFailure, rkCapacity, _
            mCapacityPolicy.UnfinishedComment(stopReason, afterPeak, descending, False, materialAwaitingPeak:=materialConfirmed), True
        meta.diagnosticDetails = diagnostic
    End If
    capacity.InitializeCoupledUnresolved meta, loadPath, reached
End Function

' Восстанавливает материалы только до проверенной точки предела.
' При неполных полях сохраняет интегральный результат и предупреждение.
Private Sub SaveCapacityFields(ByVal capacity As CCapacityResult, ByVal solver As CCoupledNewtonSolver, _
        ByVal spec As CMaterialModelSpec, ByVal history As Collection, ByVal reinforcement As CCoupledReinforcedResponse, _
        ByVal concrete As CCoupledConcreteResponse, ByVal models As Object, ByRef target() As Double, _
        ByRef actual() As Double, ByVal fc As Double, ByVal ft As Double, Optional ByVal governingTransversePoint As Long = 0, _
        Optional ByVal producer As CCoupledNewtonSolver = Nothing)
    If Not capacity.HasUltimatePoint And Not capacity.HasSteelLimitPoint Then
        Set mRefinedPeakProducer = Nothing
        Exit Sub
    End If
    Dim warning As String, state As CSectionStateResult
    Dim restored As Boolean
    On Error GoTo CaptureFailed
    If Not history Is Nothing Then
        If Not mCapacityBudget Is Nothing Then _
            capacity.AppendCoupledSearchDiagnostic "Поиск подтверждён за " & CStr(mCapacityBudget.ElapsedSeconds) & _
                " с от начала связанного расчёта."
        If Not mRefinedPeakProducer Is Nothing Then
            restored = mRefinedPeakProducer.TryUseAcceptedOutput(mOperators, history, concrete, reinforcement)
            If restored Then Set solver = mRefinedPeakProducer
            Set mRefinedPeakProducer = Nothing
        End If
        If Not restored And Not producer Is Nothing Then
            restored = producer.TryUseAcceptedOutput(mOperators, history, concrete, reinforcement)
            If Not restored And history.Count > 1 Then
                ' Решатель независимой проверки обычно уже имеет точный префикс перед вершиной.
                If producer.MatchesAcceptedHistory(history, history.Count - 1) Then
                    If producer.ExtendObservedHistory(history, history.Count) Then _
                        restored = producer.TryUseAcceptedOutput(mOperators, history, concrete, reinforcement)
                End If
            End If
            If restored Then Set solver = producer
        End If
        If Not restored Then restored = solver.EnsureAcceptedFields(history, history.count)
    End If
    If history Is Nothing Then
        warning = "История проверенной точки недоступна для вывода полей."
    ElseIf Not restored Then
        warning = "Не удалось восстановить историю материалов в проверенной точке."
    Else
        Dim stateMeta As New CResultMeta, capacityMeta As CResultMeta
        Dim stateComment As String
        Set capacityMeta = capacity.ResultMeta
        If capacity.HasUltimatePoint Then
            stateComment = "Предельное равновесие подтверждено."
        Else
            stateComment = "Подтверждено равновесие на пределе арматуры."
        End If
        stateMeta.SetResult rsSuccess, rcNone, rkCapacity, stateComment, capacityMeta.diagnosticDetails
        Set state = CaptureAcceptedState(solver, sstCapacityState, spec, history, concrete, reinforcement, models, _
            target, actual, fc, ft, stateMeta, warning, governingTransversePoint)
    End If
    capacity.AttachCoupledState state, warning
    Exit Sub
CaptureFailed:
    Dim number As Long, origin As String, reason As String
    number = Err.Number: origin = Err.Source: reason = Err.Description
    If number <> vbObjectError + 1874 Or origin <> "CCoupledWallBudget" Then Err.Raise number, origin, reason
    capacity.AttachCoupledState Nothing, "Время истекло при подготовке полей подтверждённой точки."
End Sub

' Формулирует проверяемый механизм. Для поперечной арматуры группа и класс
' стоят в начале строки, чтобы их было видно в однострочной таблице.
Private Function SteelLimitComment(ByVal point As Long) As String
    If mOperators.TransverseGroupAt(point) > 0 Then
        SteelLimitComment = SteelControlDescription(point, True)
    Else
        SteelLimitComment = "Достигнута предельная деформация арматуры. " & SteelControlDescription(point)
    End If
End Function

' Показывает группу или стержень, класс всей ветви и координаты расчётной
' точки в осях сечения относительно центра бетонной сетки, мм. Для
' предельной точки поперечной арматуры добавляет причину после класса.
Private Function SteelControlDescription(ByVal point As Long, Optional ByVal atTransverseLimit As Boolean = False) As String
    Dim group As Long, x As Double, y As Double, weight As Double, rebarIndex As Long
    group = mOperators.TransverseGroupAt(point)
    If group = 0 Then
        rebarIndex = mOperators.RebarForPoint(point)
        SteelControlDescription = "Продольный стержень " & mSection.RebarID(rebarIndex) & ", класс " & mOperators.SteelClassAt(point)
    Else
        Dim path As CGeometryPath: Set path = mTransverse.path(group)
        SteelControlDescription = path.id & " (" & mOperators.SteelClassAt(point) & ")"
        If atTransverseLimit Then SteelControlDescription = SteelControlDescription & " — предел деформации"
    End If
    mOperators.point point, x, y, weight
    SteelControlDescription = SteelControlDescription & ", x = " & format$(x - mCenterX, "0.00") & _
        " мм, y = " & format$(y - mCenterY, "0.00") & " мм"
End Function

' Готовит независимую историю расчёта и переиспользует неизменяемые
' геометрические операторы и модели стали того же набора характеристик.
Private Function PrepareResponse(ByVal spec As CMaterialModelSpec, ByVal concrete As CCoupledConcreteResponse, _
        ByVal response As CCoupledReinforcedResponse, ByRef fc As Double, ByRef ft As Double, ByRef models As Object) As CResultMeta
    If mSection.revision <> mRevision Or mProvider.revision <> mProviderRevision Then _
        Err.Raise 5, "CCoupledSectionAnalysis", "Повторно подготовьте связанный расчёт после изменения сечения или материалов."
    If spec.concreteTension <> ctkUseDiagram Then
        Set PrepareResponse = ConfigurationError("Для связанного НДС выберите UseDiagram для растянутого бетона в модели прочности профиля.")
        Exit Function
    End If
    If spec.steelDiagram <> sdkTwoLine And (mSection.rebarCount > 0 Or mTransverse.count > 0) Then
        Set PrepareResponse = ConfigurationError("Для связанного НДС выберите TwoLine для стали в модели прочности профиля.")
        Exit Function
    End If

    On Error GoTo InvalidMaterialOrGeometry
    Dim meta As CResultMeta
    Set models = SteelModels(spec)
    fc = mProvider.ConcreteCompressionResistanceFromSpec(spec)
    ft = mProvider.ConcreteTensionResistanceFromSpec(spec)
    If mCalibratedASD Then PrepareCalibratedASD spec, fc, ft
    PrepareOperators spec, models
    Set meta = mOperators.PreparationMeta
    Set PrepareResponse = meta
    If meta.InternalStatus <> rsUnset Then Exit Function
    If Not mASDFlow Is Nothing Then
        If Abs(fc - mASDFlow.PeakStress(True)) > 0.000000000001 * GeomMax(1#, Abs(fc)) Or _
                Abs(ft - mASDFlow.PeakStress(False)) > 0.000000000001 * GeomMax(1#, Abs(ft)) Then _
            Err.Raise 5, "CCoupledSectionAnalysis", "Прочности профиля не совпадают с подготовленными спектральными ветвями бетона."
    End If
    InitializePointResponse concrete, response, fc, ft, models
    If mAutomaticActive Then
        KeepAutomaticReachedLoad
        AccountAutomaticObserver
        mAutomaticRecordedChecks = 0: mAutomaticRecordedStartedChecks = 0: mAutomaticRecordedSeconds = 0#
        Set mAutomaticObserver = New CCoupledQuadratureProgress
        Dim previousAmplitude As Double
        If Not mAutomaticFieldPredictor Is Nothing Then
            If mAutomaticFieldPredictor.IsCompatible(mOperators) Then previousAmplitude = mAutomaticDeferredAmplitude
        End If
        Dim planningTarget As Double: planningTarget = 0.75
        ' После повтора применяется общий запас0,75; новый путь обязательно проходит окончательный контроль по единичному бюджету.
        mAutomaticObserver.Initialize mOperators, concrete, mAutomaticPath, mAutomaticGuide, mAutomaticBudget, mAutomaticExternal, previousAmplitude, planningTarget
    End If
    Exit Function

InvalidMaterialOrGeometry:
    Dim number As Long, reason As String, source As String
    number = Err.number: reason = Err.description: source = Err.source
    If number = 5 Or (number >= vbObjectError + 1776 And number <= vbObjectError + 1783) Then
        Set PrepareResponse = ConfigurationError(reason)
    Else
        Err.Raise number, source, reason
    End If
End Function

' Готовит один неизменяемый ASD для набора характеристик; ключ точный, параметры профиля и провайдера внутри запуска неизменны.
' Используются та же калибровка огибающих и однократное обновление ASDConcrete3D, которое сверяется отдельно по тензорам.
Private Sub PrepareCalibratedASD(ByVal spec As CMaterialModelSpec, ByVal fc As Double, ByVal ft As Double)
    Dim key As String: key = spec.valueSetText
    If mASDFlowCache.Exists(key) Then
        Set mASDFlow = mASDFlowCache(key)
    Else
        Dim calibration As New CCoupledConcreteCalibration
        calibration.Initialize mProvider.ConcreteElasticModulusFromSpec(spec), mYieldRatio * fc, fc, ft, mPeakStrain, mGt, mGc, mLength
        Set mASDFlow = calibration.CreateASDFlow(mPoisson, True, mFlatAssemblyKernel)
        mASDFlowCache.Add key, mASDFlow
    End If
End Sub

' Инициализирует одну независимую историю бетона и стали. История использует
' общие операторы геометрии и неизменяемые диаграммы всех классов стали.
Private Sub InitializePointResponse(ByVal concrete As CCoupledConcreteResponse, ByVal response As CCoupledReinforcedResponse, _
        ByVal fc As Double, ByVal ft As Double, ByVal models As Object)
    InitializeConcrete concrete, mOperators.pointCount, fc, ft
    response.Initialize mOperators, concrete, models, mConcreteLimits
End Sub

' Применяет один и тот же закон к центральной, боковым и выходным историям.
' Параметры энергии CDP не читаются при явно переданных табличных ветвях ASD.
Private Sub InitializeConcrete(ByVal concrete As CCoupledConcreteResponse, ByVal pointCount As Long, _
        ByVal fc As Double, ByVal ft As Double)
    If mASDFlow Is Nothing Then
        concrete.Initialize pointCount, mEb, mPoisson, mYieldRatio * fc, fc, ft, mPeakStrain, mGt, mGc, mLength
    Else
        concrete.InitializeASD pointCount, mASDFlow
        If mBuildingQuadratureGuide Or mFollowingQuadratureGuide Then concrete.UseRefinedSpectralTangent
    End If
End Sub

' Подключает три материальные истории для градиента напряжений и контроля предельных деформаций.
' Распределение напряжений и деформаций по самому сечению выводится в его центральной плоскости.
Private Function CreateNewtonSolver(ByVal response As CCoupledReinforcedResponse, ByVal fc As Double, ByVal ft As Double, _
        ByVal models As Object, Optional ByVal jointCheckpoint As Boolean = False) As CCoupledNewtonSolver
    Dim plusConcrete As New CCoupledConcreteResponse, minusConcrete As New CCoupledConcreteResponse
    Dim plusResponse As New CCoupledReinforcedResponse, minusResponse As New CCoupledReinforcedResponse
    InitializePointResponse plusConcrete, plusResponse, fc, ft, models
    InitializePointResponse minusConcrete, minusResponse, fc, ft, models
    Dim solver As New CCoupledNewtonSolver
    solver.Initialize mOperators, response, mEb, plusResponse, minusResponse
    If Not mCapacityBudget Is Nothing Then
        solver.SetWallBudget mCapacityBudget
        If mCalibratedASD And Not jointCheckpoint Then solver.EnableFullASDRecovery
    Else
        solver.SetWallBudget mCombinationBudget
    End If
    If mAutomaticActive Then
        solver.SetWallBudget mAutomaticBudget
        If Not mAutomaticFieldPredictor Is Nothing Then solver.SetFieldPredictor mAutomaticFieldPredictor
    End If
    If mBuildingQuadratureGuide Then solver.BuildCapacityGuide mBuildingAdaptiveGuide
    If mBuildingQuadratureGuide Or mFollowingQuadratureGuide Then solver.UseQuadratureGuideCorrector
    Set CreateNewtonSolver = solver
End Function

' Копирует точки фактических моделей один раз для всех сочетаний этого набора.
Private Function CalibrationCurves(ByVal spec As CMaterialModelSpec, ByVal concrete As CCoupledConcreteResponse, _
        ByVal steel As Object) As CCoupledMaterialSnapshot
    Dim key As String: key = spec.valueSetText
    If mDiagramCache.Exists(key) Then
        Set CalibrationCurves = mDiagramCache(key)
    Else
        Dim snapshot As New CCoupledMaterialSnapshot
        snapshot.Initialize concrete, mEb, steel
        mDiagramCache.Add key, snapshot
        Set CalibrationCurves = snapshot
    End If
End Function

' Сохраняет осевое и пространственное поля принятой траектории. Отказ
' отдельной точки вывода сохраняет подтверждённое интегральное равновесие.
Private Function CaptureAcceptedState(ByVal solver As CCoupledNewtonSolver, ByVal stateType As ESectionStateType, ByVal spec As CMaterialModelSpec, _
        ByVal history As Collection, ByVal concrete As CCoupledConcreteResponse, ByVal reinforcement As CCoupledReinforcedResponse, _
        ByVal models As Object, ByRef target() As Double, ByRef resultants() As Double, ByVal fc As Double, ByVal ft As Double, _
        ByVal meta As CResultMeta, ByRef warning As String, Optional ByVal governingTransversePoint As Long = 0, _
        Optional ByVal transverseMeta As CResultMeta = Nothing) As CSectionStateResult
    Dim observer As New CCoupledConcreteResponse, fields As New CCoupledFieldSnapshot
    InitializeConcrete observer, mSection.concreteCount, fc, ft
    Dim budget As CCoupledWallBudget: Set budget = mCapacityBudget
    If budget Is Nothing Then Set budget = mCombinationBudget
    fields.Capture mSection, mOperators, history, observer, concrete, reinforcement, warning, budget
    Dim fieldMeta As CResultMeta: Set fieldMeta = meta.clone
    If Len(warning) > 0 Then AppendStateWarning fieldMeta, warning
    Dim eps0 As Double, kx As Double, ky As Double, Twist As Double, state As New CSectionStateResult, field() As Double
    field = history.item(history.count)
    mOperators.GeneralizedDeformation field, eps0, kx, ky, Twist
    Dim residualArea As Double, residualLength As Double
    mOperators.CopyResultantResidualScales residualArea, residualLength
    state.InitializeFromCoupled stateType, mSection, spec, target, resultants, eps0, kx, ky, Twist, fields, fieldMeta, _
        (solver.GoverningMaterialUse(True) <= 1# And meta.ResultCode <> rcCoupledSteelLimitUnresolved), residualArea, residualLength
    state.SetCoupledMaterialCurves CalibrationCurves(spec, concrete, models)
    SetTransverseControl state, solver, governingTransversePoint, transverseMeta
    Set CaptureAcceptedState = state
End Function

' Считывает напряжение и вычисляет проекцию деформации для одной точки
' принятого поля. При пределе использует точку, определившую арматурный критерий.
Private Sub SetTransverseControl(ByVal state As CSectionStateResult, ByVal solver As CCoupledNewtonSolver, _
        ByVal requiredPoint As Long, ByVal criterion As CResultMeta)
    Dim point As Long, side As Long, utilization As Double
    utilization = solver.AcceptedSteelControl(True, point, side, requiredPoint)
    If point = 0 Then Exit Sub
    Dim strain As Double, limit As Double, stress As Double
    solver.ReadAcceptedSteelAt point, side, strain, limit, stress
    state.SetCoupledTransverseControl SteelControlDescription(point) & ", станция " & CStr(side), _
        utilization, stress, strain, limit, criterion
End Sub

' Определяет результат одной группы стали независимо от результата другой группы.
Private Function DirectSteelCriterion(ByVal utilization As Double, ByVal point As Long, ByVal unresolved As Boolean, _
        ByVal failureCode As EResultCode, ByVal side As Long) As CResultMeta
    Dim meta As New CResultMeta
    If point = 0 Then
        meta.SetNotApplicable rkDirectState
    ElseIf unresolved Then
        meta.SetResult rsNumericalFailure, rcCoupledSteelLimitUnresolved, rkDirectState, _
            "Сторона предела деформации этой группы стали численно не различима."
    ElseIf utilization > 1# Then
        meta.SetResult rsCheckFailed, failureCode, rkDirectState, _
            SteelLimitComment(point) & ", станция " & CStr(side) & ". Использование по деформации " & format$(utilization, "0.000") & "."
    Else
        meta.SetResult rsSuccess, rcNone, rkDirectState
    End If
    Set DirectSteelCriterion = meta
End Function

' Добавляет предупреждение о поле, сохраняя статус физической проверки.
Private Sub AppendStateWarning(ByVal meta As CResultMeta, ByVal warning As String)
    Dim comment As String: comment = Trim$(meta.resultComment & " " & warning)
    If meta.InternalStatus = rsSuccess Then
        meta.SetResult rsSuccessWithWarning, meta.ResultCode, meta.resultKind, comment, meta.diagnosticDetails
    Else
        meta.resultComment = comment
    End If
End Sub

' Готовит операторы с модулями фактически назначенных моделей. Профили
' с одним набором материалов переиспользуют готовые операторы запуска.
Private Sub PrepareOperators(ByVal spec As CMaterialModelSpec, ByVal models As Object)
    Dim key As String: key = spec.valueSetText
    mEb = mProvider.ConcreteElasticModulusFromSpec(spec)
    If Not mASDFlow Is Nothing Then
        If mEb <> mASDFlow.modulus Then Err.Raise 5, "CCoupledSectionAnalysis", _
            "Модуль бетона профиля не совпадает с модулем подготовленного спектрального закона."
    End If
    If mOperatorCache.Exists(key) Then
        Set mOperators = mOperatorCache(key)
    Else
        Dim budget As CCoupledWallBudget, target As Long
        If mPrepareUserContourPlan Then
            target = mUserForcePointTarget: Set budget = mCapacityBudget
            If budget Is Nothing Then Set budget = mCombinationBudget
        End If
        Dim prepared As New CCoupledElasticState
        prepared.PrepareModel mSection, mEb, mPoisson, mDiscretization.spansX, mDiscretization.spansY, _
            mDiscretization.pointsPerSpan, mTransverse, SteelModels:=models, importedGrade:=mSteelClass, _
            useFullSpanGauss5:=mDiscretization.useFullSpanGauss5, includeBoundaryPoints:=mDiscretization.includeBoundaryPoints, _
            integrationGuide:=mDiscretization.integrationGuide, boundaryPointTarget:=mDiscretization.boundaryPointTarget, _
            contourPlan:=mContourPlan, userForcePointTarget:=target, budget:=budget
        prepared.UseFlatAssemblyKernel mFlatAssemblyKernel
        If mPrepareUserContourPlan Then
            Set mContourPlan = prepared.ContourPlan
            mPrepareUserContourPlan = False
        End If
        mOperatorCache.Add key, prepared
        Set mOperators = prepared
    End If
End Sub

' Показывает число фактических пакетных сборок за текущий расчёт.
Friend Property Get FlatAssemblyBatches() As Long
    If Not mFlatAssemblyKernel Is Nothing Then FlatAssemblyBatches = mFlatAssemblyKernel.Batches
End Property

' Считает проектирование уравнений, выполненное проверенным модулем.
Friend Property Get NativeProjectionCalls() As Long
    If Not mFlatAssemblyKernel Is Nothing Then NativeProjectionCalls = mFlatAssemblyKernel.Projections
End Property

' Возвращает число спектральных касательных, собранных проверенной библиотекой.
Friend Property Get NativeSpectralTangentCalls() As Long
    If Not mFlatAssemblyKernel Is Nothing Then NativeSpectralTangentCalls = mFlatAssemblyKernel.SpectralTangents
End Property

' Возвращает число полей, для которых проверенная библиотека подготовила деформации точек.
Friend Property Get NativePointStrainBatches() As Long
    If Not mFlatAssemblyKernel Is Nothing Then NativePointStrainBatches = mFlatAssemblyKernel.PointStrainBatches
End Property

' Возвращает число наборов спектральных проекторов, подготовленных библиотекой.
Friend Property Get NativeProjectorSets() As Long
    If Not mFlatAssemblyKernel Is Nothing Then NativeProjectorSets = mFlatAssemblyKernel.ProjectorSets
End Property

' Запоминает место задания класса для сообщения при отсутствии его модели.
Private Sub RegisterSteelClass(ByVal grade As String, ByVal inputLocation As String)
    If Len(grade) = 0 Then Err.Raise vbObjectError + 1780, "CCoupledSectionAnalysis", _
        "Укажите класс арматуры в геометрии сечения (" & inputLocation & ")."
    If Not mSteelReferences.Exists(grade) Then mSteelReferences.Add grade, inputLocation
End Sub

' Возвращает только применённые классы для набора характеристик профиля.
' Ошибка строки одного набора не мешает использованию другого набора.
Private Function SteelModels(ByVal spec As CMaterialModelSpec) As Object
    Dim key As String: key = spec.valueSetText
    If mSteelCache.Exists(key) Then Set SteelModels = mSteelCache(key): Exit Function

    Dim available As Object
    If Not mSupplementarySteel Is Nothing Then
        If mSupplementarySteel.Exists(key) Then Set available = mSupplementarySteel(key)
    End If
    Dim models As Object: Set models = CreateObject("Scripting.Dictionary")
    models.CompareMode = vbTextCompare
    Dim grade As Variant, model As CCoupledSteelModel
    For Each grade In mSteelReferences.keys
        If StrComp(CStr(grade), mSteelClass, vbTextCompare) = 0 Then
            Set model = PrimarySteelModel(spec)
        Else
            Set model = SupplementarySteelModel(available, CStr(grade), key)
        End If
        models.Add grade, model
    Next grade
    mSteelCache.Add key, models
    Set SteelModels = models
End Function

' Использует штатную двухлинейную диаграмму для явно сопоставленного класса.
Private Function PrimarySteelModel(ByVal spec As CMaterialModelSpec) As CCoupledSteelModel
    Dim es As Double, slope As Double, model As New CCoupledSteelModel
    es = mProvider.SteelElasticModulusFromSpec(spec)
    If mProvider.steelParameters.esc <> es Then Err.Raise vbObjectError + 1780, "CCoupledSectionAnalysis", _
        "Для связанного расчёта задайте одинаковый модуль Es при растяжении и сжатии (rngSteelMaterialParameters)."
    slope = mProvider.plateauSlopeFactor * es
    model.Initialize es, mProvider.SteelTensionResistanceFromSpec(spec), _
        mProvider.SteelCompressionResistanceFromSpec(spec), slope, slope, _
        mProvider.SteelTensionLimitFromSpec(spec), -mProvider.SteelCompressionLimitFromSpec(spec) ' Поставщик возвращает знаковый предел сжатия.
    Set PrimarySteelModel = model
End Function

' Объясняет отсутствие диаграммы с указанием класса, профиля и геометрии.
Private Function SupplementarySteelModel(ByVal available As Object, ByVal grade As String, ByVal key As String) As CCoupledSteelModel
    If Not available Is Nothing Then
        If available.Exists(grade) Then
            If Not IsObject(available(grade)) Then Err.Raise vbObjectError + 1780, "CCoupledSectionAnalysis", CStr(available(grade))
            Set SupplementarySteelModel = available(grade)
            Exit Function
        End If
    End If
    Err.Raise vbObjectError + 1780, "CCoupledSectionAnalysis", _
        "Для класса «" & grade & "» (" & mSteelReferences(grade) & ") заполните строку " & key & " в rngCoupledSteelClasses на Config."
End Function

' Собирает Offset и Base по флагам в точке приложения и приводит обе части к центру интегрирования.
Private Function BuildPath(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        Optional ByRef noDirectionReason As String = vbNullString) As CLoadPathVector
    Dim descriptor As New CLoadPathDescriptor
    loadPath = descriptor.CombinationKey(loadPath)
    If Len(loadPath) = 0 Then Err.Raise 5, "CCoupledSectionAnalysis", descriptor.LoadPathChoices
    descriptor.InitializeFromLoadState loadPath, loads
    noDirectionReason = descriptor.MissingSpatialLoadReason
    Set BuildPath = descriptor.SpatialVectorAboutPoint(loads, mCenterX, mCenterY)
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Передаёт фактическую траекторию ядра для сверки её шести усилий без решения НДС.
Friend Function TestCenteredLoadPath(ByVal loads As CSectionLoadState, ByVal loadPath As String) As CLoadPathVector
    Set TestCenteredLoadPath = BuildPath(loads, loadPath)
End Function

' Возвращает исправляемую пользователем причину отсутствия связанного решения.
Private Function ConfigurationError(ByVal reason As String) As CResultMeta
    Dim meta As New CResultMeta
    meta.SetResult rsInvalidConfiguration, rcInvalidConfiguration, rkDirectState, reason
    Set ConfigurationError = meta
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Ведёт отдельную траекторию от нулевой истории и интегрирует принятые
' напряжения относительно точки приложения нагрузки, в Н и Н·мм.
Friend Sub TestIntegratedState(ByVal loads As CSectionLoadState, ByVal spec As CMaterialModelSpec, _
        ByVal factor As Double, ByRef resultants() As Double, ByRef shear() As Double, ByRef activePoints As Long)
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse
    Dim fc As Double, ft As Double, meta As CResultMeta, models As Object
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Err.Raise 5, "TestIntegratedState", meta.resultComment

    Dim solver As CCoupledNewtonSolver, continuation As New CCoupledLoadContinuation, path As CLoadPathVector
    Set path = BuildPath(loads, "Auto")
    Set solver = CreateNewtonSolver(response, fc, ft, models)
    continuation.Initialize solver, path, INITIAL_STEPS, STEP_ATTEMPTS, mMaxIterations, STRESS_TOLERANCE, RELATIVE_TOLERANCE
    If Not continuation.advance(factor) Then
        Set meta = continuation.ResultMeta
        Err.Raise 5, "TestIntegratedState", meta.resultComment & " " & meta.diagnosticDetails
    End If
    If continuation.acceptedLambda <> factor Or response.AcceptedSteelUtilization > 1# Then _
        Err.Raise 5, "TestIntegratedState", "Целевая нагрузка не подтверждена при допустимой деформации арматуры."

    Dim bulkCount As Long: bulkCount = mOperators.ConcretePointCount
    ReDim resultants(1 To 6): ReDim shear(1 To 2, 1 To bulkCount): activePoints = 0
    Dim point As Long, x As Double, y As Double, weight As Double, normal As Double, tx As Double, ty As Double
    Dim stress(1 To 6) As Double, projection(1 To 6) As Double, steel As Double, tension As Double, compression As Double
    For point = 1 To mOperators.pointCount
        mOperators.point point, x, y, weight
        concrete.CopyAcceptedStress point, stress
        normal = stress(3): tx = stress(5): ty = stress(6)
        If point <= bulkCount Then
            shear(1, point) = tx: shear(2, point) = ty
            concrete.AcceptedPointDamage point, tension, compression
            If tension > 0# Or compression > 0# Then activePoints = activePoints + 1
        Else
            mOperators.steelProjection point, projection
            steel = response.AcceptedSteelStress(point)
            normal = steel * projection(3) - normal ' Арматура заменяет бетон в этой точке.
            tx = steel * projection(5) - tx: ty = steel * projection(6) - ty
        End If
        x = x - loads.loadReferenceX: y = y - loads.loadReferenceY
        resultants(1) = resultants(1) + weight * normal
        resultants(2) = resultants(2) + weight * y * normal
        resultants(3) = resultants(3) + weight * x * normal ' Рабочий знак My соответствует +x·sigmaz.
        resultants(4) = resultants(4) + weight * (x * ty - y * tx)
        resultants(5) = resultants(5) + weight * tx
        resultants(6) = resultants(6) + weight * ty
    Next point
End Sub

' Передаёт наблюдателю независимые копии подтверждённого пути и метаданных.
' Наблюдение не назначает физический предел; при отсутствии получателя память для снимка не выделяется.
Private Sub ReportAcceptedProgress(ByVal progress As ICoupledContinuationProgress, ByVal fields As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal meta As CResultMeta)
    If progress Is Nothing Or fields Is Nothing Or trace Is Nothing Then Exit Sub
    If fields.count <> trace.count Then Err.Raise 5, "CCoupledSectionAnalysis", "Поля наблюдаемого пути не совпадают с его нагрузочной историей."
    Dim snapshot As New Collection, index As Long, field() As Double
    For index = 1 To fields.count
        field = fields.item(index): snapshot.Add field
    Next index
    Dim snapshotTrace As CCoupledLoadTrace, snapshotMeta As CResultMeta
    Set snapshotTrace = trace.CopyPrefix(trace.count): Set snapshotMeta = meta.clone
    progress.report snapshot, snapshotTrace, snapshotMeta
End Sub

' Называет фактически определившее материальное ограничение, не выдавая бетонную точку за стержень.
Private Function MaterialLimitComment(ByVal point As Long, ByVal kind As ECoupledPhysicalLimitKind) As String
    If kind = cplSteel Then MaterialLimitComment = SteelLimitComment(point): Exit Function
    If mConcreteLimits Is Nothing Then Err.Raise 5, "CCoupledSectionAnalysis", "Не подготовлены явные ограничения бетона."
    MaterialLimitComment = CoupledPhysicalLimitText("Достигнута предельная деформация арматуры. ", kind) & _
        MaterialControlDescription(point, kind) & ". Предел эквивалентной полной деформации: " & _
        CStr(mConcreteLimits.LimitStrain(kind = cplConcreteCompression))
End Function

' Привязывает бетонное событие к фактической точке квадратуры в осях сечения.
Private Function MaterialControlDescription(ByVal point As Long, ByVal kind As ECoupledPhysicalLimitKind) As String
    If kind = cplSteel Then MaterialControlDescription = SteelControlDescription(point): Exit Function
    Dim x As Double, y As Double, weight As Double
    mOperators.point point, x, y, weight
    MaterialControlDescription = "Бетонная точка квадратуры " & CStr(point) & ", x = " & _
        format$(x - mCenterX, "0.00") & " мм, y = " & format$(y - mCenterY, "0.00") & " мм"
End Function

























' Выполняет обычный поиск предела с отдельными повторными ветвями при уточнении квадратуры.
' Границы материала, критерии пика и выбранная траектория сохраняются в общем фиксированном решателе.
Private Function SolveCapacityCore(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByVal initialLambda As Double, ByVal maximumLambda As Double, _
        ByVal LambdaTolerance As Double, ByVal maxIterations As Long, _
        Optional ByRef acceptedTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing, _
        Optional ByVal relativeLambdaTolerance As Double = 0#) As CCapacityResult
    If Not mAutomaticIntegration Then
        Set SolveCapacityCore = SolveCapacityFixedWithGuide(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, acceptedTrace, progress, relativeLambdaTolerance)
        Exit Function
    End If
    Dim originalDiscretization As CCoupledDiscretization, originalCache As Object
    Set originalDiscretization = mDiscretization: Set originalCache = mOperatorCache
    On Error GoTo Failed
    Set mAutomaticExternal = progress
    Dim attempt As Long, restart As Boolean, result As CCapacityResult, reason As String
    If Not BeginAutomaticIntegration(loads, loadPath, spec) Then
        Set result = SolveCapacityFixed(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, acceptedTrace, progress, relativeLambdaTolerance)
        GoTo Finished
    End If
    For attempt = 1 To 8
        mAutomaticBudget.RequireAvailable
        restart = False
        If TryAutomaticCapacityAttempt(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, _
                acceptedTrace, progress, relativeLambdaTolerance, result, restart, reason) Then
            GoTo Finished
        End If
        If Not restart Then Exit For
        ApplyAutomaticGuide mAutomaticObserver.SuggestedGuide
        mAutomaticRebuilds = mAutomaticRebuilds + 1
    Next attempt
    If Len(reason) = 0 Then reason = "Достигнут предел повторов уточнения квадратуры."
    Set result = UnresolvedAutomaticCapacity(loadPath, reason)
    Set acceptedTrace = mAutomaticLastTrace
    GoTo Finished
Failed:
    reason = Err.description: Err.Clear
    Set result = UnresolvedAutomaticCapacity(loadPath, reason)
    Set acceptedTrace = mAutomaticLastTrace
Finished:
    On Error GoTo 0
    If mAutomaticActive Then
        AccountAutomaticObserver
        If result.IsCoupledSearch Then result.AppendCoupledSearchDiagnostic AutomaticIntegrationDetails(True)
        If result.ResultMeta.InternalStatus = rsTimeOut Then RestoreVerifiedReachedLoad result, loadPath, acceptedTrace
    End If
    RestoreAutomaticIntegration originalDiscretization, originalCache
    Set SolveCapacityCore = result
End Function

' Выполняет расчёт заданного сочетания с тем же контролем интегрирования и независимыми повторными историями.
Private Function SolveTargetCore(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByRef field() As Double, ByRef resultants() As Double, _
        Optional ByVal captureFields As Boolean = False, Optional ByRef acceptedState As CSectionStateResult = Nothing, _
        Optional ByRef acceptedTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing) As CResultMeta
    If Not mAutomaticIntegration Then
        Set SolveTargetCore = SolveTargetFixed(loads, loadPath, spec, field, resultants, captureFields, acceptedState, acceptedTrace, progress)
        Exit Function
    End If
    Dim originalDiscretization As CCoupledDiscretization, originalCache As Object
    Set originalDiscretization = mDiscretization: Set originalCache = mOperatorCache
    On Error GoTo Failed
    Set mAutomaticExternal = progress
    If Not BeginAutomaticIntegration(loads, loadPath, spec) Then
        Set SolveTargetCore = SolveTargetFixed(loads, loadPath, spec, field, resultants, captureFields, acceptedState, acceptedTrace, progress)
        GoTo Finished
    End If
    Dim attempt As Long, restart As Boolean, result As CResultMeta, reason As String
    For attempt = 1 To 8
        mAutomaticBudget.RequireAvailable
        restart = False
        If TryAutomaticTargetAttempt(loads, loadPath, spec, field, resultants, captureFields, acceptedState, acceptedTrace, progress, result, restart, reason) Then
            Set SolveTargetCore = result
            GoTo Finished
        End If
        If Not restart Then Exit For
        ApplyAutomaticGuide mAutomaticObserver.SuggestedGuide
        mAutomaticRebuilds = mAutomaticRebuilds + 1
    Next attempt
    If Len(reason) = 0 Then reason = "Достигнут предел повторов уточнения квадратуры."
    GoTo unresolved
Failed:
    reason = Err.description: Err.Clear
unresolved:
    Erase field: Erase resultants: Set acceptedState = Nothing: Set acceptedTrace = Nothing
    Dim meta As New CResultMeta
    If mCombinationBudget.IsExpired Then
        Set meta = DirectTimeOut()
    Else
        meta.SetSolverFailure sfcNumericalFailure, rkDirectState, "Точность автоматического интегрирования не подтверждена. " & reason, True
    End If
    meta.diagnosticDetails = AutomaticIntegrationDetails
    Set SolveTargetCore = meta
Finished:
    RestoreAutomaticIntegration originalDiscretization, originalCache
End Function

' Готовит исходный план без рассчитанного поля и один общий бюджет всей операции.
Private Function BeginAutomaticIntegration(ByVal loads As CSectionLoadState, ByVal loadPath As String, ByVal spec As CMaterialModelSpec) As Boolean
    If mAutomaticActive Then Err.Raise 5, "CCoupledSectionAnalysis", "Автоматический расчёт не допускает вложенного запуска."
    If mCapacityBudget Is Nothing Then
        Set mAutomaticBudget = mCombinationBudget
    Else
        Set mAutomaticBudget = mCapacityBudget
    End If
    mAutomaticStartedAt = mAutomaticBudget.ElapsedSeconds
    Set mAutomaticFieldPredictor = Nothing: mAutomaticWarmUses = 0
    Set mAutomaticObserver = Nothing: Set mAutomaticLastFields = Nothing: Set mAutomaticLastTrace = Nothing
    mAutomaticReachedLambda = -1#: Set mAutomaticReachedTrace = Nothing
    mAutomaticControlSeconds = 0#: mAutomaticRebuilds = 0: mAutomaticChecks = 0: mAutomaticStartedChecks = 0
    mAutomaticVerified = False: mAutomaticRatio = 0#
    Dim reason As String: Set mAutomaticPath = BuildPath(loads, loadPath, reason)
    If Len(reason) > 0 Then Exit Function
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse, models As Object
    Dim fc As Double, ft As Double, meta As CResultMeta
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Exit Function
    Dim planner As New CCoupledAdaptiveQuadrature
    Set mAutomaticGuide = planner.CreateInitialGuide(mOperators)
    mAutomaticActive = True
    ApplyAutomaticGuide mAutomaticGuide
    BeginAutomaticIntegration = True
End Function

' Меняет только неизменяемую квадратуру; кэш другого плана исключается целиком, модели стали и материала не меняются.
Private Sub ApplyAutomaticGuide(ByVal guide As CCoupledIntegrationGuide)
    If guide Is Nothing Then Err.Raise 5, "CCoupledSectionAnalysis", "Для повторного решения не получен план квадратуры."
    KeepAutomaticReachedLoad
    mAutomaticDeferredAmplitude = 0#
    If mAutomaticFieldPrediction Then
        If Not mAutomaticFieldPredictor Is Nothing Then mAutomaticWarmUses = mAutomaticWarmUses + mAutomaticFieldPredictor.UseCount
        Set mAutomaticFieldPredictor = Nothing
        If Not mAutomaticLastFields Is Nothing Then
            If mAutomaticLastFields.count >= 2 Then
                Set mAutomaticFieldPredictor = New CCoupledFieldPredictor
                mAutomaticFieldPredictor.Initialize mOperators, mAutomaticLastFields, mAutomaticLastTrace, mAutomaticPath
                If Not mAutomaticObserver Is Nothing Then
                    If mAutomaticObserver.SuggestedHistoryVerified Then mAutomaticDeferredAmplitude = mAutomaticFieldPredictor.MaximumPhysicalAmplitude
                End If
            End If
        End If
    End If
    Dim prepared As New CCoupledDiscretization
    prepared.Initialize mDiscretization.spansX, mDiscretization.spansY, 5, True, mDiscretization.includeBoundaryPoints, guide, mDiscretization.boundaryPointTarget
    Set mAutomaticObserver = Nothing: Set mCapacityActiveBranch = Nothing
    Set mDiscretization = prepared: Set mAutomaticGuide = guide
    Set mOperatorCache = CreateObject("Scripting.Dictionary")
End Sub

' Возвращает исходную подготовку для следующего сочетания; последний фактический оператор остаётся доступен для вывода.
Private Sub RestoreAutomaticIntegration(ByVal original As CCoupledDiscretization, ByVal originalCache As Object)
    mAutomaticActive = False
    Set mAutomaticReachedTrace = Nothing: Set mAutomaticBudget = Nothing
    Set mDiscretization = original: Set mOperatorCache = originalCache
End Sub

' Сохраняет достигнутую нагрузку одной операции Auto при смене наблюдателя и силовой квадратуры.
Private Sub KeepAutomaticReachedLoad()
    If mCapacityBudget Is Nothing Or mAutomaticObserver Is Nothing Then Exit Sub
    mAutomaticObserver.KeepVerifiedReach mAutomaticReachedLambda, mAutomaticReachedTrace
End Sub

' При истечении времени возвращает лучшую проверенную нагрузку и её траекторию.
Private Sub RestoreVerifiedReachedLoad(ByVal result As CCapacityResult, ByVal loadPath As String, ByRef trace As CCoupledLoadTrace)
    KeepAutomaticReachedLoad
    If mAutomaticReachedTrace Is Nothing Then Exit Sub
    If result.HasConfirmedLowerBound Then
        If result.ConfirmedLowerLambda >= mAutomaticReachedLambda Then Exit Sub
    End If
    Dim meta As CResultMeta: Set meta = result.ResultMeta
    result.InitializeCoupledUnresolved meta, loadPath, mAutomaticReachedLambda
    result.AppendCoupledSearchDiagnostic "Сохранена наибольшая нагрузка, для которой пройдены равновесие и контроль квадратуры."
    Set trace = mAutomaticReachedTrace
End Sub

' Подключает наблюдение только после подготовки реального материала и текущего плана.
Private Function AutomaticProgress(ByVal external As ICoupledContinuationProgress) As ICoupledContinuationProgress
    If mAutomaticActive Then Set AutomaticProgress = mAutomaticObserver Else Set AutomaticProgress = external
End Function

' Сохраняет соответствующие друг другу поля и параметры выбранной попытки поиска.
Private Sub KeepAutomaticHistory(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace)
    If Not mAutomaticActive Then Exit Sub
    Set mAutomaticLastFields = fields: Set mAutomaticLastTrace = trace
End Sub

' Проверяет результат обычного поиска; сигнал уточнения не превращается в материальный отказ.
Private Function TryAutomaticCapacityAttempt(ByVal loads As CSectionLoadState, ByVal loadPath As String, ByVal spec As CMaterialModelSpec, _
        ByVal initialLambda As Double, ByVal maximumLambda As Double, ByVal LambdaTolerance As Double, ByVal maxIterations As Long, _
        ByRef trace As CCoupledLoadTrace, ByVal progress As ICoupledContinuationProgress, ByVal relativeLambdaTolerance As Double, _
        ByRef result As CCapacityResult, ByRef restart As Boolean, ByRef reason As String) As Boolean
    On Error GoTo Stopped
    Set result = SolveCapacityFixed(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, trace, progress, relativeLambdaTolerance)
    If result.ResultMeta.InternalStatus = rsTimeOut Then
        Dim lower As Double: lower = -1#
        If Not mAutomaticObserver Is Nothing And result.HasConfirmedLowerBound Then _
            lower = mAutomaticObserver.VerifiedLowerLambda(result.ConfirmedLowerLambda)
        result.InitializeCoupledUnresolved result.ResultMeta, loadPath, lower
        TryAutomaticCapacityAttempt = True
        Exit Function
    End If
    If mAutomaticObserver Is Nothing Then
        TryAutomaticCapacityAttempt = True
        Exit Function
    End If
    If mAutomaticLastFields Is Nothing Then Set mAutomaticLastFields = mAutomaticObserver.AcceptedFields
    If mAutomaticLastTrace Is Nothing Then Set mAutomaticLastTrace = mAutomaticObserver.acceptedTrace
    mAutomaticObserver.VerifyFinal mAutomaticLastFields, mAutomaticLastTrace
    mAutomaticVerified = True: mAutomaticRatio = mAutomaticObserver.MaximumErrorRatio
    TryAutomaticCapacityAttempt = True
    Exit Function
Stopped:
    Dim number As Long: number = Err.number: reason = Err.description: Err.Clear
    If Not mAutomaticObserver Is Nothing Then
        Set mAutomaticLastFields = mAutomaticObserver.AcceptedFields: Set mAutomaticLastTrace = mAutomaticObserver.acceptedTrace
        AccountAutomaticObserver
        mAutomaticRatio = mAutomaticObserver.MaximumErrorRatio
    End If
    restart = (number = vbObjectError + 1875)
End Function

' Проверяет весь фактически принятый путь заданного сочетания, включая постоянную часть нагрузки.
Private Function TryAutomaticTargetAttempt(ByVal loads As CSectionLoadState, ByVal loadPath As String, ByVal spec As CMaterialModelSpec, _
        ByRef field() As Double, ByRef resultants() As Double, ByVal captureFields As Boolean, _
        ByRef state As CSectionStateResult, ByRef trace As CCoupledLoadTrace, ByVal progress As ICoupledContinuationProgress, _
        ByRef result As CResultMeta, ByRef restart As Boolean, ByRef reason As String) As Boolean
    On Error GoTo Stopped
    Set result = SolveTargetFixed(loads, loadPath, spec, field, resultants, captureFields, state, trace, progress)
    If mAutomaticObserver Is Nothing Then
        TryAutomaticTargetAttempt = True
        Exit Function
    End If
    If mAutomaticLastFields Is Nothing Then Set mAutomaticLastFields = mAutomaticObserver.AcceptedFields
    If mAutomaticLastTrace Is Nothing Then Set mAutomaticLastTrace = mAutomaticObserver.acceptedTrace
    mAutomaticObserver.VerifyFinal mAutomaticLastFields, mAutomaticLastTrace
    mAutomaticVerified = True: mAutomaticRatio = mAutomaticObserver.MaximumErrorRatio
    AccountAutomaticObserver
    result.diagnosticDetails = result.diagnosticDetails & " | " & AutomaticIntegrationDetails
    TryAutomaticTargetAttempt = True
    Exit Function
Stopped:
    Dim number As Long: number = Err.number: reason = Err.description: Err.Clear
    If Not mAutomaticObserver Is Nothing Then
        Set mAutomaticLastFields = mAutomaticObserver.AcceptedFields: Set mAutomaticLastTrace = mAutomaticObserver.acceptedTrace
        AccountAutomaticObserver
        mAutomaticRatio = mAutomaticObserver.MaximumErrorRatio
    End If
    restart = (number = vbObjectError + 1875)
End Function

' Возвращает неподтверждённую точность как вычислительный результат, не выдавая дискретный предел за проверенную несущую способность.
Private Function UnresolvedAutomaticCapacity(ByVal loadPath As String, ByVal reason As String) As CCapacityResult
    If Not mCapacityBudget Is Nothing Then
        If mCapacityBudget.IsExpired Then
            Set UnresolvedAutomaticCapacity = InterruptedCapacity(loadPath, reason, mAutomaticLastTrace)
            Exit Function
        End If
    End If
    Dim meta As New CResultMeta, result As New CCapacityResult
    meta.SetSolverFailure sfcNumericalFailure, rkCapacity, "Точность квадратуры не подтверждена.", True
    meta.diagnosticDetails = "Причина остановки: " & reason
    result.InitializeCoupledUnresolved meta, loadPath
    Set UnresolvedAutomaticCapacity = result
End Function

' Описывает фактические проверки и повторы текущего расчёта без подмены ими физического критерия предела.
Private Function AutomaticIntegrationDetails(Optional ByVal includeCapacityTiming As Boolean = False) As String
    Dim points As Long
    If Not mOperators Is Nothing Then
        Dim point As Long, x As Double, y As Double, weight As Double
        For point = 1 To mOperators.ConcretePointCount
            mOperators.point point, x, y, weight
            If weight > 0# Then points = points + 1
        Next point
    End If
    AutomaticIntegrationDetails = "Автоматическая квадратура: силовых точек " & CStr(points) & _
        "; проверок " & CStr(mAutomaticChecks) & "; повторов из нулевой истории " & CStr(mAutomaticRebuilds) & _
        "; индикатор/бюджет " & CStr(mAutomaticRatio) & "; окончательный контроль " & CStr(mAutomaticVerified) & "; контроль и подбор, с " & CStr(mAutomaticControlSeconds) & "."
    If includeCapacityTiming Then
        Dim elapsed As Double: elapsed = mAutomaticBudget.ElapsedSeconds - mAutomaticStartedAt
        AutomaticIntegrationDetails = AutomaticIntegrationDetails & " Начато проверок " & CStr(mAutomaticStartedChecks) & _
            "; решение и подготовка, с " & CStr(GeomMax(0#, elapsed - mAutomaticControlSeconds)) & "."
    End If
    If mAutomaticFieldPrediction Then
        Dim used As Long: used = mAutomaticWarmUses
        If Not mAutomaticFieldPredictor Is Nothing Then used = used + mAutomaticFieldPredictor.UseCount
        AutomaticIntegrationDetails = AutomaticIntegrationDetails & " Прогнозов поля для новых итераций: " & CStr(used) & "."
    End If
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Передаёт фактически использованный оператор для согласованного экспорта численных доказательств.
Friend Property Get TestActualOperators() As CCoupledElasticState
    Set TestActualOperators = mOperators
End Property

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Передаёт последнюю выбранную или остановленную принятую историю без повторного решения.
Friend Property Get TestAutomaticFields() As Collection
    Set TestAutomaticFields = mAutomaticLastFields
End Property

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Передаёт параметры той же принятой истории для точной записи исходных шести усилий.
Friend Property Get TestAutomaticTrace() As CCoupledLoadTrace
    Set TestAutomaticTrace = mAutomaticLastTrace
End Property




' Добавляет только ещё не учтённые проверки каждой попытки, включая внутренний холодный повтор фиксированного решателя.
Private Sub AccountAutomaticObserver()
    If mAutomaticObserver Is Nothing Then Exit Sub
    mAutomaticChecks = mAutomaticChecks + mAutomaticObserver.CheckCount - mAutomaticRecordedChecks
    mAutomaticStartedChecks = mAutomaticStartedChecks + mAutomaticObserver.StartedCheckCount - mAutomaticRecordedStartedChecks
    mAutomaticControlSeconds = mAutomaticControlSeconds + mAutomaticObserver.ControlSeconds - mAutomaticRecordedSeconds
    mAutomaticRecordedChecks = mAutomaticObserver.CheckCount: mAutomaticRecordedStartedChecks = mAutomaticObserver.StartedCheckCount
    mAutomaticRecordedSeconds = mAutomaticObserver.ControlSeconds
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Передаёт именно использованный неизменяемый план для сохранения принятого префикса до возможной остановки.
Friend Property Get TestActualIntegrationGuide() As CCoupledIntegrationGuide
    Set TestActualIntegrationGuide = mAutomaticGuide
End Property










' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает тот же подготовленный отклик и решатель для отдельной замороженной цели без поиска траектории.
Friend Sub TestPreparedFrozenSolver(ByVal spec As CMaterialModelSpec, ByRef solver As CCoupledNewtonSolver, _
        ByRef response As CCoupledReinforcedResponse, ByRef operators As CCoupledElasticState)
    Dim concrete As New CCoupledConcreteResponse, models As Object, fc As Double, ft As Double, meta As CResultMeta
    Set response = New CCoupledReinforcedResponse
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Err.Raise 5, "TestPreparedFrozenSolver", meta.resultComment
    Set operators = mOperators: Set solver = CreateNewtonSolver(response, fc, ft, models)
End Sub






' Фиксирует критерий остановки перед расчётом без обращения к Excel; процент используется только при включённом режиме.
Friend Sub ConfigureCapacityTermination(ByVal stopAtFirstPeak As Boolean, Optional ByVal requiredDropPercent As Double = 5#, Optional ByVal fullBranchSeconds As Double = 240#)
    Dim policy As New CCoupledSearchAccuracy
    policy.Initialize 0.1, stopAtFirstPeak:=stopAtFirstPeak, requiredDropPercent:=requiredDropPercent, fullBranchSeconds:=fullBranchSeconds
    mCapacityFullSeconds = policy.MaximumSearchSeconds
    mCapacityStopAfterPeak = stopAtFirstPeak
    If stopAtFirstPeak Then mCapacityPeakDropPercent = policy.PeakDropPercent Else mCapacityPeakDropPercent = 0#
End Sub

' Выполняет один полный поиск с общим неизменяемым бюджетом всех повторов, квадратур и материальных шагов.





' Возвращает физический вид активного деформационного ограничения без численных подробностей.
Private Function ShortMaterialStop(ByVal point As Long, ByVal kind As ECoupledPhysicalLimitKind, Optional ByVal steelStrain As Double = 0#) As String
    Select Case kind
        Case cplSteel
            Dim measure As String: measure = "деформации"
            If steelStrain > 0# Then measure = "растяжения"
            If steelStrain < 0# Then measure = "сжатия"
            If mOperators.TransverseGroupAt(point) > 0 Then
                ShortMaterialStop = "Предел " & measure & " хомута."
            Else
                ShortMaterialStop = "Предел " & measure & " продольной арматуры."
            End If
        Case cplConcreteCompression: ShortMaterialStop = "Предел деформации бетона при сжатии."
        Case cplConcreteTension: ShortMaterialStop = "Предел деформации бетона при растяжении."
        Case Else: ShortMaterialStop = "Предельная деформация подтверждена."
    End Select
End Function

' Сохраняет состояние незавершённой ветви и её фактическую стадию при прерывании, включая общий лимит времени.
Private Function InterruptedCapacity(ByVal loadPath As String, ByVal interruptionDetails As String, _
        ByRef interruptionTrace As CCoupledLoadTrace, Optional ByRef acceptedInterruptionFields As Collection = Nothing, _
        Optional ByVal previousFields As Collection = Nothing, Optional ByVal previousTrace As CCoupledLoadTrace = Nothing) As CCapacityResult
    Dim interruptedResult As New CCapacityResult, interruptedMeta As CResultMeta, interruptedControl As CCoupledDeformationContinuation
    Dim lowerFactor As Double: lowerFactor = -1#
    If Not mCapacityActiveBranch Is Nothing Then Set interruptedControl = mCapacityActiveBranch.ActiveDeformation
    If Not interruptedControl Is Nothing Then
        interruptedControl.RecordInterruptedSearch interruptionDetails
        Set interruptedMeta = interruptedControl.ResultMeta
        Set interruptionTrace = interruptedControl.SavedTrace
        If Not mCapacityPolicy.StopAfterFirstPeak And interruptedControl.UsesFirstPeakStop Then _
            ApplyFullJointStopComment interruptedMeta, interruptionTrace, interruptedControl.MaterialEventKind <> cplNone
        lowerFactor = interruptedControl.BestAdmissibleLambda
        Set acceptedInterruptionFields = interruptedControl.AcceptedFields
        KeepAutomaticHistory acceptedInterruptionFields, interruptionTrace
    Else
        Dim stopCause As String: stopCause = "NumFail"
        Dim timedOut As Boolean
        If Not mCapacityBudget Is Nothing Then
            timedOut = mCapacityBudget.IsExpired
            If timedOut Then stopCause = mCapacityBudget.LimitComment
        End If
        Set interruptedMeta = New CResultMeta
        Dim comment As String: comment = mCapacityPolicy.UnfinishedComment(stopCause, False, False, False)
        If timedOut Then
            interruptedMeta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, comment
        Else
            interruptedMeta.SetSolverFailure sfcNumericalFailure, rkCapacity, comment, True
        End If
        interruptedMeta.diagnosticDetails = interruptionDetails
        If Not mCapacityActiveBranch Is Nothing Then
            Set interruptionTrace = mCapacityActiveBranch.SavedTrace
            If mCapacityActiveBranch.HasAcceptedVariableState Then lowerFactor = mCapacityActiveBranch.acceptedLambda
            Set acceptedInterruptionFields = mCapacityActiveBranch.AcceptedFields
        End If
    End If
    If Not previousTrace Is Nothing And interruptedMeta.InternalStatus = rsTimeOut Then
        Dim currentBest As Double, declined As Boolean, descending As Boolean
        currentBest = lowerFactor
        KeepHigherReachedHistory previousFields, previousTrace, acceptedInterruptionFields, interruptionTrace, lowerFactor
        If lowerFactor > currentBest Then
            interruptionTrace.ReadAcceptedStage RELATIVE_TOLERANCE, currentBest, declined, descending
            interruptedMeta.ResultComment = mCapacityPolicy.UnfinishedComment(mCapacityBudget.LimitComment, declined, descending, False)
            interruptedMeta.DiagnosticDetails = interruptionDetails & " Сохранена достигнутая нагрузка до уточнения всего пути."
            KeepAutomaticHistory acceptedInterruptionFields, interruptionTrace
        End If
    End If
    If mAutomaticActive And interruptedMeta.InternalStatus = rsTimeOut Then
        If mAutomaticObserver Is Nothing Then
            lowerFactor = -1#
        Else
            lowerFactor = mAutomaticObserver.VerifiedLowerLambda(lowerFactor)
        End If
    End If
    If mOnDesignRamp Then
        Dim descriptor As New CLoadPathDescriptor
        loadPath = descriptor.KeyForComponentMask(63)
    End If
    interruptedResult.InitializeCoupledUnresolved interruptedMeta, loadPath, lowerFactor
    Set InterruptedCapacity = interruptedResult
End Function

' Выполняет полный поиск с общим неизменяемым бюджетом, сохраняя причину и стадию прерывания.
Private Function SolveCapacityWithBudget(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByVal initialLambda As Double, ByVal maximumLambda As Double, _
        ByVal LambdaTolerance As Double, ByVal maxIterations As Long, _
        Optional ByRef acceptedTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing, _
        Optional ByVal relativeLambdaTolerance As Double = 0#, _
        Optional ByVal combinationBudget As CCoupledWallBudget = Nothing) As CCapacityResult
    If Not mCombinationBudget Is Nothing Then Err.Raise 5, "CCoupledSectionAnalysis", "Поиск предела не допускает вложенного запуска."
    On Error GoTo Failed
    If combinationBudget Is Nothing Then Set combinationBudget = NewCombinationBudget(includeCapacitySearch:=True)
    Set mCombinationBudget = combinationBudget
    mCombinationBudget.ResumeCounting
    Set acceptedTrace = Nothing
    Set mCapacityActiveBranch = Nothing: Set mCapacityPolicy = Nothing: mOnDesignRamp = False
    Dim policy As New CCoupledSearchAccuracy, fullSeconds As Double
    fullSeconds = mCapacityFullSeconds: If fullSeconds = 0# Then fullSeconds = 240#
    policy.Initialize LambdaTolerance, relativeLambdaTolerance, stopAtFirstPeak:=mCapacityStopAfterPeak, _
        requiredDropPercent:=mCapacityPeakDropPercent, fullBranchSeconds:=fullSeconds
    Set mCapacityPolicy = policy
    Set mCapacityBudget = mCombinationBudget ' Все попытки и прямое НДС используют один расчётный срок.
    mCapacityBudget.RequireAvailable
    Set SolveCapacityWithBudget = SolveCapacityCore(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, _
        acceptedTrace, progress, relativeLambdaTolerance)
    ReleaseCapacityBudget
    Exit Function
Failed:
    Dim capacityFailure As String, capacityFailureSource As String, capacityFailureNumber As Long
    capacityFailure = Err.description: capacityFailureSource = Err.source: capacityFailureNumber = Err.number: Err.Clear
    If capacityFailureNumber = 18 Then
        ReleaseCapacityBudget
        Err.Raise capacityFailureNumber, capacityFailureSource, capacityFailure
    End If
    If mCapacityPolicy Is Nothing Then
        Dim invalidCapacity As New CCapacityResult
        invalidCapacity.InitializeUnsupportedConfiguration capacityFailure
        Set SolveCapacityWithBudget = invalidCapacity
    Else
        Dim interrupted As CCapacityResult, finalFields As Collection
        Set interrupted = InterruptedCapacity(loadPath, capacityFailure, acceptedTrace, finalFields)
        If Not mAutomaticActive Then ReportAcceptedProgress progress, finalFields, acceptedTrace, interrupted.ResultMeta
        Set SolveCapacityWithBudget = interrupted
    End If
    ReleaseCapacityBudget
End Function

' Освобождает состояние поиска и останавливает отсчёт общего бюджета до вывода результатов.
Private Sub ReleaseCapacityBudget()
    Set mCapacityBudget = Nothing: Set mCapacityPolicy = Nothing: Set mCapacityActiveBranch = Nothing
    If Not mCombinationBudget Is Nothing Then mCombinationBudget.SuspendCounting
    Set mCombinationBudget = Nothing
End Sub







' Фиксирует общую квадратуру и контроль границы до первой подготовки операторов; Excel здесь не используется.
' План сохраняет число интервалов сплайна, а автоматическое уточнение использует ту же цель границы.
Friend Sub ConfigureNumericalControl(ByVal boundaryPointTarget As Long, Optional ByVal useAutomaticIntegration As Boolean = True, _
        Optional ByVal userForcePointTarget As Long = 0, Optional ByVal useContourSlices As Boolean = False)
    If mDiscretization Is Nothing Or mOperatorCache Is Nothing Then Err.Raise 5, "CCoupledSectionAnalysis", "Инициализируйте связанное сечение перед настройкой квадратуры."
    If mOperatorCache.count <> 0 Then Err.Raise 5, "CCoupledSectionAnalysis", "Настройте квадратуру до первого расчёта текущего сечения."
    Dim prepared As New CCoupledDiscretization, points As Long, configuredTarget As Long
    If Not useAutomaticIntegration And userForcePointTarget <> 0 Then
        prepared.InitializeUserTarget mDiscretization.spansX, mDiscretization.spansY, userForcePointTarget, boundaryPointTarget
        configuredTarget = userForcePointTarget
    Else
        points = mDiscretization.pointsPerSpan
        If Not mDiscretization.useFullSpanGauss5 Then points = 5
        prepared.Initialize mDiscretization.spansX, mDiscretization.spansY, points, True, True, _
            mDiscretization.integrationGuide, boundaryPointTarget
    End If
    Dim contour As CCoupledContourQuadrature
    Dim basis As CCoupledSectionQuadrature
    If useContourSlices Then
        If Not mCalibratedASD Or useAutomaticIntegration Or Not prepared.integrationGuide Is Nothing Then _
            Err.Raise 5, "CCoupledSectionAnalysis", "Точные срезы доступны для фиксированного расчёта ASD без перестроения."
        Set basis = New CCoupledSectionQuadrature
        basis.Initialize mSection, prepared.spansX, prepared.spansY
        Set contour = basis.CreateContourPlan(prepared.pointsPerSpan \ 5)
    End If
    Set mContourPlan = contour
    mPrepareUserContourPlan = (mCalibratedASD And configuredTarget > 0 And Not useContourSlices)
    Set mDiscretization = prepared
    mAutomaticIntegration = useAutomaticIntegration: mUserForcePointTarget = configuredTarget
End Sub






' Решает заданное НДС общим фиксированным или автоматическим механизмом и добавляет сведения о фактической квадратуре.
Friend Function SolveTarget(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByRef field() As Double, ByRef resultants() As Double, _
        Optional ByVal captureFields As Boolean = False, Optional ByRef acceptedState As CSectionStateResult = Nothing, _
        Optional ByRef acceptedTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing, _
        Optional ByVal combinationBudget As CCoupledWallBudget = Nothing) As CResultMeta
    If Not mCombinationBudget Is Nothing Then Err.Raise 5, "CCoupledSectionAnalysis", "Расчёт НДС не допускает вложенного запуска."
    If combinationBudget Is Nothing Then Set combinationBudget = NewCombinationBudget()
    Set mCombinationBudget = combinationBudget
    On Error GoTo Failed
    mCombinationBudget.ResumeCounting
    mCombinationBudget.RequireAvailable
    Dim result As CResultMeta
    Set result = SolveTargetCore(loads, loadPath, spec, field, resultants, captureFields, acceptedState, acceptedTrace, progress)
Finished:
    mCombinationBudget.SuspendCounting
    Set mCombinationBudget = Nothing
    On Error GoTo 0
    AppendIntegrationDetails result
    Set SolveTarget = result
    Exit Function
Failed:
    Dim number As Long, origin As String, reason As String
    number = Err.number: origin = Err.source: reason = Err.description
    If number = vbObjectError + 1874 And origin = "CCoupledWallBudget" Then
        Erase field: Erase resultants: Set acceptedState = Nothing: Set acceptedTrace = Nothing
        Set result = DirectTimeOut()
        Resume Finished
    End If
    mCombinationBudget.SuspendCounting
    Set mCombinationBudget = Nothing
    Err.Raise number, origin, reason
End Function

' Возвращает остановку прямого связанного расчёта по общему времени.
Private Function DirectTimeOut() As CResultMeta
    Dim meta As New CResultMeta
    meta.SetResult rsTimeOut, rcTimeLimitReached, rkDirectState, mCombinationBudget.LimitComment & ". Равновесие заданных усилий не подтверждено."
    Set DirectTimeOut = meta
End Function

' Даёт прямому НДС и поиску предела общий бюджет, который расходуется только внутри этих этапов.
' Настройка срока предела применяется ко всему связанному расчёту User, если поиск запрошен.
Friend Function NewCombinationBudget(Optional ByVal includeCapacitySearch As Boolean = False) As CCoupledWallBudget
    Dim seconds As Double: seconds = COMBINATION_MAXIMUM_SECONDS
    If mAutomaticIntegration Then
        seconds = GeomMin(seconds, mAutomaticMaximumSeconds)
    ElseIf includeCapacitySearch Then
        Dim capacitySeconds As Double: capacitySeconds = mCapacityFullSeconds
        If capacitySeconds = 0# Then capacitySeconds = 240#
        seconds = GeomMin(seconds, capacitySeconds)
    End If
    Dim budget As New CCoupledWallBudget: budget.Initialize seconds, startImmediately:=False
    Set NewCombinationBudget = budget
End Function

' Режим определяет применимость пользовательского времени при включённом поиске предела.
Friend Property Get UsesAutomaticIntegration() As Boolean
    UsesAutomaticIntegration = mAutomaticIntegration
End Property

' При одновременном запросе НДС и предела проходит общий участок один раз.
' Отдельные запуски сохраняются для перестроения квадратуры и несовместимых параметров.
Friend Function SolveTargetAndCapacity(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByVal initialLambda As Double, ByVal maximumLambda As Double, _
        ByVal LambdaTolerance As Double, ByVal maxIterations As Long, ByVal relativeLambdaTolerance As Double, _
        ByVal budget As CCoupledWallBudget, ByRef targetMeta As CResultMeta, ByRef targetState As CSectionStateResult, _
        ByRef resultants() As Double, ByRef targetTrace As CCoupledLoadTrace, ByRef targetSeconds As Double, _
        ByRef capacityTrace As CCoupledLoadTrace) As CCapacityResult
    If Not mCombinationBudget Is Nothing Then Err.Raise 5, "CCoupledSectionAnalysis", "Расчёт сочетания уже выполняется."
    If budget Is Nothing Then Set budget = NewCombinationBudget(includeCapacitySearch:=True)
    On Error GoTo Failed
    Dim blank As TTargetSnapshot, field() As Double, reason As String, path As CLoadPathVector
    Dim share As Boolean, capacity As CCapacityResult
    share = mCalibratedASD And Not mAutomaticIntegration And maximumLambda > 1# And initialLambda > 0# And _
        LambdaTolerance > 0# And maxIterations > 0 And maxIterations <= mMaxIterations
    If share Then
        Set path = BuildPath(loads, loadPath, reason)
        share = Len(reason) = 0
    End If
    If Not share Then
        Set targetMeta = SolveTarget(loads, loadPath, spec, field, resultants, True, targetState, targetTrace, combinationBudget:=budget)
        targetSeconds = budget.ElapsedSeconds
    End If
    mTargetSnapshot.Requested = share
    Set capacity = SolveCapacity(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, _
        capacityTrace, relativeLambdaTolerance:=relativeLambdaTolerance, combinationBudget:=budget)
    If share Then
        If mTargetSnapshot.Meta Is Nothing And mOnDesignRamp Then
            Dim stopMeta As CResultMeta: Set stopMeta = capacity.ResultMeta
            Set targetMeta = New CResultMeta
            targetMeta.SetResult stopMeta.InternalStatus, stopMeta.ResultCode, rkDirectState, _
                "До заданного НДС (All6). " & stopMeta.resultComment, stopMeta.diagnosticDetails
            Set targetState = Nothing: Set targetTrace = Nothing: Erase resultants
            targetSeconds = budget.ElapsedSeconds
        ElseIf mTargetSnapshot.Meta Is Nothing Then
            ' Неверные параметры поиска не исключают отдельного прямого расчёта.
            Set targetMeta = SolveTarget(loads, loadPath, spec, field, resultants, True, targetState, targetTrace, combinationBudget:=budget)
            targetSeconds = budget.ElapsedSeconds
        Else
            Set targetMeta = mTargetSnapshot.Meta: Set targetState = mTargetSnapshot.State
            Set targetTrace = mTargetSnapshot.Trace: targetSeconds = mTargetSnapshot.Seconds
            Erase resultants
            If Not targetState Is Nothing Then resultants = mTargetSnapshot.Resultants
        End If
    End If
    mTargetSnapshot = blank
    Set SolveTargetAndCapacity = capacity
    Exit Function
Failed:
    Dim number As Long, origin As String, message As String
    number = Err.number: origin = Err.source: message = Err.description
    mTargetSnapshot = blank
    Err.Raise number, origin, message
End Function

' Снимает копию ровно при единице, пока продолжение не изменило внутренние переменные.
Private Sub SaveRequestedTarget(ByVal branch As CCoupledLoadContinuation, ByVal solver As CCoupledNewtonSolver, _
        ByVal path As CLoadPathVector, ByVal spec As CMaterialModelSpec, ByVal concrete As CCoupledConcreteResponse, _
        ByVal response As CCoupledReinforcedResponse, ByVal models As Object, ByVal fc As Double, ByVal ft As Double)
    Dim field() As Double, meta As CResultMeta
    Set meta = ReadTargetState(branch, solver, path, spec, concrete, response, models, fc, ft, _
        field, mTargetSnapshot.Resultants, True, mTargetSnapshot.State)
    Set mTargetSnapshot.Trace = branch.SavedTrace.CopyPrefix(branch.SavedTrace.count)
    mTargetSnapshot.Trace.MeasureStrainPath solver, branch.AcceptedFields
    meta.diagnosticDetails = meta.diagnosticDetails & " | Прямое НДС на общей ветви при lambda = 1."
    AppendIntegrationDetails meta
    mCombinationBudget.RequireAvailable
    mTargetSnapshot.Seconds = mCombinationBudget.ElapsedSeconds
    Set mTargetSnapshot.Meta = meta
End Sub

' Ищет предел в общем сроке сочетания и сохраняет режим интегрирования в подробной диагностике.
Friend Function SolveCapacity(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByVal initialLambda As Double, ByVal maximumLambda As Double, _
        ByVal LambdaTolerance As Double, ByVal maxIterations As Long, _
        Optional ByRef acceptedTrace As CCoupledLoadTrace = Nothing, _
        Optional ByVal progress As ICoupledContinuationProgress = Nothing, _
        Optional ByVal relativeLambdaTolerance As Double = 0#, _
        Optional ByVal combinationBudget As CCoupledWallBudget = Nothing) As CCapacityResult
    Dim result As CCapacityResult
    Set result = SolveCapacityWithBudget(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, _
        acceptedTrace, progress, relativeLambdaTolerance, combinationBudget)
    If result.ResultMeta.InternalStatus = rsTimeOut Then
        Dim path As CLoadPathVector: Set path = BuildPath(loads, result.PathResolved)
        result.StoreTimeOutLoad path, loads, mCenterX, mCenterY
    End If
    AppendCapacityIntegrationDetails result
    Set SolveCapacity = result
End Function

' Считает только точки бетона с положительным силовым весом; арматура и нулевые точки границы сюда не входят.
' Вызывается один раз после операции, вне горячих циклов Ньютона и без изменения численных состояний.




' Сохраняет пояснение заданного НДС в его изменяемых метаданных; статус и численные поля не меняются.
Private Sub AppendIntegrationDetails(ByVal meta As CResultMeta)
    If meta Is Nothing Then Exit Sub
    If Len(meta.diagnosticDetails) > 0 Then meta.diagnosticDetails = meta.diagnosticDetails & " | "
    meta.diagnosticDetails = meta.diagnosticDetails & BuildIntegrationDetails()
End Sub

' Изменяет результат поиска штатным методом: ResultMeta выдаёт защищённую копию, поэтому запись в неё не сохраняется.
' Неприменимые и ошибочные конфигурации без связанного поиска сохраняют собственную диагностику.
Private Sub AppendCapacityIntegrationDetails(ByVal capacity As CCapacityResult)
    If capacity Is Nothing Then Exit Sub
    If Not capacity.IsCoupledSearch Then Exit Sub
    capacity.AppendCoupledSearchDiagnostic BuildIntegrationDetails()
End Sub

' Считает только силовые бетонные точки после завершения операции, вне горячих циклов и без обращения к Excel.
Private Function BuildIntegrationDetails() As String
    Dim mode As String, detail As String, point As Long, forcePoints As Long, x As Double, y As Double, weight As Double
    mode = "User": If mAutomaticIntegration Then mode = "Auto"
    detail = "Силовая квадратура: " & mode
    If Not mAutomaticIntegration And mUserForcePointTarget > 0 Then detail = detail & "; заданная цель " & CStr(mUserForcePointTarget)
    If Not mOperators Is Nothing Then
        For point = 1 To mOperators.ConcretePointCount
            mOperators.point point, x, y, weight
            If weight > 0# Then forcePoints = forcePoints + 1
        Next point
        detail = detail & "; фактически силовых точек " & CStr(forcePoints)
        If Not mContourPlan Is Nothing Then
            detail = detail & "; узлы по точным срезам"
            If Len(mContourPlan.CompressionCoverage) > 0 Then detail = detail & "; " & mContourPlan.CompressionCoverage
        End If
    Else
        detail = detail & "; операторы не подготовлены"
    End If
    BuildIntegrationDetails = detail & "."
End Function

' Выбирает результат независимого повтора, сохраняя подтверждённую границу и причины обеих попыток.
' Прерывание бюджета не становится физическим пределом; уже подтверждённый физический результат не заменяется численным отказом.
Friend Function CompleteCapacityRetry(ByVal original As CCapacityResult, ByVal repeated As CCapacityResult, _
        ByVal retryDescription As String, Optional ByVal interrupted As Boolean = False, _
        Optional ByVal originalTrace As CCoupledLoadTrace = Nothing) As CCapacityResult
    If original Is Nothing Or repeated Is Nothing Then Err.Raise 5, "CCoupledSectionAnalysis", "Для завершения повтора нужны результаты обеих попыток."
    Dim firstMeta As CResultMeta, secondMeta As CResultMeta, selected As CCapacityResult, keepFirst As Boolean
    Set firstMeta = original.ResultMeta: Set secondMeta = repeated.ResultMeta
    keepFirst = KeepConfirmedCapacityAttempt(original, repeated)
    If keepFirst Then
        Set selected = original
        Dim materialEndObserved As Boolean: materialEndObserved = original.HasUnresolvedMaterialEnd
        If secondMeta.InternalStatus = rsTimeOut Then
            selected.InitializeCoupledUnresolved secondMeta, original.PathResolved, original.ConfirmedLowerLambda, materialEndObserved
            selected.AppendCoupledSearchDiagnostic firstMeta.diagnosticDetails
        End If
        selected.AppendCoupledSearchDiagnostic retryDescription & "Сохранена подтверждённая нижняя граница первой попытки. Повтор: " & _
            secondMeta.resultComment & " | " & secondMeta.diagnosticDetails
        If interrupted Or secondMeta.InternalStatus = rsTimeOut Then
            Dim comment As String: comment = secondMeta.resultComment
            If materialEndObserved Then
                Dim formatter As New CCoupledSearchAccuracy, maximum As Double, passedPeak As Boolean, descending As Boolean
                If Not originalTrace Is Nothing Then originalTrace.ReadAcceptedStage RELATIVE_TOLERANCE, maximum, passedPeak, descending
                comment = formatter.MaterialEndAwaitingPeakComment("TimeOut", passedPeak, descending)
            Else
                ' Этап остановки относится к повтору, а сохранённая нагрузка получена на первой ветви.
                comment = "Остановлен повтор. " & comment
            End If
            If right$(comment, 1) = "." Then comment = left$(comment, Len(comment) - 1)
            If firstMeta.ResultCode = rcLoadPathReturnedToZero Then
                selected.StoreCoupledStopComment comment & "; первая ветвь дошла до " & ChrW$(&H3BB) & " = 0."
            Else
                selected.StoreCoupledStopComment comment & "; сохранена граница первой попытки."
            End If
        End If
    Else
        Set selected = repeated
        If selected.IsCoupledSearch Then selected.AppendCoupledSearchDiagnostic retryDescription & "Первая попытка: " & _
            firstMeta.resultComment & " | " & firstMeta.diagnosticDetails
    End If
    Set CompleteCapacityRetry = selected
End Function



' -------------------- ДЛЯ ТЕСТОВ --------------------
' Включает численную запись пространственных проб для всех независимых попыток текущего экземпляра анализа.
Friend Sub TestBeginArcProbeCapture(Optional ByVal capturePeak As Boolean = False)
    Set mTestArcProbeRecords = New Collection: mTestCapturePeak = capturePeak
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Передаёт отдельную коллекцию значений записанных проб; принятые материальные истории не передаёт.
Friend Function TestCopyArcProbeRecords() As Collection
    If mTestArcProbeRecords Is Nothing Then Err.Raise 5, "TestCopyArcProbeRecords", "Запись пространственных проб не включена."
    Dim result As New Collection, item As Variant
    For Each item In mTestArcProbeRecords: result.Add item: Next item
    Set TestCopyArcProbeRecords = result
End Function

' Продолжает численно прерванную ветвь полного поиска. Обе материальные истории используют тот же бюджет и ту же квадратуру.
Private Sub RecoverGuidedCapacity(ByVal loads As CSectionLoadState, ByVal loadPath As String, ByVal spec As CMaterialModelSpec, _
        ByVal maximum As Double, ByVal iterations As Long, ByRef result As CCapacityResult, ByRef fields As Collection, _
        ByRef trace As CCoupledLoadTrace, ByVal progress As ICoupledContinuationProgress, ByVal useAcceptedPrincipalSeeds As Boolean)
    If fields Is Nothing Or trace Is Nothing Then Exit Sub
    If Not result.HasConfirmedLowerBound Or mConcreteLimits Is Nothing Then Exit Sub
    If Not CapacityRetryCode(result.ResultMeta.ResultCode) Then Exit Sub
    Dim reason As String, path As CLoadPathVector
    Set path = BuildPath(loads, loadPath, reason)
    If Len(reason) > 0 Then Exit Sub
    Dim predictorConcrete As New CCoupledConcreteResponse, predictorResponse As New CCoupledReinforcedResponse
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse, fc As Double, ft As Double
    Dim models As Object, meta As CResultMeta, predictor As CCoupledNewtonSolver, ordinary As CCoupledNewtonSolver
    Set meta = PrepareResponse(spec, predictorConcrete, predictorResponse, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Exit Sub
    Set predictor = CreateNewtonSolver(predictorResponse, fc, ft, models)
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Exit Sub
    Set ordinary = CreateNewtonSolver(response, fc, ft, models)
    If useAcceptedPrincipalSeeds Then
        predictor.UseAcceptedPrincipalSeeds
        ordinary.UseAcceptedPrincipalSeeds
    End If
    Dim continuation As New CCoupledASDGuidedContinuation, expired As Boolean
    On Error GoTo Interrupted
    continuation.Follow path, fields, trace, predictor, ordinary, mCapacityPolicy, mCapacityBudget, maximum, iterations, STRESS_TOLERANCE, RELATIVE_TOLERANCE
    Dim materialFactor As Double, witness As Long, materialDetails As String, reachedDesign As Boolean, forces() As Double
    Dim nearCompression As Boolean, acceptedUse As Double, acceptedKind As ECoupledPhysicalLimitKind
    If continuation.CopyLimit(materialFactor, forces, reachedDesign, witness, materialDetails) Then
        nearCompression = (materialFactor < continuation.BestLambda)
    Else
        Dim saved As Collection, recorded As CCoupledLoadTrace, loadFraction As Double
        continuation.CopyAccepted saved, recorded
        If Not recorded Is Nothing Then
            If recorded.count >= 3 Then
                recorded.ReadPoint recorded.count, loadFraction, materialFactor
                If loadFraction = 1# And materialFactor > 0# And materialFactor < continuation.BestLambda Then
                    acceptedUse = ordinary.GoverningMaterialUse(True, witness, acceptedKind)
                    nearCompression = (acceptedKind = cplConcreteCompression And mCapacityPolicy.IsMaterialStrainLocalized(acceptedUse))
                End If
            End If
        End If
    End If
    If nearCompression Then
        If ReturnGuidedPeak(continuation, path, spec, loads, loadPath, maximum, iterations, result, fields, trace, _
                ordinary, response, concrete, models, fc, ft, progress) Then Exit Sub
    End If
    On Error GoTo 0
    GoTo finish
Interrupted:
    Dim errorNumber As Long, origin As String, problem As String
    errorNumber = Err.number: origin = Err.source: problem = Err.description: Err.Clear
    On Error GoTo 0
    If errorNumber <> vbObjectError + 1874 Or origin <> "CCoupledWallBudget" Then Err.Raise errorNumber, origin, problem
    expired = True
finish:
    Dim factor As Double, actual() As Double, target() As Double, ultimate() As Double, design As Boolean, details As String
    Dim lower As Double: lower = result.ConfirmedLowerLambda
    Dim found As Boolean, point As Long: found = continuation.CopyLimit(factor, actual, design, point, details)
    If found Then
        If factor < GeomMax(lower, continuation.BestLambda) Then found = False
    End If
    If found Then
        Dim capacity As New CCapacityResult
        path.TargetSix factor, target: ultimate = target
        loads.MoveResultantsToLoadPoint mCenterX, mCenterY, ultimate
        capacity.InitializeCoupledLimit factor, ultimate, loadPath, MaterialLimitComment(point, cplConcreteCompression), Nothing, _
            details, False, cplConcreteCompression, response.HasConcreteLimits, design
        If capacity.HasUltimatePoint Then
            capacity.StoreCoupledStopComment ShortMaterialStop(point, cplConcreteCompression)
            continuation.CopyAccepted fields, trace
            SaveCapacityFields capacity, ordinary, spec, fields, response, concrete, models, target, actual, fc, ft
            Set result = capacity
            ReportAcceptedProgress AutomaticProgress(progress), fields, trace, result.ResultMeta
            Exit Sub
        End If
    End If
    Dim improved As Boolean: improved = (continuation.BestLambda > lower)
    If improved Then lower = continuation.BestLambda: continuation.CopyAccepted fields, trace
    expired = expired Or mCapacityBudget.IsExpired
    If Not improved And Not expired Then Exit Sub
    Dim stopReason As String, fraction As Double, last As Double, previous As Double, descending As Boolean
    If trace.count > 1 Then
        trace.ReadPoint trace.count - 1, fraction, previous: trace.ReadPoint trace.count, fraction, last
        descending = (fraction = 1# And last < previous And last < lower)
    End If
    Set meta = New CResultMeta
    If expired Then
        stopReason = mCapacityBudget.LimitComment
        meta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, mCapacityPolicy.UnfinishedComment(stopReason, last < lower, descending, False)
    Else
        meta.SetSolverFailure sfcNumericalFailure, rkCapacity, mCapacityPolicy.UnfinishedComment("NumFail", last < lower, descending, False), True
    End If
    meta.diagnosticDetails = result.ResultMeta.diagnosticDetails & " | Продолжение ASD. Наибольшая подтверждённая нагрузка " & CStr(lower) & "."
    Dim unfinished As New CCapacityResult
    unfinished.InitializeCoupledUnresolved meta, loadPath, lower: Set result = unfinished
    ReportAcceptedProgress AutomaticProgress(progress), fields, trace, meta
End Sub

Private Function ConfirmCheckedPeak(ByVal spec As CMaterialModelSpec, ByRef baseLoad() As Double, ByRef direction() As Double, _
        ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal policy As CCoupledSearchAccuracy, _
        ByVal maximum As Double, ByVal iterations As Long, ByVal bound As Double, ByVal originalBest As Double, _
        ByVal originalError As Double, ByVal fine As CCoupledASDGuidedContinuation, _
        ByRef prefix As Collection, ByRef peakTrace As CCoupledLoadTrace, ByRef actual() As Double, _
        ByRef point As Long, ByRef totalError As Double, ByRef details As String) As Boolean
    Dim why As String, errorBound As Double, factor As Double, design As Boolean
    RefineSpatialPeak fine, spec, baseLoad, direction, fields, trace, policy, maximum, iterations, errorBound, why, 4, originalBest, originalError
    If Not fine.CopyLimit(factor, actual, design, point, details) Or errorBound <= 0# Then Exit Function
    Dim top As Double: top = fine.BestLambda
    totalError = Abs(top - originalBest) + originalError + errorBound
    If totalError + GeomMax(0#, bound - top) > policy.PeakTolerance(GeomMin(top, originalBest)) Then Exit Function
    If Not fine.CopyPriorPeak(prefix, peakTrace, actual) Then Exit Function
    details = details & " | Исходная и уточнённая ветви: " & CStr(originalBest) & " и " & CStr(top) & _
        "; оценка погрешности " & CStr(totalError) & "."
    ConfirmCheckedPeak = True
End Function

Friend Sub FollowSpatialTurn(ByVal pass As CCoupledASDGuidedContinuation, ByVal spec As CMaterialModelSpec, _
        ByRef offset() As Double, ByRef direction() As Double, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal policy As CCoupledSearchAccuracy, ByVal maximum As Double, ByVal iterations As Long, ByVal screenTurn As Boolean, ByRef deferred As Boolean, _
        Optional ByVal verifyInitialLoad As Boolean = False, Optional ByVal shortFirstStep As Boolean = False, _
        Optional ByVal trySteelTail As Boolean = False, Optional ByRef steelEnd As String = "", _
        Optional ByRef completedSolver As CCoupledNewtonSolver = Nothing, Optional ByVal previousBest As Double = 0#)
    Set completedSolver = Nothing
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse, models As Object
    Dim meta As CResultMeta, solver As CCoupledNewtonSolver, fc As Double, ft As Double
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Exit Sub
    Set solver = CreateNewtonSolver(response, fc, ft, models)
    If mBuildingAdaptiveGuide Then pass.UseAdaptiveGuideRecovery
    If Not policy.StopAfterFirstPeak And Not mBuildingQuadratureGuide And Not mShortRecoveredTurn Then _
        pass.SetForwardPeakContext Me, spec, previousBest
    On Error GoTo ReleaseContext
    pass.FollowSpatialTurn solver, offset, direction, fields, trace, policy, mCapacityBudget, maximum, iterations, _
        STRESS_TOLERANCE, RELATIVE_TOLERANCE, screenTurn And Not mShortRecoveredTurn, deferred, _
        reduceFirstStep:=(mShortRecoveredTurn Or shortFirstStep), verifyInitialLoad:=verifyInitialLoad
    pass.SetForwardPeakContext Nothing, Nothing
    On Error GoTo 0
    If pass.HasForwardPeak Then Exit Sub
    If trySteelTail And Not deferred And Not mBuildingQuadratureGuide Then _
        steelEnd = TryCompleteSpatialSteelTail(pass, solver, offset, direction, policy, maximum)
    If mBuildingQuadratureGuide And pass.GuideReady Then
        pass.CopyAccepted mCompletedGuideFields, mCompletedGuideTrace
        Err.Raise CAPACITY_GUIDE_READY, CAPACITY_GUIDE_READY_SOURCE, "Построение опорной траектории завершено."
    End If
    Set completedSolver = solver
    Exit Sub

ReleaseContext:
    Dim number As Long, source As String, description As String
    number = Err.Number: source = Err.Source: description = Err.Description
    pass.SetForwardPeakContext Nothing, Nothing
    Err.Raise number, source, description
End Sub

' Уточняет вершину и проверяет материальное окончание на независимом расчётном экземпляре.
Friend Function TryConfirmForwardConcretePeak(ByVal spec As CMaterialModelSpec, ByVal owner As CCoupledASDGuidedContinuation, _
        ByRef offset() As Double, ByRef direction() As Double, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal unrefined As CCoupledNewtonSolver, ByVal policy As CCoupledSearchAccuracy, _
        ByVal maximum As Double, ByVal iterations As Long, ByVal bound As Double, ByRef branch As CCoupledASDGuidedContinuation, _
        ByRef producer As CCoupledNewtonSolver, ByRef errorBound As Double) As Boolean
    On Error GoTo Interrupted
    Dim rightField() As Double, witness As Variant
    If mAutomaticActive Then
        ' Сначала подготавливается проба, затем наблюдатель адаптивной квадратуры получает уточнённый экземпляр.
        If Not owner.ReadForwardDeclineWitness(unrefined, rightField) Then Exit Function
        witness = rightField: Set unrefined = Nothing
    End If
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse, models As Object
    Dim meta As CResultMeta, fc As Double, ft As Double
    Dim refined As CCoupledNewtonSolver, checked As New CCoupledASDGuidedContinuation
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Exit Function
    Set refined = CreateNewtonSolver(response, fc, ft, models)
    If Not checked.RefineInteriorPeak(refined, offset, direction, fields, trace, owner, policy, mCapacityBudget, _
            maximum, iterations, STRESS_TOLERANCE, RELATIVE_TOLERANCE, fields.Count, bound, errorBound, witness, unrefined) Then Exit Function
    If checked.BestLambda < bound Or mCapacityBudget.IsExpired Then Exit Function
    Set branch = checked: Set producer = refined
    TryConfirmForwardConcretePeak = True
    Exit Function

Interrupted:
    Dim number As Long, source As String, description As String
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = vbObjectError + 1874 And source = "CCoupledWallBudget" Then Exit Function
    Err.Raise number, source, description
End Function

' Проверяет исходное правое плечо на отдельном экземпляре с дочерним сроком общей операции.
Friend Function ProbeConcreteForwardDecline(ByVal spec As CMaterialModelSpec, ByRef offset() As Double, _
        ByRef direction() As Double, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal checkpoint As CCoupledASDHistoryCheckpoint, ByVal policy As CCoupledSearchAccuracy, _
        ByVal maximum As Double, ByVal iterations As Long, ByRef rightField() As Double) As Boolean
    Const PROBE_SECONDS As Double = 5#
    If mCapacityBudget.IsExpired Then Exit Function
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse, models As Object
    Dim meta As CResultMeta, solver As CCoupledNewtonSolver, fc As Double, ft As Double
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Exit Function
    Set solver = CreateNewtonSolver(response, fc, ft, models)
    Dim guide As New CCoupledASDGuidedContinuation, probeBudget As New CCoupledWallBudget
    probeBudget.Initialize PROBE_SECONDS, mCapacityBudget
    ProbeConcreteForwardDecline = guide.ProbeForwardDecline(solver, offset, direction, fields, trace, checkpoint, _
        policy, probeBudget, maximum, iterations, STRESS_TOLERANCE, RELATIVE_TOLERANCE, rightField)
End Function

' Возвращает тензорную длину упругого поля от единичного множителя переменной нагрузки.
Private Function ElasticArcWeight(ByVal solver As CCoupledNewtonSolver, ByRef direction() As Double) As Double
    Dim elasticField As Variant, field() As Double, zero() As Double
    Dim strain() As Double, forces() As Double, stress() As Double
    If Not mOperators.Solve(direction(1), direction(2), direction(3), direction(4), direction(5), direction(6), _
            strain, forces, stress, elasticField) Then Exit Function
    field = elasticField: ReDim zero(1 To UBound(field))
    ElasticArcWeight = solver.SpatialFieldDistance(zero, field)
End Function

' Продолжает принятую нисходящую ветвь при определяющей деформации стали.
' Материальное окончание сохраняется отдельно от проверки предшествующего максимума.
Private Function TryCompleteSpatialSteelTail(ByVal pass As CCoupledASDGuidedContinuation, ByVal solver As CCoupledNewtonSolver, _
        ByRef offset() As Double, ByRef direction() As Double, ByVal policy As CCoupledSearchAccuracy, ByVal maximum As Double) As String
    If mCapacityBudget.IsExpired Or policy.StopAfterFirstPeak Then Exit Function
    Dim kind As ECoupledPhysicalLimitKind, utilization As Double
    utilization = solver.GoverningMaterialUse(True, criticalKind:=kind)
    If kind <> cplSteel Or utilization < STEEL_TAIL_START_USE Or utilization >= 1# Then Exit Function
    Dim terminal As Double, actual() As Double, design As Boolean, witness As Long, previousDetails As String
    If pass.CopyLimit(terminal, actual, design, witness, previousDetails) Then Exit Function
    Dim fields As Collection, trace As CCoupledLoadTrace
    pass.CopyAccepted fields, trace
    If fields Is Nothing Or trace Is Nothing Then Exit Function
    If fields.Count < 6 Or fields.Count <> trace.Count Then Exit Function
    Dim entryIndex As Long, fraction As Double, entryLambda As Double, peak As Double
    entryIndex = trace.Count: trace.ReadPoint entryIndex, fraction, entryLambda
    peak = pass.BestLambda
    If fraction <> 1# Or entryLambda <= 0# Or peak - entryLambda <= policy.PeakTolerance(peak) Then Exit Function

    Dim weight As Double: weight = ElasticArcWeight(solver, direction)
    If weight <= 0# Then Exit Function
    Dim tail As New Collection, tailTrace As CCoupledLoadTrace, item As Variant
    For Each item In fields: tail.Add item: Next item
    Set tailTrace = trace.CopyPrefix(entryIndex)
    If Not solver.ReplayAcceptedFields(tail, entryIndex) Then Exit Function
    Dim path As New CLoadPathVector
    path.Initialize offset(1), direction(1), offset(2), direction(2), offset(3), direction(3), _
        offset(4), direction(4), offset(5), direction(5), offset(6), direction(6)
    Dim arc As New CCoupledASDJointContinuation, started As Double, highest As Double, uncertainty As Double
    Dim station As Long, returnedToZero As Boolean
    started = mCapacityBudget.ElapsedSeconds
    arc.Follow solver, path, tail, tailTrace, policy, weight, STRESS_TOLERANCE, RELATIVE_TOLERANCE, maximum, peak
    If Not arc.ReadEnd(highest, terminal, utilization, uncertainty, witness, kind, station, returnedToZero) Then Exit Function
    If highest <> peak Or tail.Count <= entryIndex Or kind <> cplSteel Then Exit Function
    pass.StoreCheckedSteelTail tail, tailTrace
    TryCompleteSpatialSteelTail = "Совместная дуга завершила деформацию стали после поля " & CStr(entryIndex) & _
        ", lambda " & CStr(terminal) & ", использование " & CStr(utilization) & ", оценка " & CStr(uncertainty) & _
        ", точка " & CStr(witness) & ", станция " & CStr(station) & ", время " & CStr(mCapacityBudget.ElapsedSeconds - started) & " с."
End Function

Friend Sub RefineSpatialPeak(ByVal pass As CCoupledASDGuidedContinuation, ByVal spec As CMaterialModelSpec, _
        ByRef offset() As Double, ByRef direction() As Double, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal policy As CCoupledSearchAccuracy, ByVal maximum As Double, ByVal iterations As Long, _
        ByRef uncertainty As Double, ByRef detail As String, ByVal divisions As Long, _
        Optional ByVal otherPeak As Double = 0#, Optional ByVal otherError As Double = 0#, _
        Optional ByVal common As Collection = Nothing, Optional ByVal useSavedPeakPlanes As Boolean = False)
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse, models As Object
    Dim otherConcrete As New CCoupledConcreteResponse, otherResponse As New CCoupledReinforcedResponse
    Dim meta As CResultMeta, reference As CCoupledNewtonSolver, ordinary As CCoupledNewtonSolver, fc As Double, ft As Double
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Exit Sub
    Set reference = CreateNewtonSolver(response, fc, ft, models)
    Set meta = PrepareResponse(spec, otherConcrete, otherResponse, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Exit Sub
    Set ordinary = CreateNewtonSolver(otherResponse, fc, ft, models)
    pass.RefinePriorPeak offset, direction, fields, trace, reference, ordinary, policy, mCapacityBudget, _
        maximum, iterations, STRESS_TOLERANCE, RELATIVE_TOLERANCE, uncertainty, detail, divisions, otherPeak, otherError, common, _
        useCompressionPeak:=mShortRecoveredTurn, useSavedPeakPlanes:=useSavedPeakPlanes
End Sub

Friend Function RefinedMaterialPeak(ByVal spec As CMaterialModelSpec, ByRef baseLoad() As Double, ByRef direction() As Double, _
        ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal policy As CCoupledSearchAccuracy, _
        ByVal maximum As Double, ByVal iterations As Long, ByVal bound As Double, ByRef fine As CCoupledASDGuidedContinuation, _
        ByRef prefix As Collection, ByRef peakTrace As CCoupledLoadTrace, ByRef actual() As Double, _
        ByRef point As Long, ByRef totalError As Double, ByRef details As String, _
        Optional ByVal original As CCoupledASDGuidedContinuation) As Boolean
    If Not original Is Nothing Then
        If original.HasForwardPeak Then
            RefinedMaterialPeak = ReadForwardConcretePeak(original, bound, fine, prefix, peakTrace, actual, point, totalError, details)
            Exit Function
        End If
    End If
    Dim coarse As New CCoupledASDGuidedContinuation: Set fine = New CCoupledASDGuidedContinuation
    Dim firstError As Double, secondError As Double, why As String, factor As Double
    Dim design As Boolean, firstPoint As Long
    Dim originalBest As Double
    Dim localConfirmationFirst As Boolean
    If policy.UserPeakRegrowth And Not original Is Nothing Then
        Dim terminalKind As ECoupledPhysicalLimitKind, terminalUse As Double, terminalError As Double, station As Long
        If original.ReadMaterialEnd(terminalKind, terminalUse, terminalError, station) Then
            If terminalKind = cplConcreteCompression And policy.IsMaterialStrainLocalized(terminalUse) Then
                Dim nearbyPeak As Collection, nearbyTrace As CCoupledLoadTrace, nearbyForces() As Double
                If original.CopyPriorPeak(nearbyPeak, nearbyTrace, nearbyForces) Then _
                    localConfirmationFirst = (fields.Count = nearbyPeak.Count + 1)
            End If
        End If
    End If
    If Not original Is Nothing And Not mShortRecoveredTurn And Not localConfirmationFirst Then
        If original.TryReadCheckedPeak(fields, trace, firstError, originalBest) Then
            If ConfirmCheckedPeak(spec, baseLoad, direction, fields, trace, policy, maximum, iterations, bound, _
                    originalBest, firstError, fine, prefix, peakTrace, actual, point, totalError, details) Then
                RefinedMaterialPeak = True
                Exit Function
            End If
            If mCapacityBudget.IsExpired Then Exit Function
            Set fine = New CCoupledASDGuidedContinuation
        End If
    End If
    If Not original Is Nothing And Not mShortRecoveredTurn And Not localConfirmationFirst Then
        If TryRefineInteriorMaterialPeak(spec, baseLoad, direction, fields, trace, policy, maximum, iterations, bound, _
                original, fine, prefix, peakTrace, actual, point, totalError, details) Then
            RefinedMaterialPeak = True
            Exit Function
        End If
        If mCapacityBudget.IsExpired Then Exit Function
        Set fine = New CCoupledASDGuidedContinuation
        If ConfirmPeakByReplay(spec, baseLoad, direction, fields, trace, policy, maximum, iterations, bound, _
                original, fine, prefix, peakTrace, actual, point, totalError, details) Then
            RefinedMaterialPeak = True
            Exit Function
        End If
        If mCapacityBudget.IsExpired Then Exit Function
        Set fine = New CCoupledASDGuidedContinuation
    End If
    Dim common As New Collection
    RefineSpatialPeak coarse, spec, baseLoad, direction, fields, trace, policy, maximum, iterations, firstError, why, 2, common:=common, useSavedPeakPlanes:=localConfirmationFirst
    If Not coarse.CopyLimit(factor, actual, design, firstPoint, details) Then GoTo ShortReplay
    Dim firstPrefix As Collection, firstTrace As CCoupledLoadTrace, terminalPeak As Boolean, firstSide As Long
    terminalPeak = coarse.TerminalPeakError(firstError, firstPoint, firstSide)
    If Not terminalPeak Then
        If Not coarse.CopyPriorPeak(firstPrefix, firstTrace, actual) Then GoTo ShortReplay
        ' При сохранении вершины из начальной истории оценка вычисляется на этой же принятой точке.
        If firstError = 0# Then
            If Not TryRecordedPeakError(spec, baseLoad, direction, firstPrefix, firstPrefix.Count, coarse.BestLambda, _
                    firstError, iterations) Then GoTo ShortReplay
        End If
    End If
    If firstError <= 0# Then GoTo ShortReplay
    RefineSpatialPeak fine, spec, baseLoad, direction, fields, trace, policy, maximum, iterations, secondError, why, 4, coarse.BestLambda, firstError, common, useSavedPeakPlanes:=localConfirmationFirst
    If Not fine.CopyLimit(factor, actual, design, point, details) Then GoTo ShortReplay
    Dim refinedPrefix As Collection, refinedTrace As CCoupledLoadTrace
    Dim refinedTerminal As Boolean, refinedSide As Long
    If terminalPeak Then
        refinedTerminal = fine.CopyTerminalMaximum(refinedPrefix, refinedTrace, actual, secondError, point, refinedSide)
        If refinedTerminal Then
            If point <> firstPoint Or refinedSide <> firstSide Then GoTo ShortReplay
        ElseIf Not fine.HasTerminalWitness(firstPoint, firstSide) Then
            GoTo ShortReplay
        End If
    End If
    If Not refinedTerminal Then
        If Not fine.CopyPriorPeak(refinedPrefix, refinedTrace, actual) Then GoTo ShortReplay
        If secondError = 0# Then
            If Not TryRecordedPeakError(spec, baseLoad, direction, refinedPrefix, refinedPrefix.Count, fine.BestLambda, _
                    secondError, iterations) Then GoTo ShortReplay
        End If
    End If
    If secondError <= 0# Then GoTo ShortReplay
    Dim top As Double, allowance As Double
    top = fine.BestLambda: allowance = policy.PeakTolerance(GeomMin(top, coarse.BestLambda))
    totalError = Abs(top - coarse.BestLambda) + firstError + secondError
    If totalError + GeomMax(0#, bound - top) > allowance Then GoTo ShortReplay
    Set prefix = refinedPrefix: Set peakTrace = refinedTrace
    details = details & " | Два разбиения: " & CStr(coarse.BestLambda) & " и " & CStr(top) & "; оценка погрешности " & CStr(totalError) & "."
    RefinedMaterialPeak = True
    Exit Function

ShortReplay:
    If original Is Nothing Or mShortRecoveredTurn Or mCapacityBudget.IsExpired Then Exit Function
    RefinedMaterialPeak = ConfirmPeakByReplay(spec, baseLoad, direction, fields, trace, policy, maximum, iterations, bound, _
        original, fine, prefix, peakTrace, actual, point, totalError, details, shortStep:=True)
End Function

' Возвращает уточнённый пик и его НДС после проверки материального окончания.
Private Function ReadForwardConcretePeak(ByVal original As CCoupledASDGuidedContinuation, ByVal bound As Double, _
        ByRef fine As CCoupledASDGuidedContinuation, ByRef prefix As Collection, ByRef peakTrace As CCoupledLoadTrace, _
        ByRef actual() As Double, ByRef point As Long, ByRef errorBound As Double, ByRef details As String) As Boolean
    If mCapacityBudget.IsExpired Then Exit Function
    Dim solver As CCoupledNewtonSolver
    If Not original.CopyForwardPeak(fine, solver, errorBound) Then Exit Function
    If fine.BestLambda < bound Then Exit Function
    Dim factor As Double, design As Boolean
    If Not fine.CopyLimit(factor, actual, design, point, details) Then Exit Function
    If Not fine.CopyPriorPeak(prefix, peakTrace, actual) Then Exit Function
    If fine.RestoreRefinedPeak(solver, prefix) Then Set mRefinedPeakProducer = solver
    If mCapacityBudget.IsExpired Then Exit Function
    details = details & " | Пик уточнён по спектральной границе ASD. Оценка lambda " & CStr(errorBound) & "."
    ReadForwardConcretePeak = True
End Function

' Уточняет спектральный пик только на уже подтверждённой материальной ветви.
Private Function TryRefineInteriorMaterialPeak(ByVal spec As CMaterialModelSpec, ByRef offset() As Double, _
        ByRef direction() As Double, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal policy As CCoupledSearchAccuracy, ByVal maximum As Double, ByVal iterations As Long, ByVal bound As Double, _
        ByVal original As CCoupledASDGuidedContinuation, ByVal fine As CCoupledASDGuidedContinuation, _
        ByRef prefix As Collection, ByRef peakTrace As CCoupledLoadTrace, ByRef actual() As Double, _
        ByRef point As Long, ByRef errorBound As Double, ByRef details As String) As Boolean
    If policy.StopAfterFirstPeak Or original.PeakIncomingHistory Is Nothing Then Exit Function
    Dim materialKind As ECoupledPhysicalLimitKind, utilization As Double, materialError As Double, station As Long
    If Not original.ReadMaterialEnd(materialKind, utilization, materialError, station) Then Exit Function
    If materialKind <> cplConcreteCompression Or Not policy.IsMaterialStrainLocalized(utilization) Then Exit Function
    Dim originalPrefix As Collection, originalTrace As CCoupledLoadTrace, originalActual() As Double
    If Not original.CopyPriorPeak(originalPrefix, originalTrace, originalActual) Then Exit Function
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse, models As Object
    Dim meta As CResultMeta, solver As CCoupledNewtonSolver, fc As Double, ft As Double
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then Exit Function
    Set solver = CreateNewtonSolver(response, fc, ft, models)
    If Not fine.RefineInteriorPeak(solver, offset, direction, fields, trace, original, policy, mCapacityBudget, _
            maximum, iterations, STRESS_TOLERANCE, RELATIVE_TOLERANCE, originalPrefix.Count, bound, errorBound) Then Exit Function
    Dim deformationLambda As Double, design As Boolean
    If Not fine.CopyLimit(deformationLambda, actual, design, point, details) Then Exit Function
    If Not fine.CopyPriorPeak(prefix, peakTrace, actual) Then Exit Function
    If fine.RestoreRefinedPeak(solver, prefix) Then Set mRefinedPeakProducer = solver
    details = details & " | Пик уточнён по внутренней спектральной границе ASD. Оценка lambda " & CStr(errorBound) & "."
    TryRefineInteriorMaterialPeak = True
End Function

Private Function ReturnGuidedPeak(ByVal guide As CCoupledASDGuidedContinuation, ByVal path As CLoadPathVector, _
        ByVal spec As CMaterialModelSpec, ByVal loads As CSectionLoadState, ByVal loadPath As String, ByVal maximum As Double, _
        ByVal iterations As Long, ByRef result As CCapacityResult, ByRef fields As Collection, ByRef trace As CCoupledLoadTrace, _
        ByVal ordinary As CCoupledNewtonSolver, ByVal response As CCoupledReinforcedResponse, ByVal concrete As CCoupledConcreteResponse, _
        ByVal models As Object, ByVal fc As Double, ByVal ft As Double, ByVal progress As ICoupledContinuationProgress) As Boolean
    Dim candidate As Collection, recorded As CCoupledLoadTrace, baseLoad() As Double, direction() As Double, lower As Double
    guide.CopyAccepted candidate, recorded: path.components baseLoad, direction
    lower = GeomMax(result.ConfirmedLowerLambda, guide.BestLambda)
    Dim fine As CCoupledASDGuidedContinuation, prefix As Collection, peakTrace As CCoupledLoadTrace
    Dim actual() As Double, point As Long, errorEstimate As Double, details As String
    If Not RefinedMaterialPeak(spec, baseLoad, direction, candidate, recorded, mCapacityPolicy, maximum, iterations, lower, _
            fine, prefix, peakTrace, actual, point, errorEstimate, details, guide) Then Exit Function
    Dim factor As Double, target() As Double, ultimate() As Double, design As Boolean, capacity As New CCapacityResult
    factor = fine.BestLambda: path.TargetSix factor, target: ultimate = target
    loads.MoveResultantsToLoadPoint mCenterX, mCenterY, ultimate
    design = (fine.VerifiedDesignIndex > 0 And fine.VerifiedDesignIndex <= prefix.count)
    capacity.InitializeCoupledPeak factor, errorEstimate, design, ultimate, loadPath, details
    If Not capacity.HasUltimatePoint Then Exit Function
    capacity.StoreCoupledStopComment "Пик ветви; " & LCase$(ShortMaterialStop(point, cplConcreteCompression))
    SaveCapacityFields capacity, ordinary, spec, prefix, response, concrete, models, target, actual, fc, ft
    fine.CopyAccepted candidate, recorded
    ReportAcceptedProgress AutomaticProgress(progress), candidate, recorded, capacity.ResultMeta
    Set fields = prefix: Set trace = peakTrace: Set result = capacity
    ReportAcceptedProgress AutomaticProgress(progress), fields, trace, result.ResultMeta
    ReturnGuidedPeak = True
End Function


' Сопоставляет две материально завершённые ветви в общем допуске пика и общем сроке поиска.
' Резервный повтор сам выбирает плоскости от последнего равновесия на восходящем плече.
Private Function ConfirmPeakByReplay(ByVal spec As CMaterialModelSpec, ByRef offset() As Double, ByRef direction() As Double, _
        ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal policy As CCoupledSearchAccuracy, _
        ByVal maximum As Double, ByVal iterations As Long, ByVal bound As Double, ByVal original As CCoupledASDGuidedContinuation, _
        ByRef fine As CCoupledASDGuidedContinuation, ByRef prefix As Collection, ByRef peakTrace As CCoupledLoadTrace, _
        ByRef actual() As Double, ByRef point As Long, ByRef totalError As Double, ByRef details As String, _
        Optional ByVal shortStep As Boolean = False) As Boolean
    Dim accepted As Collection, acceptedTrace As CCoupledLoadTrace
    original.CopyAccepted accepted, acceptedTrace
    If Not (accepted Is fields) Or Not (acceptedTrace Is trace) Then Exit Function
    Dim materialFactor As Double, design As Boolean, witness As Long, why As String, givenPeak As Double, givenError As Double
    If Not original.CopyLimit(materialFactor, actual, design, witness, why) Then Exit Function
    Dim originalPrefix As Collection, originalTrace As CCoupledLoadTrace
    If Not original.CopyPriorPeak(originalPrefix, originalTrace, actual) Then Exit Function
    Dim index As Long: index = originalPrefix.Count
    If index < 3 Or index >= fields.Count Then Exit Function
    givenPeak = original.BestLambda
    If Not TryRecordedPeakError(spec, offset, direction, fields, index, givenPeak, givenError, iterations) Then Exit Function
    If givenError >= policy.PeakTolerance(givenPeak) Then Exit Function
    Dim refinedError As Double, divisions As Long
    If shortStep Then GoTo ReplayWithShortStep
    divisions = 2
    If index = fields.Count - 1 Then divisions = 4 ' Материальная граница закрывает первое правое плечо.
    RefineSpatialPeak fine, spec, offset, direction, fields, trace, policy, maximum, iterations, refinedError, why, divisions, givenPeak, givenError
    If Not fine.CopyLimit(materialFactor, actual, design, point, details) Or refinedError <= 0# Then Exit Function
    Dim top As Double: top = fine.BestLambda
    totalError = Abs(top - givenPeak) + givenError + refinedError
    If totalError + GeomMax(0#, bound - top) > policy.PeakTolerance(GeomMin(top, givenPeak)) Then Exit Function
    If Not fine.CopyPriorPeak(prefix, peakTrace, actual) Then Exit Function
    details = details & " | Исходная и разделённая ветви: " & CStr(givenPeak) & " и " & CStr(top) & _
        "; частичные оценки " & CStr(givenError) & " и " & CStr(refinedError) & "; оценка погрешности " & CStr(totalError) & "."
    ConfirmPeakByReplay = True
    Exit Function

ReplayWithShortStep:
    If mCapacityBudget.IsExpired Then Exit Function
    originalPrefix.Remove index ' Сохраняем восходящую историю до проверяемого пика.
    Set originalTrace = originalTrace.CopyPrefix(index - 1)
    Dim alternative As New CCoupledASDGuidedContinuation, deferred As Boolean
    FollowSpatialTurn alternative, spec, offset, direction, originalPrefix, originalTrace, policy, maximum, iterations, _
        False, deferred, verifyInitialLoad:=True, shortFirstStep:=True
    If Not alternative.CopyLimit(materialFactor, actual, design, point, details) Then Exit Function
    If Not alternative.CopyPriorPeak(prefix, peakTrace, actual) Then Exit Function
    If prefix.Count < 3 Then Exit Function ' Для оценки нужна секущая двух точек перед максимумом.
    alternative.CopyAccepted accepted, acceptedTrace
    top = alternative.BestLambda
    If Not TryRecordedPeakError(spec, offset, direction, accepted, prefix.Count, top, refinedError, iterations) Then Exit Function
    totalError = Abs(top - givenPeak) + givenError + refinedError
    If totalError + GeomMax(0#, bound - top) > policy.PeakTolerance(GeomMin(top, givenPeak)) Then Exit Function
    Set fine = alternative
    details = details & " | Повтор от восходящей ветви с уменьшенным стартовым шагом: " & CStr(givenPeak) & " и " & CStr(top) & _
        "; частичные оценки " & CStr(givenError) & " и " & CStr(refinedError) & "; оценка погрешности " & CStr(totalError) & "."
    ConfirmPeakByReplay = True
End Function

' Доказывает близость принятого повторного пика к выдержанной нагрузке по одной нижней опоре.
' Проверяет поля на исходной предыстории. При необходимости меняет только пробное поле с тем же lambda.
Private Function VerifyRetryLowerSupport(ByVal spec As CMaterialModelSpec, ByVal path As CLoadPathVector, _
        ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal required As Double, _
        ByVal iterations As Long) As Double
    If fields Is Nothing Or trace Is Nothing Or path Is Nothing Or required <= 1# Then Exit Function
    If fields.Count <> trace.Count Then Exit Function
    Dim index As Long, fraction As Double, factor As Double, estimate As Double, refined As Double
    Dim offset() As Double, direction() As Double, observer As CCoupledNewtonSolver
    Dim origin() As Double, prior() As Double, earlier() As Double, width As Double
    On Error GoTo Interrupted
    path.Components offset, direction
    For index = 3 To trace.Count
        If mCapacityBudget.IsExpired Then Exit Function
        trace.ReadPoint index, fraction, factor
        If fraction = 1# And factor >= required Then
            If TryRecordedPeakError(spec, offset, direction, fields, index, factor, estimate, iterations, observer:=observer) Then
                If factor - estimate < required Then
                    origin = fields(index): prior = fields(index - 1): earlier = fields(index - 2)
                    width = observer.SpatialFieldDistance(prior, earlier)
                    If observer.TryRefineRecordedPhaseSupport(origin, factor, width, STRESS_TOLERANCE, _
                            RELATIVE_TOLERANCE, refined) Then estimate = GeomMin(estimate, refined)
                End If
                If factor - estimate >= required Then
                    VerifyRetryLowerSupport = factor - estimate
                    Exit Function
                End If
            End If
        End If
    Next index
    Exit Function
Interrupted:
    Dim number As Long, source As String, description As String
    number = Err.Number: source = Err.Source: description = Err.Description
    If number <> vbObjectError + 1874 Or source <> "CCoupledWallBudget" Then Err.Raise number, source, description
End Function

' Сохраняет достигнутую нагрузку повторной ветви, если завершилась проверка материала, а срок проверки пика истёк.
Private Function RetrySupportTimeOut(ByVal repeated As CCapacityResult, ByVal loadPath As String, _
        ByVal trace As CCoupledLoadTrace) As CCapacityResult
    Dim meta As New CResultMeta, unresolved As New CCapacityResult
    Dim maximum As Double, declined As Boolean, descending As Boolean
    If Not trace Is Nothing Then trace.ReadAcceptedStage RELATIVE_TOLERANCE, maximum, declined, descending
    meta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, _
        mCapacityPolicy.MaterialEndAwaitingPeakComment(mCapacityBudget.LimitComment, declined, descending), _
        repeated.ResultMeta.DiagnosticDetails
    unresolved.InitializeCoupledUnresolved meta, loadPath, repeated.LambdaCapacity, materialEndObserved:=True
    Set RetrySupportTimeOut = unresolved
End Function

' Проверяет сохранённое равновесие на входящей секущей после восстановления его материального префикса.
' Один наблюдатель принадлежит одной проверке, с неизменными операторами и моделью материалов.
Friend Function TryRecordedPeakError(ByVal spec As CMaterialModelSpec, ByRef offset() As Double, ByRef direction() As Double, _
        ByVal fields As Collection, ByVal index As Long, ByVal top As Double, ByRef estimate As Double, ByVal iterations As Long, _
        Optional ByRef peakActual As Variant, Optional ByVal checkpoint As CCoupledASDHistoryCheckpoint = Nothing, _
        Optional ByRef checkpointRestored As Boolean = False, Optional ByRef observer As CCoupledNewtonSolver = Nothing, _
        Optional ByVal useIncomingPhase As Boolean = False) As Boolean
    checkpointRestored = False
    If observer Is Nothing Then
        Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse, models As Object
        Dim meta As CResultMeta, fc As Double, ft As Double
        Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
        If meta.InternalStatus <> rsUnset Then Exit Function
        Set observer = CreateNewtonSolver(response, fc, ft, models)
    End If
    Dim solver As CCoupledNewtonSolver: Set solver = observer
    solver.SetWallBudget mCapacityBudget
    checkpointRestored = solver.TryRestoreASDHistory(checkpoint, fields, index - 1)
    If Not checkpointRestored Then
        If Not solver.ExtendObservedHistory(fields, index - 1) Then Exit Function
    End If
    Dim older() As Double, prior() As Double, field() As Double, movement() As Double, phase() As Double
    Dim coordinate As Double, spacing As Double, found As Double, checked() As Double, actual() As Double, i As Long
    older = fields(index - 2): prior = fields(index - 1): field = fields(index): movement = prior
    If useIncomingPhase Then
        For i = 1 To UBound(movement): movement(i) = field(i) - prior(i): Next i
        If Not solver.SelectSpatialDirectionControl(prior, field, movement, phase, coordinate, spacing) Then Exit Function
    Else
        For i = 1 To UBound(movement): movement(i) = prior(i) - older(i): Next i
        If Not solver.SelectSpatialDirectionControl(older, prior, movement, phase, coordinate, spacing) Then Exit Function
    End If
    coordinate = 0#
    For i = 1 To UBound(phase): coordinate = coordinate + phase(i) * field(i): Next i
    Dim direct As Boolean
    direct = solver.TryRecordedPhaseResponse(offset, direction, phase, coordinate, spacing, top, field, _
        STRESS_TOLERANCE, RELATIVE_TOLERANCE, estimate, actual)
    If Not direct Then
        If top = 0# Then Exit Function ' Резервный корректор допускает только положительный множитель.
        If Not mCapacityBudget Is Nothing Then
            If mCapacityBudget.IsExpired Then Exit Function
        End If
        If Not solver.TryGuidedEquilibrium(offset, direction, phase, coordinate, top, found, field, spacing, _
                STRESS_TOLERANCE, RELATIVE_TOLERANCE, iterations, checkSeed:=True) Then Exit Function
        If found <> top Or solver.GoverningMaterialUse(False) > 1# Then Exit Function
        solver.CopyTrial checked, actual
        For i = 1 To UBound(field)
            If checked(i) <> field(i) Then Exit Function
        Next i
        If Not solver.TrialLambdaUncertainty(STRESS_TOLERANCE, 0#, estimate, componentwise:=True) Then Exit Function
    End If
    If Not IsMissing(peakActual) Then peakActual = actual
    TryRecordedPeakError = (estimate > 0#)
End Function

' Подключает опорную квадратуру для плотного полного ASD с изгибом, кручением и сдвигом на фоне постоянного сдвига.
' Другие постановки продолжают использовать исходную последовательность фиксированного поиска.
Private Function SolveCapacityFixedWithGuide(ByVal loads As CSectionLoadState, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByVal initialLambda As Double, ByVal maximumLambda As Double, _
        ByVal LambdaTolerance As Double, ByVal maxIterations As Long, ByRef acceptedTrace As CCoupledLoadTrace, _
        ByVal progress As ICoupledContinuationProgress, ByVal relativeLambdaTolerance As Double) As CCapacityResult
    If mCalibratedASD Then
        Set SolveCapacityFixedWithGuide = SolveCapacityFixed(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, _
            maxIterations, acceptedTrace, progress, relativeLambdaTolerance)
        Exit Function
    End If
    Dim guidePlan As CCoupledDiscretization, path As CLoadPathVector, reason As String
    Dim guided As CCapacityResult, guidedFields As Collection, guidedTrace As CCoupledLoadTrace
    Dim adaptiveGuide As Boolean, startFromAcceptedPrincipalSeeds As Boolean, prepareJointArc As Boolean
    If mCalibratedASD And Not mCapacityStopAfterPeak And mUserForcePointTarget > 0 And maximumLambda > 1# And _
            initialLambda > 0# And LambdaTolerance > 0# And maxIterations > 0 Then
        Set path = BuildPath(loads, loadPath, reason)
        If Not path Is Nothing And Len(reason) = 0 Then
            Dim offset() As Double, direction() As Double: path.Components offset, direction
            ' При двух интервалах проверяем недорогую опору для траектории сдвига и постоянных усилий.
            ' Перенос поперечной силы изменяет также крутящий момент в расчётном центре.
            Dim shearWithFixedActions As Boolean
            shearWithFixedActions = (direction(1) = 0# And direction(2) = 0# And direction(3) = 0# And _
                HasShearWithFixedLoads(path) And _
                direction(4) = loads.TranslateLoadPointTorque(0#, direction(5), direction(6), mCenterX, mCenterY))
            adaptiveGuide = (mDiscretization.pointsPerSpan = 10 And shearWithFixedActions)
            ' Два переменных сдвига на плотной целевой квадратуре используют принятые стороны знаковых переходов.
            startFromAcceptedPrincipalSeeds = (mDiscretization.pointsPerSpan >= 10 And shearWithFixedActions And _
                direction(5) <> 0# And direction(6) <> 0#)
            prepareJointArc = (HasShearWithFixedLoads(path) And (direction(2) <> 0# Or direction(3) <> 0#) And _
                direction(4) = loads.TranslateLoadPointTorque(0#, direction(5), direction(6), mCenterX, mCenterY))
            If Not prepareJointArc Then prepareJointArc = UsesProportionalMaterialContinuation(loads, path)
            If prepareJointArc And UsesBiaxialShearTurn(loads, path) Then prepareJointArc = False
            If (adaptiveGuide And Not startFromAcceptedPrincipalSeeds) Or _
                    (direction(4) <> 0# And (direction(5) <> 0# Or direction(6) <> 0#) And _
                    (direction(2) <> 0# Or direction(3) <> 0#) And (offset(5) <> 0# Or offset(6) <> 0#)) Then
                Set guidePlan = mDiscretization.CreateCapacityGuidePlan(adaptiveGuide)
                If Not guidePlan Is Nothing Then
                    Set guided = SolveCapacityUsingGuide(loads, path, loadPath, spec, initialLambda, maximumLambda, _
                        LambdaTolerance, maxIterations, relativeLambdaTolerance, guidePlan, guidedFields, guidedTrace, adaptiveGuide)
                End If
            End If
        End If
    End If
    If guided Is Nothing Then
        Set SolveCapacityFixedWithGuide = SolveCapacityFixed(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, _
            acceptedTrace, progress, relativeLambdaTolerance, startFromAcceptedPrincipalSeeds:=startFromAcceptedPrincipalSeeds, _
            prepareJointArc:=prepareJointArc)
        Exit Function
    End If
    Dim resolved As CCapacityResult
    Set resolved = guided
    If Not guided.HasUltimatePoint And Not mCapacityBudget.IsExpired Then
        Dim repeated As CCapacityResult
        On Error GoTo Interrupted
        Set repeated = SolveCapacityFixed(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, maxIterations, _
            acceptedTrace, progress, relativeLambdaTolerance)
        GoTo Choose
Interrupted:
        If Err.Source <> "CCoupledWallBudget" Then Err.Raise Err.Number, Err.Source, Err.Description
        Set repeated = InterruptedCapacity(loadPath, Err.Description, acceptedTrace)
        Resume Choose
Choose:
        On Error GoTo 0
        Set resolved = CompleteCapacityRetry(guided, repeated, "Повтор после расчёта по опорной квадратуре. ")
        If repeated.HasUltimatePoint And guided.HasConfirmedLowerBound Then
            If guided.ConfirmedLowerLambda - repeated.LambdaCapacity > mCapacityPolicy.PeakTolerance(repeated.LambdaCapacity) Then
                guided.StoreCoupledStopComment "NumFail: предельная нагрузка повтора ниже проверенного равновесия целевой квадратуры."
                Set resolved = guided
            End If
        End If
    End If
    If resolved Is guided Then
        Set acceptedTrace = guidedTrace
        ReportAcceptedProgress progress, guidedFields, acceptedTrace, guided.ResultMeta
    End If
    Set SolveCapacityFixedWithGuide = resolved
End Function

' Разрешает раннюю смену координаты при повторе смешанного пути с принятым прогнозом знаковых границ.
Private Function UsesSmallReboundContinuation(ByVal loads As CSectionLoadState, ByVal path As CLoadPathVector, _
        ByVal acceptedBoundaryPrediction As Boolean) As Boolean
    If Not acceptedBoundaryPrediction Or Not mCalibratedASD Or mCapacityStopAfterPeak Then Exit Function
    If mBuildingQuadratureGuide Or mFollowingQuadratureGuide Then Exit Function
    Dim offset() As Double, direction() As Double
    path.Components offset, direction
    If offset(5) = 0# And offset(6) = 0# Then Exit Function
    If direction(5) = 0# And direction(6) = 0# Then Exit Function
    If direction(2) = 0# And direction(3) = 0# Then Exit Function
    UsesSmallReboundContinuation = (direction(4) <> loads.TranslateLoadPointTorque(0#, direction(5), direction(6), mCenterX, mCenterY))
End Function

' Смена координаты после пика применяется к пропорциональной траектории изгиба, собственного кручения и сдвига.
Private Function UsesProportionalMaterialContinuation(ByVal loads As CSectionLoadState, ByVal path As CLoadPathVector) As Boolean
    If mTransverse Is Nothing Then Exit Function
    If mTransverse.Count = 0 Then Exit Function
    Dim offset() As Double, direction() As Double, component As Long
    path.Components offset, direction
    For component = 1 To 6
        If offset(component) <> 0# Then Exit Function
    Next component
    If direction(2) = 0# And direction(3) = 0# Then Exit Function
    If direction(5) = 0# And direction(6) = 0# Then Exit Function
    UsesProportionalMaterialContinuation = (direction(4) <> loads.TranslateLoadPointTorque(0#, direction(5), direction(6), mCenterX, mCenterY))
End Function

' Строит опорную ветвь за отведённую часть общего срока и всегда восстанавливает целевой план.
Private Sub BuildCapacityGuideHistory(ByVal loads As CSectionLoadState, ByVal loadPath As String, ByVal spec As CMaterialModelSpec, _
        ByVal initialLambda As Double, ByVal maximumLambda As Double, ByVal LambdaTolerance As Double, ByVal iterations As Long, _
        ByVal relativeLambdaTolerance As Double, ByVal guidePlan As CCoupledDiscretization, _
        ByRef fields As Collection, ByRef trace As CCoupledLoadTrace, ByVal adaptiveGuide As Boolean)
    Dim globalClock As CCoupledWallBudget, guideClock As New CCoupledWallBudget, actualPlan As CCoupledDiscretization
    Dim cached As Object, originalOperators As CCoupledElasticState, preliminary As CCapacityResult
    Set globalClock = mCapacityBudget: Set actualPlan = mDiscretization: Set cached = mOperatorCache: Set originalOperators = mOperators
    globalClock.RequireAvailable
    Dim guideShare As Double: guideShare = CAPACITY_GUIDE_TIME_SHARE
    If adaptiveGuide Then guideShare = 0.4 ' При медленном построении оставляем 60% общего срока целевой квадратуре.
    guideClock.Initialize guideShare * globalClock.MaximumSeconds, globalClock
    Set mDiscretization = guidePlan: Set mOperatorCache = CreateObject("Scripting.Dictionary"): Set mCapacityBudget = guideClock
    Set mCompletedGuideFields = Nothing: Set mCompletedGuideTrace = Nothing
    mBuildingQuadratureGuide = True: mBuildingAdaptiveGuide = adaptiveGuide
    On Error GoTo Interrupted
    Set preliminary = SolveCapacityAttempt(loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, iterations, _
        trace, AcceptedFields:=fields, relativeLambdaTolerance:=relativeLambdaTolerance)
    GoTo RestoreContext
Interrupted:
    Dim number As Long, origin As String, failure As String
    number = Err.Number: origin = Err.Source: failure = Err.Description
    If number = vbObjectError + 1874 And origin = "CCoupledWallBudget" Then
        Set preliminary = InterruptedCapacity(loadPath, failure, trace, fields)
        number = 0
    ElseIf number = CAPACITY_GUIDE_READY And origin = CAPACITY_GUIDE_READY_SOURCE Then
        Set fields = mCompletedGuideFields: Set trace = mCompletedGuideTrace
        number = 0
    End If
    Resume RestoreContext
RestoreContext:
    On Error GoTo 0
    Set mCapacityBudget = globalClock: Set mDiscretization = actualPlan: Set mOperatorCache = cached: Set mOperators = originalOperators
    Set mCompletedGuideFields = Nothing: Set mCompletedGuideTrace = Nothing
    Set mCapacityActiveBranch = Nothing: mBuildingQuadratureGuide = False: mBuildingAdaptiveGuide = False
    If number <> 0 Then Err.Raise number, origin, failure
End Sub

' Уравновешивает опорные приращения на целевой квадратуре с нулевой историей и доводит собственную ветвь до материала.
Private Function SolveCapacityUsingGuide(ByVal loads As CSectionLoadState, ByVal path As CLoadPathVector, ByVal loadPath As String, _
        ByVal spec As CMaterialModelSpec, ByVal initialLambda As Double, ByVal maximumLambda As Double, ByVal LambdaTolerance As Double, _
        ByVal iterations As Long, ByVal relativeLambdaTolerance As Double, ByVal guidePlan As CCoupledDiscretization, _
        ByRef fields As Collection, ByRef trace As CCoupledLoadTrace, ByVal adaptiveGuide As Boolean) As CCapacityResult
    Dim guideFields As Collection, guideTrace As CCoupledLoadTrace
    BuildCapacityGuideHistory loads, loadPath, spec, initialLambda, maximumLambda, LambdaTolerance, iterations, _
        relativeLambdaTolerance, guidePlan, guideFields, guideTrace, adaptiveGuide
    If guideFields Is Nothing Or guideTrace Is Nothing Then Exit Function
    If guideFields.Count < 3 Or guideFields.Count <> guideTrace.Count Or mCapacityBudget.IsExpired Then Exit Function
    Dim guideSeconds As Double: guideSeconds = mCapacityBudget.ElapsedSeconds
    Dim response As New CCoupledReinforcedResponse, concrete As New CCoupledConcreteResponse, models As Object
    Dim fc As Double, ft As Double, meta As CResultMeta, guideDetails As String
    Dim guided As New CCoupledASDGuidedContinuation, tail As New CCoupledASDGuidedContinuation, solved As CCoupledASDGuidedContinuation
    Dim solver As CCoupledNewtonSolver, checker As CCoupledNewtonSolver, shortened As Collection, shorterTrace As CCoupledLoadTrace
    Dim offset() As Double, direction() As Double, deferred As Boolean, expired As Boolean
    Dim limitLambda As Double, actual() As Double, target() As Double, ultimate() As Double, design As Boolean, witness As Long, details As String
    Dim capacity As New CCapacityResult
    On Error GoTo Interrupted
    mFollowingQuadratureGuide = True
    Set meta = PrepareResponse(spec, concrete, response, fc, ft, models)
    If meta.InternalStatus <> rsUnset Then GoTo ReleaseGuideSolver
    Set solver = CreateNewtonSolver(response, fc, ft, models)
    guided.ShortenQuadratureGuide solver, guideFields, guideTrace, relativeLambdaTolerance, shortened, shorterTrace
    guideDetails = "Опорная квадратура: " & CStr(guidePlan.pointsPerSpan) & " узлов на интервал по оси; построена за " & _
        CStr(guideSeconds) & " с; оставлено " & CStr(shortened.Count) & " из " & CStr(guideFields.Count) & " состояний."
    If adaptiveGuide Then guided.UseAdaptiveGuideRecovery: tail.UseAdaptiveGuideRecovery
    Set solved = guided
    guided.FollowQuadratureGuide solver, path, shortened, shorterTrace, mCapacityPolicy, mCapacityBudget, maximumLambda, iterations, _
        STRESS_TOLERANCE, RELATIVE_TOLERANCE
    guided.CopyAccepted fields, trace
    guideDetails = guideDetails & " По направляющей принято " & CStr(fields.Count) & " состояний за " & _
        CStr(mCapacityBudget.ElapsedSeconds - guideSeconds) & " с."
    If fields.Count < 3 Or mCapacityBudget.IsExpired Then GoTo GuideUnresolved
    path.Components offset, direction
    tail.UseRecoveredGrowthPrediction True
    Dim tailResponse As New CCoupledReinforcedResponse, tailConcrete As New CCoupledConcreteResponse, tailSolver As CCoupledNewtonSolver
    InitializePointResponse tailConcrete, tailResponse, fc, ft, models
    Set tailSolver = CreateNewtonSolver(tailResponse, fc, ft, models)
    Set solved = tail
    tail.FollowSpatialTurn tailSolver, offset, direction, fields, trace, mCapacityPolicy, mCapacityBudget, maximumLambda, iterations, _
        STRESS_TOLERANCE, RELATIVE_TOLERANCE, False, deferred, reduceFirstStep:=True
    If Not tail.CopyLimit(limitLambda, actual, design, witness, details) Then GoTo GuideUnresolved
    If limitLambda < tail.BestLambda Or mCapacityBudget.IsExpired Then GoTo GuideUnresolved
    Dim checkResponse As New CCoupledReinforcedResponse, checkConcrete As New CCoupledConcreteResponse
    InitializePointResponse checkConcrete, checkResponse, fc, ft, models
    Set checker = CreateNewtonSolver(checkResponse, fc, ft, models)
    design = tail.VerifyQuadratureGuideDesign(checker)
    If Not design Or mCapacityBudget.IsExpired Then GoTo GuideUnresolved
    tail.CopyAccepted fields, trace
    path.TargetSix limitLambda, target: ultimate = target
    loads.MoveResultantsToLoadPoint mCenterX, mCenterY, ultimate
    details = details & " " & guideDetails
    capacity.InitializeCoupledLimit limitLambda, ultimate, loadPath, MaterialLimitComment(witness, cplConcreteCompression), Nothing, _
        details, False, cplConcreteCompression, response.HasConcreteLimits, design
    capacity.StoreCoupledStopComment ShortMaterialStop(witness, cplConcreteCompression)
    SaveCapacityFields capacity, solver, spec, fields, response, concrete, models, target, actual, fc, ft
    Set SolveCapacityUsingGuide = capacity
    GoTo ReleaseGuideSolver
Interrupted:
    Dim number As Long, origin As String, failure As String
    number = Err.Number: origin = Err.Source: failure = Err.Description
    If number <> vbObjectError + 1874 Or origin <> "CCoupledWallBudget" Then
        mFollowingQuadratureGuide = False
        Err.Raise number, origin, failure
    End If
    expired = True: Resume GuideUnresolved
GuideUnresolved:
    If solved Is Nothing Then GoTo ReleaseGuideSolver
    If guided.BestLambda - solved.BestLambda > 0# Then Set solved = guided
    solved.CopyAccepted fields, trace
    If solved.BestLambda <= 0# And Not expired And Not mCapacityBudget.IsExpired Then GoTo ReleaseGuideSolver
    Dim lower As Double, observedDecline As Boolean, descending As Boolean
    trace.ReadAcceptedStage RELATIVE_TOLERANCE, lower, observedDecline, descending
    expired = expired Or mCapacityBudget.IsExpired
    Dim stopCause As String: stopCause = "NumFail"
    If expired Then stopCause = mCapacityBudget.LimitComment
    Dim comment As String
    If limitLambda > 0# And limitLambda >= lower Then
        comment = stopCause & ": контроль НДС при заданной нагрузке не завершён."
    Else
        comment = mCapacityPolicy.UnfinishedComment(stopCause, False, descending, False, _
            observedDecline:=observedDecline, materialAwaitingPeak:=limitLambda > 0#)
    End If
    Set meta = New CResultMeta
    If expired Then
        meta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, comment
    ElseIf solved.ReturnedToZero Then
        meta.SetResult rsNumericalFailure, rcLoadPathReturnedToZero, rkCapacity, _
            mCapacityPolicy.UnfinishedComment("Достигнуто " & ChrW$(&H3BB) & " = 0", False, False, False)
    Else
        meta.SetSolverFailure sfcNumericalFailure, rkCapacity, comment, True
    End If
    capacity.InitializeCoupledUnresolved meta, loadPath, lower
    capacity.AppendCoupledSearchDiagnostic guideDetails & " На целевой квадратуре принято состояний: " & CStr(fields.Count) & "."
    Set SolveCapacityUsingGuide = capacity
ReleaseGuideSolver:
    mFollowingQuadratureGuide = False
End Function

' Применяет ранний переход при изменении одного изгибающего момента и двух поперечных сил.
Private Function UsesBiaxialShearTurn(ByVal loads As CSectionLoadState, ByVal path As CLoadPathVector) As Boolean
    If Not mCalibratedASD Or mCapacityStopAfterPeak Or mAutomaticIntegration Then Exit Function
    If Not HasShearWithFixedLoads(path) Then Exit Function
    Dim offset() As Double, direction() As Double
    path.Components offset, direction
    If direction(5) = 0# Or direction(6) = 0# Then Exit Function
    If (direction(2) = 0#) = (direction(3) = 0#) Then Exit Function
    UsesBiaxialShearTurn = (direction(4) = loads.TranslateLoadPointTorque(0#, direction(5), direction(6), mCenterX, mCenterY))
End Function

' Разрешает переход на растягивающую координату при прямом поиске со сдвигом и постоянными усилиями.
Private Function HasShearWithFixedLoads(ByVal path As CLoadPathVector) As Boolean
    If mBuildingQuadratureGuide Or mFollowingQuadratureGuide Then Exit Function
    Dim offset() As Double, direction() As Double, component As Long
    path.Components offset, direction
    If direction(5) = 0# And direction(6) = 0# Then Exit Function
    For component = 1 To UBound(offset)
        If offset(component) <> 0# Then HasShearWithFixedLoads = True: Exit Function
    Next component
End Function
