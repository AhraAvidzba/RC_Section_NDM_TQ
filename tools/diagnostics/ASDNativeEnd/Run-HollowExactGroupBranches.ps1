param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$DiagnosticSources,
    [Parameter(Mandatory)][string]$Plan,
    [Parameter(Mandatory)][string]$Output,
    [ValidatePattern('^(full|peak)-(?:0?[1-9]|[1-5][0-9]|6[0-3])-[12]$')][string]$CaseName = 'full-34-1',
    [switch]$ConfigureWorksheetPath,
    [double]$SoleComponentLoad,
    [switch]$ForcePointQuarterTurn,
    [string]$ReplayWorksheetFieldsPath,
    [ValidateRange(0,100000)][int]$ReplayWorksheetStepAfter = 0,
    [switch]$CompareWorksheetPhaseDirections,
    [switch]$CompareWorksheetAnchorTangent,
    [switch]$CompareWorksheetOutgoingTangent,
    [switch]$CompareWorksheetTranslatedSeed,
    [switch]$CompareWorksheetFixedWindow,
    [switch]$ExportWorksheetMaterialReplay,
    [switch]$MeasureRecordedMaterialProof,
    [switch]$MeasureRecordedSignedSteelBound,
    [switch]$AuditMaterialResultantBound,
    [switch]$RetargetWithinMaterialBand,
    [ValidatePattern('^\d+(,\d+)*$')][string]$MeasureRecordedDropPhasesAt,
    [switch]$FollowRecordedWorksheet,
    [switch]$UseSignedSteelInRecordedContinuation,
    [switch]$UseSteelResolutionFloor,
    [switch]$ConditionedEnvelopeWindow,
    [switch]$ColdConditionedEnvelopeWindow,
    [switch]$ReopenConditionedEnvelopeWindow,
    [string]$ConditionedEnvelopeSeedAuditPath,
    [switch]$RankEnvelopeWindowSeeds,
    [switch]$AcceptAffineWindowSeed,
    [switch]$ClosestFeasibleWindowSeed,
    [switch]$FollowWorksheetWindowReserve,
    [switch]$ColdWorksheetWindowReserve,
    [switch]$ColdWindowAtFirstRefusal,
    [switch]$WindowBeforeCorrectionAfterContraction,
    [switch]$RetryContractedWindowWidth,
    [ValidateSet('1.5','2')][string]$RecordedReserveSpan = '1.5',
    [switch]$CheckExpandedSecant,
    [switch]$UseRejectedSecantWidth,
    [switch]$CheckSecantBeforeCorrection,
    [switch]$CheckAnchorTangentAfterSecant,
    [switch]$CheckReboundSecant,
    [switch]$RecoverContractedSecant,
    [switch]$GrowContractedPredictor,
    [ValidateSet(2,4)][int]$ContractedPredictorCuts = 4,
    [switch]$DeferNearbyMaterialOnRebound,
    [switch]$UseCurrentSolverSources,
    [switch]$UseCurrentColdPhaseCore,
    [switch]$CoreWindowCorrection,
    [switch]$CoreWindowContinuation,
    [switch]$OutgoingWindowRecovery,
    [switch]$ReleaseOutgoingWindow,
    [switch]$UseAdjacentInitialWindow,
    [switch]$NarrowAdjacentWindow,
    [switch]$ExactAdjacentPhase,
    [switch]$OrthogonalPhaseTrust,
    [switch]$ReplayInitialWindow,
    [switch]$ExtendFixedPhaseBudget,
    [switch]$ShortFirstFixedPhaseStage,
    [switch]$LimitFixedPhaseGrowth,
    [switch]$TraceWindowTrials,
    [switch]$PreferShortWindowAfterContraction,
    [switch]$ProbeHalfInitialWindow,
    [switch]$PreferOrdinaryAfterOrdinaryWindow,
    [switch]$PreferOrdinaryOnFirstCut,
    [switch]$CloseContractedWindowGap,
    [switch]$UseBestFixedStageForecast,
    [switch]$ResumeAcceptedWindow,
    [switch]$SurveyWindowWidths,
    [switch]$DeferWideWindowOnSpike,
    [switch]$ContractOnInitialResidual,
    [switch]$ProbeWindowMaterialCoordinate,
    [switch]$RefineMaterialArcPhase,
    [switch]$FinishMaterialArcWithWindow,
    [switch]$ContinueWindowWithMaterialForecast,
    [switch]$AnalyticalMaterialArcGradient,
    [switch]$BenchmarkMaterialArcGradient,
    [switch]$TraceWindowAdmission,
    [switch]$ProbeWindowAdmissibleCorrection,
    [switch]$GrowStableWindow,
    [switch]$KeepStockPostTargetOrder,
    [switch]$NormalizeCorePostTargetStart,
    [switch]$ReadCapacityFields,
    [switch]$SkipSourceExport,
    [switch]$Combine,
    [switch]$CuttingPlanes,
    [switch]$ArcPlanes,
    [switch]$ProjectedLoad,
    [switch]$TerminalWitness,
    [switch]$FollowPhase,
    [switch]$AcceptedPhaseRadius,
    [switch]$ArcMinimax,
    [switch]$ArcCuts,
    [switch]$ProtectMaterialFaces,
    [ValidateRange(0.0625,0.875)][double]$DefectFraction,
    [ValidateRange(0.0,0.25)][double]$DefectStageShare,
    [switch]$GrowthAfterCheapDefectStage,
    [switch]$DefectGrowthAfterPeakOnly,
    [switch]$BoundDefectExtrapolation,
    [ValidateRange(1.05,2.0)][double]$PhaseSpan,
    [switch]$SlabProjectionReserve,
    [switch]$RecomputeArcBasis,
    [switch]$ReuseArcBasis,
    [switch]$TraceArcCorrections,
    [switch]$ArcSecantRepair,
    [switch]$ArcDirectFirst,
    [switch]$InterleaveArc,
    [switch]$AdaptiveArcOrder,
    [switch]$RetainArcSeed,
    [switch]$ComparePeakPhases,
    [switch]$PeakSupportProbe,
    [switch]$CaptureRefinedDropField,
    [ValidateRange(1,180)][int]$PhaseCalls = 40,
    [switch]$PreferProjectedPhase,
    [switch]$ProbeDirections,
    [switch]$ProbeSeeds,
    [switch]$ProbeYieldTurn,
    [switch]$FitYieldDirection,
    [switch]$ColdYieldEntrance,
    [switch]$RefreshColdYieldDirection,
    [switch]$ColdWindowHandoff,
    [switch]$KeepStockFieldContinuation,
    [switch]$ReturnToStockOnWindowFailure,
    [ValidateRange(0,200)][int]$RejectWindowCandidateAfter,
    [switch]$WindowSlopeByFieldDistance,
    [switch]$CostWindowHandoff,
    [switch]$ProfileStockField,
    [switch]$ProfilePhaseRecovery,
    [switch]$PreferTrustBeforeAlternative,
    [ValidateRange(0.1,0.5)][double]$MaterialBandEntryFraction = 0.5,
    [switch]$TraceTensilePhase,
    [switch]$PreferHalfTensilePhase,
    [switch]$KeepTensileTrustTrial,
    [switch]$PreferRecentStockWidth,
    [switch]$RecentWidthRequiresRejection,
    [ValidateRange(1,2)][int]$RecentWidthRejectionLookback = 1,
    [switch]$ConfirmSpeculativeStockDrop,
    [switch]$RetainVerifiedStockDrop,
    [switch]$RespectMaterialProbeOrder,
    [switch]$PreferCloserMaterialOnContraction,
    [switch]$AdvanceNearbyMaterialOnSlowdown,
    [switch]$CurrentNearbyMaterialOrder,
    [switch]$DeferNearbyRectangularReserve,
    [switch]$DeferRepeatedNearbyRectangularReserve,
    [switch]$EarlyShortSecantAfterTangentFail,
    [switch]$RequireResolvedSecantWidth,
    [switch]$ClampRecentWidthToPhaseRange,
    [switch]$PreferMidpointAfterShortPhase,
    [switch]$AdvanceNearbyMaterialAtFirstDecline,
    [switch]$RequireMeasuredMaterialStepScale,
    [switch]$ReuseStockResidual,
    [ValidateSet('Reuse','Verify')][string]$ReserveLinearization,
    [switch]$ProfileTangentReuse,
    [switch]$ProfileSpatialAssembly,
    [switch]$ReuseUniformConcreteAssembly,
    [switch]$WarmStartWindowDefect,
    [switch]$JoinWindowDefectStagesAfterTurn,
    [ValidateRange(48,512)][int]$ForceCacheCapacity = 48,
    [switch]$TrustChordStep,
    [switch]$MinimaxProjectedReactions,
    [switch]$CoupleProjectedReactions,
    [switch]$WindowMinimaxReactions,
    [switch]$JointWindowReactionStep,
    [switch]$KinematicCompressionWindow,
    [switch]$IndependentKinematicCone,
    [switch]$KinematicPhysicalStepScale,
    [switch]$KinematicRecentPhysicalWidth,
    [switch]$RetryOrdinaryAfterWindowTurn,
    [switch]$OrdinaryWindowWaitForRegrowth,
    [ValidateSet('Profile','Fused','Audit','Minimax')][string]$FactorizationProfile,
    [switch]$PostPeakArcGrowth,
    [ValidateSet('Window','Last','Tangent','TangentThenWindow','FiniteTangent','WindowThenLast')][string]$PhaseDirection = 'Window',
    [ValidateRange(0.001,2.0)][double]$InitialPhasePermille = 0.05,
    [ValidateRange(0.001,2.0)][double]$MaximumPhasePermille = 0.25,
    [ValidateRange(1,240)][int]$SearchSeconds,
    [ValidateRange(0,99)][double]$CapacityRelativeTolerancePercent,
    [switch]$RelaxTrialCone,
    [ValidateRange(0.125,0.875)][double]$PhaseFraction
)

$ErrorActionPreference = 'Stop'

$singleComponent = $PSBoundParameters.ContainsKey('SoleComponentLoad')
$singleMask = [int]($CaseName.Split('-')[1])
if ($singleComponent -and (!$ConfigureWorksheetPath -or $ReplayWorksheetFieldsPath -or $SoleComponentLoad -eq 0.0 -or
        [double]::IsNaN($SoleComponentLoad) -or [double]::IsInfinity($SoleComponentLoad))) {
    throw 'Одиночное усилие должно быть ненулевым числом в холодном расчёте с настройкой пути.'
}
if ($singleComponent -and $singleMask -notin 1,2,4,8,16,32) {
    throw 'Для одиночного усилия требуется ровно одна масштабируемая компонента.'
}
if ($GrowStableWindow -and (!$KeepStockPostTargetOrder -or $ReplayWorksheetFieldsPath -or
        $TraceWindowAdmission -or $ContinueWindowWithMaterialForecast -or $ColdWorksheetWindowReserve)) {
    throw 'Рост ширины проверяется на холодной траектории со штатными оконными пробами.'
}
if ($ForcePointQuarterTurn -and (!$singleComponent -or !$UseCurrentSolverSources -or $singleMask -notin 16,32)) {
    throw 'Поворот квадратуры проверяется на одиночной поперечной силе с текущими модулями.'
}
if ($ReplayWorksheetFieldsPath -and (!$ConfigureWorksheetPath -or !$UseCurrentColdPhaseCore)) {
    throw 'Повтор сохранённых полей требует выбора пути на листе и действующего ядра.'
}
if ($ReplayWorksheetStepAfter -gt 0 -and !$ReplayWorksheetFieldsPath) { throw 'Не передан файл сохранённой ветви.' }
if ($CompareWorksheetPhaseDirections -and (!$ReplayWorksheetFieldsPath -or $ReplayWorksheetStepAfter -lt 5)) {
    throw 'Для сравнения направлений нужна сохранённая опора после четырёх шагов.'
}
if ($CompareWorksheetAnchorTangent -and !$CompareWorksheetPhaseDirections) {
    throw 'Касательная в принятом поле сравнивается на общей фазовой ширине.'
}
if ($CompareWorksheetOutgoingTangent -and !$CompareWorksheetPhaseDirections) {
    throw 'Исходящая касательная сравнивается на общей фазовой ширине.'
}
if ($CompareWorksheetTranslatedSeed -and !$CompareWorksheetOutgoingTangent) {
    throw 'Перенос прогноза проверяется на исходящей касательной.'
}
if ($CompareWorksheetFixedWindow -and !$CompareWorksheetOutgoingTangent) {
    throw 'Фиксированная фаза сравнивается на исходящей касательной.'
}
if ($ExportWorksheetMaterialReplay -and !$ReplayWorksheetFieldsPath) { throw 'Для передачи материала нужна принятая история.' }
if ($MeasureRecordedMaterialProof -and !$ReplayWorksheetFieldsPath) { throw 'Для оценки погрешности нужна принятая история.' }
if ($MeasureRecordedSignedSteelBound -and (!$MeasureRecordedMaterialProof -or !$UseCurrentSolverSources)) {
    throw 'Для знаковой оценки стали нужны записанная материальная опора и исходники решателя.'
}
if ($AuditMaterialResultantBound -and (!$MeasureRecordedMaterialProof -or !$KeepStockPostTargetOrder)) {
    throw 'Для аудита проекции усилий нужна штатная оценка сохранённой материальной опоры.'
}
if ($RetargetWithinMaterialBand -and !$KeepStockPostTargetOrder) {
    throw 'Проверка фактической деформации применяется к штатной материальной поправке.'
}
if ($MeasureRecordedDropPhasesAt) {
    if (!$ReplayWorksheetFieldsPath) { throw 'Для сравнения фаз нужна принятая история.' }
    $dropPhaseIndices = @($MeasureRecordedDropPhasesAt.Split(',') | ForEach-Object { [int]$_ } | Sort-Object -Unique)
    if ($dropPhaseIndices[0] -lt 3) { throw 'Сравнение фаз начинается с третьего принятого поля.' }
}
if ($FollowRecordedWorksheet -and (!$ReplayWorksheetFieldsPath -or $ReplayWorksheetStepAfter -ne 0 -or
        $CompareWorksheetPhaseDirections -or !$KeepStockPostTargetOrder)) {
    throw 'Продолжение с опоры требует сохранённой истории и действующих исходников решателя.'
}
if ($UseSignedSteelInRecordedContinuation -and (!$FollowRecordedWorksheet -or !$UseCurrentSolverSources)) {
    throw 'Знаковая оценка в ветви требует продолжения записанной истории и исходников решателя.'
}
if ($UseSteelResolutionFloor -and !$UseSignedSteelInRecordedContinuation) {
    throw 'Проверка чувствительности требует знаковой оценки нагрузки.'
}
if ($FollowWorksheetWindowReserve -and !$FollowRecordedWorksheet) { throw 'Резерв окна проверяется от общей сохранённой опоры.' }
if ($ConditionedEnvelopeWindow -and !$FollowRecordedWorksheet) { throw 'Энергетическая фаза проверяется от сохранённой опоры.' }
if ($ColdConditionedEnvelopeWindow -and ($ReplayWorksheetFieldsPath -or !$UseCurrentColdPhaseCore -or !$KeepStockPostTargetOrder)) {
    throw 'Холодное энергетическое окно требует штатного продолжения от нулевой истории.'
}
if ($ReopenConditionedEnvelopeWindow -and !($ConditionedEnvelopeWindow -or $ColdConditionedEnvelopeWindow)) {
    throw 'Повторное открытие требует активной энергетической фазы.'
}
if (($ConditionedEnvelopeSeedAuditPath -or $RankEnvelopeWindowSeeds) -and !$ConditionedEnvelopeWindow) {
    throw 'Сравнение прогнозов требует энергетического окна на сохранённой опоре.'
}
if ($ColdWorksheetWindowReserve -and ($ReplayWorksheetFieldsPath -or !$UseCurrentColdPhaseCore -or !$KeepStockPostTargetOrder)) {
    throw 'Холодное сравнение резерва требует штатной ветви из действующих исходников.'
}
if ($ColdWindowAtFirstRefusal -and !$ColdWorksheetWindowReserve) { throw 'Ранний вход проверяется в холодном опыте с резервом окна.' }
if ($WindowBeforeCorrectionAfterContraction -and (!$ColdWorksheetWindowReserve -and !$FollowWorksheetWindowReserve)) {
    throw 'Ранний вход после сокращения шага требует включённого резерва окна.'
}
if ($RetryContractedWindowWidth -and !$WindowBeforeCorrectionAfterContraction) {
    throw 'Повтор на меньшей ширине сравнивается при раннем входе в окно.'
}
if ($RecordedReserveSpan -ne '1.5' -and !$FollowWorksheetWindowReserve -and !$ColdWorksheetWindowReserve) {
    throw 'Ширина задаётся для активного опыта с резервом окна.'
}
if ($CheckExpandedSecant -and (!$UseCurrentColdPhaseCore -or $ReplayWorksheetFieldsPath)) {
    throw 'Проверка расширенного секущего шага применяется только в холодном продолжении.'
}
if ($UseRejectedSecantWidth -and !$CheckExpandedSecant) { throw 'Не включена проверка расширенного секущего шага.' }
if ($CheckSecantBeforeCorrection -and (!$CheckExpandedSecant -or $UseRejectedSecantWidth)) {
    throw 'Ранний секущий прогноз заменяет позднюю проверку исходной ширины.'
}
if ($CheckAnchorTangentAfterSecant -and !$CheckSecantBeforeCorrection) {
    throw 'Резерв касательной сравнивается после проверки ранней секущей.'
}
if ($CheckReboundSecant -and !$CheckSecantBeforeCorrection) {
    throw 'Резерв после возобновления роста требует ранней проверки секущей.'
}
if ($RecoverContractedSecant -and !$KeepStockPostTargetOrder) {
    throw 'Проверка сокращённой секущей требует действующего порядка продолжения.'
}
if ($GrowContractedPredictor -and !$KeepStockPostTargetOrder) { throw 'Проверка роста короткого шага требует штатного продолжения.' }
if ($DeferNearbyMaterialOnRebound -and (!$UseCurrentColdPhaseCore -or $ReplayWorksheetFieldsPath)) {
    throw 'Перестановка фаз проверяется в холодном расчёте текущего решателя.'
}
if ($ArcPlanes -and (!$Combine -or $RelaxTrialCone)) { throw 'Плоскости дуги требуют совместной поправки со строгим радиусом.' }
if ($ProjectedLoad -and !$Combine) { throw 'Исключение линейной нагрузки требует совместной поправки.' }
if ($TerminalWitness -and ($Combine -or $FollowPhase -or $PSBoundParameters.ContainsKey('PhaseFraction'))) {
    throw 'Проверка материального окончания выполняется отдельно от поправки.'
}
if ($FollowPhase -and ($InitialPhasePermille -gt $MaximumPhasePermille -or $PSBoundParameters.ContainsKey('PhaseFraction'))) {
    throw 'Для оконной фазы нужна исходная ширина не больше максимальной.'
}
if ($AcceptedPhaseRadius -and !$FollowPhase) { throw 'Радиус от опоры применяется к оконной фазе.' }
if ($ArcMinimax -and (!$ProjectedLoad -or !$ArcPlanes)) { throw 'Минимаксная дуга требует исключения нагрузки и геометрических строк.' }
if ($ArcCuts -and !$ArcMinimax) { throw 'Касательные к вынесенным пробам применимы в минимаксной дуге.' }
if ($ProtectMaterialFaces -and !$ArcMinimax) { throw 'Материальные грани уточняют минимаксную дугу.' }
if ($PSBoundParameters.ContainsKey('DefectFraction') -and (!$ArcMinimax -or $ProtectMaterialFaces)) {
    throw 'Постепенное снятие невязки проверяется отдельно от ограничения материальных ветвей.'
}
if ($DefectStageShare -gt 0 -and !$PSBoundParameters.ContainsKey('DefectFraction')) {
    throw 'Доля невязки относится только к промежуточным стадиям построения прогноза.'
}
if (($GrowthAfterCheapDefectStage -or $BoundDefectExtrapolation) -and !$PSBoundParameters.ContainsKey('DefectFraction')) {
    throw 'Настройка способа прогноза требует промежуточных стадий снятия невязки.'
}
if ($DefectGrowthAfterPeakOnly -and (!$GrowthAfterCheapDefectStage -or !$PostPeakArcGrowth)) {
    throw 'Рост после пика требует адаптивных стадий и проверки удаления от максимума.'
}
$usesPhaseSpan = $PSBoundParameters.ContainsKey('PhaseSpan')
if ($usesPhaseSpan -and (!$FollowPhase -or !$ArcMinimax -or $ProbeSeeds -or $ProtectMaterialFaces)) {
    throw 'Диапазон фазового шага проверяется в оконной минимаксной поправке.'
}
if ($SlabProjectionReserve -and (!$usesPhaseSpan -or !$PSBoundParameters.ContainsKey('DefectFraction'))) {
    throw 'Резерв проекции проверяется в фазовом диапазоне при снятии невязки.'
}
if ($RecomputeArcBasis -and !$usesPhaseSpan) { throw 'Пересчёт базиса проверяется в изолированной фазовой поправке.' }
if ($ReuseArcBasis -and !$RecomputeArcBasis) { throw 'Повторное применение базиса требует изолированной фазовой поправки.' }
if ($TraceArcCorrections -and !$ArcMinimax) { throw 'Трассировка относится к минимаксной поправке.' }
if ($ArcSecantRepair -and (!$usesPhaseSpan -or !$RecomputeArcBasis)) {
    throw 'Секущая поправка проверяется в фазовом диапазоне с пересчётом базиса.'
}
if ($ArcDirectFirst -and (!$usesPhaseSpan -or !$PSBoundParameters.ContainsKey('DefectFraction'))) {
    throw 'Прямая проба сравнивается с постепенным снятием невязки.'
}
if ($InterleaveArc -and (!$ArcDirectFirst -or !$PreferProjectedPhase -or $ProbeDirections -or $ProbeSeeds)) {
    throw 'Чередование требует короткой прямой пробы и минимаксной фазовой поправки.'
}
if ($AdaptiveArcOrder -and (!$UseCurrentColdPhaseCore -or !$ArcDirectFirst -or !$PreferProjectedPhase -or $InterleaveArc)) {
    throw 'Адаптивный порядок требует холодной фазы с отдельной короткой прямой пробой.'
}
if ($RetainArcSeed -and (!$ArcDirectFirst -or $InterleaveArc)) {
    throw 'Перенос прямого прогноза проверяется в единой фазовой поправке.'
}
if ($PeakSupportProbe -and !$ComparePeakPhases) { throw 'Проверка нижней опоры выполняется после сравнения фаз.' }
if ($CaptureRefinedDropField -and !$UseCurrentSolverSources) { throw 'Запись правого поля требует штатных исходников решателя.' }
$phaseSpanValue = if ($usesPhaseSpan) { $PhaseSpan.ToString('G17',[Globalization.CultureInfo]::InvariantCulture) } else { '1#' }
if ($PreferProjectedPhase -and (!$FollowPhase -or !$ProjectedLoad)) { throw 'Порядок поправок применим только в оконной фазе с резервом.' }
if ($ProbeDirections -and (!$FollowPhase -or !$ArcMinimax)) { throw 'Сравнение направлений требует минимаксной оконной фазы.' }
if ($ProbeDirections -and $PhaseDirection -in @('TangentThenWindow','WindowThenLast')) {
    throw 'Смена направления проверяется при продолжении.'
}
if ($ProbeYieldTurn -and (!$UseCurrentSolverSources -or !$FollowPhase -or $ProbeDirections -or $ProbeSeeds -or
        $ColdWindowHandoff -or $CoreWindowCorrection -or $usesPhaseSpan)) {
    throw 'Касательная проверяется отдельной локальной пробой с текущей фазой и рабочими исходниками.'
}
if ($FitYieldDirection -and !$ProbeYieldTurn) { throw 'Построение касательной проверяется на общей опорной истории.' }
if ($ColdYieldEntrance -and (!$UseCurrentSolverSources -or !$FollowPhase -or $ColdWindowHandoff -or
        $ProbeYieldTurn -or $ProbeDirections -or $ProbeSeeds -or $CoreWindowCorrection -or $usesPhaseSpan)) {
    throw 'Холодный вход с касательной проверяется отдельным пуском текущих модулей.'
}
if ($RefreshColdYieldDirection -and !$ColdYieldEntrance) { throw 'Повторная смена оси проверяется с холодным входом в направленную фазу.' }
if ($ProbeSeeds -and (!$FollowPhase -or !$ArcMinimax -or $ProbeDirections -or $PhaseDirection -ne 'Window')) {
    throw 'Сравнение прогнозов требует отдельной пробы минимаксного корректора с оконной фазой.'
}
if ($ColdWindowHandoff -and (!$FollowPhase -or !$ArcMinimax -or $ProbeDirections -or $ProbeSeeds)) {
    throw 'Холодное переключение проверяется только при непрерывном фазовом продолжении.'
}
if ($UseCurrentColdPhaseCore -and (!$UseCurrentSolverSources -or !$ColdWindowHandoff)) {
    throw 'Обновление обычной фазы применяется к холодному расчёту из текущих исходников.'
}
if ($ReturnToStockOnWindowFailure -and (!$UseCurrentColdPhaseCore -or $KeepStockFieldContinuation)) {
    throw 'Возврат к штатным пробам проверяется после оконной поправки из текущих исходников.'
}
if ($CoreWindowCorrection -and (!$UseCurrentColdPhaseCore -or !$SlabProjectionReserve -or !$ArcCuts -or !$ArcSecantRepair -or
        !$ArcDirectFirst -or !$ReuseArcBasis -or !$DefectGrowthAfterPeakOnly -or $DefectFraction -ne .25 -or
        $DefectStageShare -ne .001 -or $BoundDefectExtrapolation -or $RetainArcSeed -or $ProtectMaterialFaces)) {
    throw 'Перенесённый корректор проверяется с согласованным набором численных параметров.'
}
if ($CoreWindowContinuation -and (!$CoreWindowCorrection -or $KeepStockFieldContinuation -or $CostWindowHandoff)) {
    throw 'Штатное оконное продолжение проверяется с корректором ядра.'
}
if ($OutgoingWindowRecovery -and (!$CoreWindowContinuation -or !$KeepStockPostTargetOrder)) {
    throw 'Резерв исходящей касательной проверяется на штатном оконном продолжении.'
}
if ($ReleaseOutgoingWindow -and !$OutgoingWindowRecovery) {
    throw 'Возврат к штатной фазе проверяется после принятия исходящей касательной.'
}
if ($UseAdjacentInitialWindow -and !$CoreWindowContinuation) { throw 'Соседняя начальная ширина проверяется в штатном окне.' }
if ($NarrowAdjacentWindow -and !$UseAdjacentInitialWindow) { throw 'Узкий интервал проверяется внутри соседнего окна.' }
if ($ExactAdjacentPhase -and !$NarrowAdjacentWindow) { throw 'Точная фаза проверяется на том же старте, что узкое окно.' }
if ($OrthogonalPhaseTrust -and !$ExactAdjacentPhase) { throw 'Ортогональные координаты проверяются на точной фазе.' }
if ($ReplayInitialWindow -and !$CoreWindowContinuation) { throw 'Записанный префикс восстанавливается штатным регулятором окна.' }
if ($ExtendFixedPhaseBudget -and !$OrthogonalPhaseTrust) {
    throw 'Бюджет точной фазы сравнивается в ортогональных координатах.'
}
if ($ShortFirstFixedPhaseStage -and !$ExtendFixedPhaseBudget) { throw 'Доли первой стадии сравниваются при одинаковом бюджете точной фазы.' }
if ($LimitFixedPhaseGrowth -and !$ShortFirstFixedPhaseStage) { throw 'Рост доли сравнивается при одном и том же коротком старте.' }
if ($TraceWindowTrials -and !$CoreWindowContinuation -and !$ColdYieldEntrance) {
    throw 'Запись проб относится к штатному оконному продолжению.'
}
if ($PreferShortWindowAfterContraction -and !$TraceWindowTrials) { throw 'Выбор короткой пробы проверяется с записью всех попыток.' }
if ($ProbeHalfInitialWindow -and (!$CoreWindowContinuation -or !$TraceWindowTrials -or $UseAdjacentInitialWindow)) {
    throw 'Первую половинную ширину проверяем в штатном окне с записью проб.'
}
if ($PreferOrdinaryAfterOrdinaryWindow -and (!$CoreWindowContinuation -or !$TraceWindowTrials)) {
    throw 'Перестановку корректоров проверяем в штатном окне с записью проб.'
}
if ($PreferOrdinaryOnFirstCut -and !$PreferOrdinaryAfterOrdinaryWindow) {
    throw 'Первая ширина проверяется с перестановкой обычной поправки после принятого обычного шага.'
}
if ($UseBestFixedStageForecast -and (!$LimitFixedPhaseGrowth -or !$TraceWindowTrials)) {
    throw 'Прогноз точной фазы сравнивается при том же регуляторе и записи проб.'
}
if ($ResumeAcceptedWindow -and (!$ReplayInitialWindow -or !$PreferShortWindowAfterContraction)) {
    throw 'Восстановление окна требует принятого префикса и того же порядка фазовых проб.'
}
if ($SurveyWindowWidths -and !$ResumeAcceptedWindow) { throw 'Порядок обзора ширин проверяется от восстановленной оконной истории.' }
if ($DeferWideWindowOnSpike -and (!$ResumeAcceptedWindow -or $SurveyWindowWidths)) {
    throw 'Раннее сужение сравнивается отдельно от обзора ширин на восстановленной истории.'
}
if ($ContractOnInitialResidual -and (!$ColdYieldEntrance -or !$TraceWindowTrials)) {
    throw 'Сужение по исходному остатку проверяется в холодном расчёте с журналом проб.'
}
if ($ProbeWindowMaterialCoordinate -and (!$ResumeAcceptedWindow -or !$KeepStockPostTargetOrder)) {
    throw 'Сравнение материальных координат требует восстановленного окна и рабочих исходников.'
}
if (($RefineMaterialArcPhase -or $FinishMaterialArcWithWindow) -and !$ProbeWindowMaterialCoordinate) {
    throw 'Дополнительная проба проверяется на общей опорной истории.'
}
if ($RefineMaterialArcPhase -and $FinishMaterialArcWithWindow) {
    throw 'Материальная и фазовая поправки сравниваются в отдельных запусках.'
}
if ($ContinueWindowWithMaterialForecast -and (!$ResumeAcceptedWindow -or !$KeepStockPostTargetOrder -or $ProbeWindowMaterialCoordinate)) {
    throw 'Продолжение с материальным прогнозом проверяется от восстановленной истории с рабочими исходниками.'
}
if ($AnalyticalMaterialArcGradient -and (!$ContinueWindowWithMaterialForecast -and !$BenchmarkMaterialArcGradient)) {
    throw 'Аналитическая производная проверяется при материальном прогнозе.'
}
if ($BenchmarkMaterialArcGradient -and (!$AnalyticalMaterialArcGradient -or !$ProbeWindowMaterialCoordinate)) {
    throw 'Сравнение производных выполняется в локальном опыте на общей истории.'
}
if ($TraceWindowAdmission -and !$TraceWindowTrials) { throw 'Подготовка прогноза проверяется вместе с журналом проб.' }
if ($KeepStockPostTargetOrder -and !$CoreWindowContinuation) {
    throw 'Штатный начальный шаг проверяется с рабочим выбором окна.'
}
if ($KeepStockPostTargetOrder -and $ReuseStockResidual) {
    throw 'В чистых модулях решателя используется кэш из исходников ядра.'
}
if ($NormalizeCorePostTargetStart -and !$KeepStockPostTargetOrder) {
    throw 'В отдельном опыте нормированный старт проверяется с остальными штатными модулями.'
}
if ($PSBoundParameters.ContainsKey('RejectWindowCandidateAfter') -and !$ReturnToStockOnWindowFailure) {
    throw 'Принудительный отказ проверяет возврат к штатным пробам.'
}
if ($CostWindowHandoff -and !$ColdWindowHandoff) { throw 'Учёт стоимости шага применяется при холодном переключении.' }
if ($KeepStockFieldContinuation -and (!$ColdWindowHandoff -or $CostWindowHandoff)) {
    throw 'Штатное продолжение проверяется в холодном расчёте без переключения по стоимости.'
}
if ($WindowSlopeByFieldDistance -and (!$ColdWindowHandoff -or $KeepStockFieldContinuation)) {
    throw 'Сравнение наклонов применяется именно при холодном переключении.'
}
if ($ProfileStockField -and !$ColdWindowHandoff) { throw 'Профиль штатных шагов применяется при холодном расчёте.' }
if ($ProfilePhaseRecovery -and (!$CoreWindowContinuation -or !$ProfileStockField)) {
    throw 'Профиль восстановления требует штатного продолжения и замера шагов.'
}
if ($PreferTrustBeforeAlternative -and !$ProfilePhaseRecovery) {
    throw 'Перестановку силовых резервов проверяем вместе с профилем.'
}
if ($MaterialBandEntryFraction -ne 0.5 -and (!$UseCurrentColdPhaseCore -or !$CoreWindowContinuation)) {
    throw 'Вход в полосу деформации проверяется с текущим фазовым продолжением.'
}
if ($PreferRecentStockWidth -and !$ProfileStockField) { throw 'Сравнение ширины требует профиля штатных шагов.' }
if (($TraceTensilePhase -or $PreferHalfTensilePhase) -and !$ProfileStockField) {
    throw 'Сравнение растягивающих фаз требует профиля штатных шагов.'
}
if ($KeepTensileTrustTrial -and !$PreferHalfTensilePhase) { throw 'Доверительная проба входит в сравнение растягивающих фаз.' }
if ($RecentWidthRequiresRejection -and !$PreferRecentStockWidth) { throw 'Условие отказа применяется к выбору стартовой ширины.' }
if ($RecentWidthRejectionLookback -gt 1 -and !$RecentWidthRequiresRejection) { throw 'Окно отказов требует проверки отклонённой пробы.' }
if ($ConfirmSpeculativeStockDrop -and !$PreferRecentStockWidth) { throw 'Проверка спада относится к перестановке ширин.' }
if ($RetainVerifiedStockDrop -and !$ConfirmSpeculativeStockDrop) { throw 'Сохранение поля применяется только при проверке спада.' }
if ($RespectMaterialProbeOrder -and (!$PreferRecentStockWidth -or !$CoreWindowContinuation -or
        $PreferCloserMaterialOnContraction -or $AdvanceNearbyMaterialOnSlowdown)) {
    throw 'Приоритет материальных проб проверяется с текущим классом продолжения.'
}
if (($PreferCloserMaterialOnContraction -or $AdvanceNearbyMaterialOnSlowdown) -and
        (!$CoreWindowContinuation -or !$KeepStockPostTargetOrder -or !$ProfileStockField)) {
    throw 'Перестановка материальных целей требует штатного продолжения и профиля поправок.'
}
if (($AdvanceNearbyMaterialAtFirstDecline -or $RequireMeasuredMaterialStepScale) -and !$AdvanceNearbyMaterialOnSlowdown) {
    throw 'Дополнительные признаки требуют ранней смены координаты после замедления.'
}
if ($CurrentNearbyMaterialOrder -and (!$UseCurrentColdPhaseCore -or !$AdvanceNearbyMaterialOnSlowdown)) {
    throw 'Сравнение с текущей очередностью требует штатной ветви и ранней материальной пробы.'
}
if (($DeferNearbyRectangularReserve -or $DeferRepeatedNearbyRectangularReserve) -and (!$UseCurrentColdPhaseCore -or !$CoreWindowContinuation -or !$ProfileStockField)) {
    throw 'Отложенная прямоугольная поправка проверяется на штатной ветви с профилем.'
}
if ($EarlyShortSecantAfterTangentFail -and (!$UseCurrentColdPhaseCore -or !$CoreWindowContinuation -or !$ProfileStockField)) {
    throw 'Ранняя секущая проба проверяется на штатной ветви с профилем.'
}
if ($RequireResolvedSecantWidth -and !$EarlyShortSecantAfterTangentFail) {
    throw 'Граница масштаба применяется к ранней секущей пробе.'
}
if ($ClampRecentWidthToPhaseRange -and (!$UseCurrentColdPhaseCore -or !$CoreWindowContinuation -or !$ProfileStockField)) {
    throw 'Граница предпочтительной ширины проверяется на штатной ветви с профилем.'
}
if ($PreferMidpointAfterShortPhase -and (!$UseCurrentColdPhaseCore -or !$CoreWindowContinuation -or !$ProfileStockField)) {
    throw 'Перестановку оставшихся ширин проверяем на штатной ветви с профилем.'
}
if ($ReuseStockResidual -and !$ProfileStockField) { throw 'Проверка кэша силовой невязки требует профиля штатных шагов.' }
if ($ReserveLinearization -and !$KeepStockPostTargetOrder) { throw 'Сравнение касательной резерва требует штатных модулей решателя.' }
if ($ProfileTangentReuse -and !$ProfileStockField) { throw 'Профиль повторов касательной требует профиля штатных шагов.' }
if ($ProfileSpatialAssembly -and !$ProfileStockField) { throw 'Профиль сборки требует записи счётчиков штатных шагов.' }
if ($ReuseUniformConcreteAssembly -and (!$UseCurrentSolverSources -or !$ProfileSpatialAssembly)) {
    throw 'Сверка кэша постоянной касательной бетона требует действующей сборки и раздельных замеров.'
}
if ($WarmStartWindowDefect -and (!$CoreWindowCorrection -or !$KeepStockPostTargetOrder)) {
    throw 'Проверка опоры многостадийной поправки требует штатного оконного корректора.'
}
if ($JoinWindowDefectStagesAfterTurn -and (!$WarmStartWindowDefect -or !$CoreWindowContinuation)) {
    throw 'Объединение стадий требует штатного регулятора окна и сохранения улучшенного прогноза.'
}
if ($ForceCacheCapacity -ne 48 -and (!$ProfileStockField -or !$KeepStockPostTargetOrder)) {
    throw 'Замер памяти кэша силовых уравнений требует штатного профиля.'
}
if ($TrustChordStep -and (!$KeepStockPostTargetOrder -or !$ProfileSpatialAssembly -or $ReserveLinearization)) {
    throw 'Проверка хордовой поправки требует штатного решателя и профиля сборки.'
}
if ($MinimaxProjectedReactions -and !$KeepStockPostTargetOrder) { throw 'Проверка реакций требует штатных проектированных уравнений.' }
if ($WindowMinimaxReactions -and (!$MinimaxProjectedReactions -or !$CoreWindowCorrection)) {
    throw 'Оконная проверка реакций требует штатного корректора и восстановления реакций по максимуму невязки.'
}
if ($JointWindowReactionStep -and !$WindowMinimaxReactions) {
    throw 'Совместная оконная поправка требует оконной проверки восстановленных реакций.'
}
if ($AcceptAffineWindowSeed -and !$JointWindowReactionStep) {
    throw 'Проверка прогноза в аффинных координатах требует совместной оконной поправки.'
}
if ($ClosestFeasibleWindowSeed -and !$AcceptAffineWindowSeed) {
    throw 'Короткая поправка до полосы равновесия требует предварительной проверки аффинных координат.'
}
if ($KinematicCompressionWindow -and !$KeepStockPostTargetOrder) {
    throw 'Сравнение кинематической фазы сжатия требует штатного оконного продолжения.'
}
if ($IndependentKinematicCone -and !$KinematicCompressionWindow) {
    throw 'Независимый конус требует кинематической фазы сжатия.'
}
if ($KinematicPhysicalStepScale -and !$IndependentKinematicCone) {
    throw 'Отдельный масштаб поля проверяется на независимом геометрическом конусе.'
}
if ($KinematicRecentPhysicalWidth -and !$KinematicPhysicalStepScale) {
    throw 'Физическая ширина кинематической пробы требует независимого конуса и масштаба физического шага.'
}
if ($RetryOrdinaryAfterWindowTurn -and (!$CoreWindowContinuation -or !$KeepStockPostTargetOrder)) {
    throw 'Проверка обычного шага после поворота требует штатного оконного продолжения.'
}
if ($OrdinaryWindowWaitForRegrowth -and !$RetryOrdinaryAfterWindowTurn) {
    throw 'Ожидание восстановления роста относится к пробе обычного шага после поворота.'
}
if ($CoupleProjectedReactions -and (!$MinimaxProjectedReactions -or $ReserveLinearization)) {
    throw 'Совместная поправка реакций требует проверки реакций без отдельного резерва линеаризации.'
}
if ($FactorizationProfile -and (!$UseCurrentSolverSources -or !$ProfileStockField)) {
    throw 'Профиль QR требует текущего решателя и записи счётчиков штатных шагов.'
}
if ($PostPeakArcGrowth -and (!$ColdWindowHandoff -or !$usesPhaseSpan)) {
    throw 'Рост шага после пика проверяется в холодном продолжении с фазовым диапазоном.'
}
$root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../../..')).Path
$Source = (Resolve-Path -LiteralPath $Source).Path
$DiagnosticSources = (Resolve-Path -LiteralPath $DiagnosticSources).Path
$Plan = (Resolve-Path -LiteralPath $Plan).Path
if (Test-Path -LiteralPath $Output) { throw 'Для опыта нужен новый каталог.' }
$Output = [IO.Directory]::CreateDirectory($Output).FullName
$packetDirectory = [IO.Directory]::CreateDirectory((Join-Path $Output 'docs/regression')).FullName
$case = [IO.Directory]::CreateDirectory((Join-Path $Output ('Cases/' + $CaseName))).FullName
$packetNames = @('CondensedPrefix.bin')
if ($ColdYieldEntrance) { $packetNames = @() }
elseif ($ColdWindowHandoff) {
    if (!$ReplayInitialWindow) { $packetNames = @() }
    if ($ResumeAcceptedWindow) { $packetNames += 'WindowCheckpoint.bin' }
}
elseif ($TerminalWitness) { $packetNames += 'MaterialEndWitness.bin' }
elseif ($ProbeSeeds) { $packetNames += 'WindowSeedWitnesses.bin' }
elseif ($ProbeYieldTurn) { $packetNames += 'YieldTurnDirection.bin' }
elseif (!$FollowPhase) { $packetNames += 'HollowCompressionProbe.bin' }
foreach ($file in $packetNames) {
    Copy-Item -LiteralPath (Join-Path $Plan $file) -Destination (Join-Path $packetDirectory $file)
}
$copy = Join-Path $case 'Route.xlsm'
Copy-Item -LiteralPath $Source -Destination $copy
$hash = (Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash
if ($ReplayWorksheetFieldsPath) {
    Copy-Item -LiteralPath (Resolve-Path -LiteralPath $ReplayWorksheetFieldsPath).Path `
        -Destination (Join-Path $case 'TestReplayInput.bin')
}
if ($ConditionedEnvelopeSeedAuditPath) {
    Copy-Item -LiteralPath (Resolve-Path -LiteralPath $ConditionedEnvelopeSeedAuditPath).Path `
        -Destination (Join-Path $case 'TestEnvelopeSeedAuditInput.bin')
}

function Read-Code([string]$Path, [string]$Revision) {
    if ($Revision) {
        $relative = [IO.Path]::GetRelativePath($root, $Path).Replace('\', '/')
        $lines = @(git -C $root show "${Revision}:$relative")
        if ($LASTEXITCODE -ne 0 -or !$lines.Count) { throw "Недоступен исходник $relative в ревизии $Revision." }
        $code = $lines -join "`n"
    } else {
        $code = (Get-Content -LiteralPath $Path -Raw -Encoding UTF8).Replace("`r`n", "`n")
    }
    $start = $code.IndexOf('Option Explicit', [StringComparison]::Ordinal)
    if ($start -lt 0) { throw "Нет тела модуля $Path." }
    return $code.Substring($start)
}

function Read-VbaProcedure([string]$Code, [string]$Name) {
    $pattern = '(?ms)^(?:Friend|Private) (?:Sub|Function) ' + $Name + '\(.*?^End (?:Sub|Function)(?=\n|\z)'
    $matches = [regex]::Matches($Code, $pattern)
    if ($matches.Count -ne 1) { throw "Недоступен метод $Name." }
    return $matches[0].Value
}

function Test-CompletedCalculation([string]$caseDirectory) {
    if (!(Test-Path -LiteralPath (Join-Path $caseDirectory 'TestAcceptedBranch.bin'))) { return $false }
    $reportPath = Join-Path $caseDirectory 'RC_Section_NDM_execution_report.txt'
    if (!(Test-Path -LiteralPath $reportPath)) { return $false }
    return (Get-Content -LiteralPath $reportPath -Raw).Contains('Пакетный расчет завершен.')
}

function Test-CompletedRpcResult($errorRecord, [string]$caseDirectory) {
    return ($errorRecord.Exception.ToString() -match '0x80010100' -and (Test-CompletedCalculation $caseDirectory))
}

function Read-NativeStrengthSnapshot([string]$Path) {
    $stream = [IO.File]::OpenRead($Path)
    $reader = [IO.BinaryReader]::new($stream)
    try {
        $columns = $reader.ReadInt32()
        if ($columns -ne 55) { throw 'Файл сводки Results имеет неверную ширину.' }
        $values = [object[]]::new($columns)
        for ($index = 0; $index -lt $columns; $index++) {
            switch ($reader.ReadByte()) {
                0 { $values[$index] = $null }
                1 { $values[$index] = $reader.ReadDouble() }
                2 {
                    $length = $reader.ReadInt32()
                    if ($length -lt 0 -or $length -gt 32767) { throw 'Недопустимая длина строки Results.' }
                    $bytes = $reader.ReadBytes(2 * $length)
                    if ($bytes.Length -ne 2 * $length) { throw 'Строка сводки Results оборвана.' }
                    $values[$index] = [Text.Encoding]::Unicode.GetString($bytes)
                }
                3 { $values[$index] = ($reader.ReadInt16() -ne 0) }
                default { throw 'Файл сводки Results содержит неизвестный тип значения.' }
            }
        }
        if ($stream.Position -ne $stream.Length) { throw 'В файле сводки Results обнаружены лишние данные.' }
        return ,$values
    } finally { $reader.Dispose() }
}

$codes = [ordered]@{}
$numericalComponentTypes = @{}
if ($UseCurrentSolverSources) {
    $directories = (Join-Path $root 'src/Solver'), (Join-Path $root 'src/Materials')
    foreach ($file in Get-ChildItem -LiteralPath $directories -File | Where-Object Extension -in '.cls','.bas') {
        $codes[$file.BaseName] = Read-Code $file.FullName
        $numericalComponentTypes[$file.BaseName] = if ($file.Extension -eq '.cls') { 2 } else { 1 }
    }
}
if ($ForcePointQuarterTurn) {
    $name = 'CCoupledContourQuadrature'
    $codes[$name] = & (Join-Path $PSScriptRoot 'Add-ForcePointQuarterTurn.ps1') -Source $codes[$name]
}
if ($RecomputeArcBasis) {
    $codes['CCoupledMinimaxStep'] = Read-Code (Join-Path $root 'src/Solver/CCoupledMinimaxStep.cls')
    $numericalComponentTypes['CCoupledMinimaxStep'] = 2
}
foreach ($name in 'CCoupledConcreteBackbone', 'CCoupledASDFlow', 'CCoupledConcreteResponse', 'CCoupledReinforcedResponse') {
    $codes[$name] = Read-Code (Join-Path $root "src/Materials/$name.cls")
}
foreach ($name in 'CCoupledFieldContinuation', 'CCoupledNewtonSolver', 'CTestMaterialPhaseEquations') {
    $codes[$name] = Read-Code (Join-Path $DiagnosticSources "$name.cls")
}
if ($UseCurrentSolverSources) {
    # Диагностический ньютоновский модуль обращается к тестовому интерфейсу проекции.
    $codes['CCoupledProjectedEquations'] = Read-Code (Join-Path $DiagnosticSources 'CCoupledProjectedEquations.cls')
}
$materialOrderRevision = if (!$CurrentNearbyMaterialOrder -and
    ($PreferCloserMaterialOnContraction -or $AdvanceNearbyMaterialOnSlowdown)) { '120bfc6' } else { $null }
$widthOrderRevision = if ($PreferRecentStockWidth -and !$materialOrderRevision) { 'a0e29fd' } else { $null }
$tensileTrialRevision = if ($PreferHalfTensilePhase) { '9e98932' } else { $null }
if ($UseCurrentColdPhaseCore) {
    # Исторические варианты переставляют пробы в исходнике до включения правила в ядро.
    $continuationRevision = if ($materialOrderRevision) { $materialOrderRevision }
        elseif ($widthOrderRevision) { $widthOrderRevision } else { $tensileTrialRevision }
    $currentContinuation = Read-Code (Join-Path $root 'src/Solver/CCoupledFieldContinuation.cls') $continuationRevision
    $merged = & (Join-Path $PSScriptRoot 'Use-CurrentColdPhaseCore.ps1') `
        -Continuation $codes['CCoupledFieldContinuation'] -Newton $codes['CCoupledNewtonSolver'] `
        -CurrentContinuation $currentContinuation `
        -CurrentNewton (Read-Code (Join-Path $root 'src/Solver/CCoupledNewtonSolver.cls'))
    $codes['CCoupledFieldContinuation'] = $merged.Continuation
    $codes['CCoupledNewtonSolver'] = $merged.Newton
    if (!$KeepStockPostTargetOrder -or $NormalizeCorePostTargetStart) {
        $codes['CCoupledSectionAnalysis'] = & (Join-Path $PSScriptRoot 'Add-NormalizedPostTargetStart.ps1') `
            -Source $codes['CCoupledSectionAnalysis']
    }
}
if ($ComparePeakPhases) {
    $peakCode = Read-Code (Join-Path $root 'src/Solver/CCoupledFieldPeakSearch.cls')
    $peakSite = "            If mBudget.IsExpired Then Exit Function`n            Exit Do"
    if (!$peakCode.Contains($peakSite)) { throw 'Недоступна проверка входящей фазы вершины.' }
    $peakProbe = @'
            If Not peakOnIncomingPhase And estimate > mPolicy.PeakTolerance(top) And Not mBudget.IsExpired Then
                Dim originalError As Double, phaseVerified As Boolean
                originalError = estimate: incomingError = 0#
                ' История, множитель и физическое поле те же. Меняется лишь фазовая плоскость оценки чувствительности.
                phaseVerified = ReadAcceptedPoint(branch, fields, peak, top, incomingError, incomingActual, useIncomingPhase:=True)
                If phaseVerified And incomingError > 0# And incomingError < estimate Then
                    estimate = incomingError: actual = incomingActual: peakOnIncomingPhase = True
                End If
                If {PEAK_SUPPORT} And estimate > mPolicy.PeakTolerance(top) And mSupportLower = 0# Then
                    FindMaterialPeakSupport branch, fields, trace, peak, top
                End If
                TestRecordPeakPhases peak, top, originalError, incomingError, estimate, Abs(CLng(phaseVerified))
            End If
'@.Replace('{PEAK_SUPPORT}', $(if ($PeakSupportProbe) { 'True' } else { 'False' }))
    $peakCode = $peakCode.Replace($peakSite, $peakProbe.Replace("`r`n", "`n") + "`n" + $peakSite)
    if ($PeakSupportProbe) {
        $supportSite = '                mSupportPoint = index: mSupportError = estimate: mSupportLower = load - estimate'
        $fieldSite = "`n        If ReadAcceptedPoint(branch, fields, index, load, estimate, actual) Then"
        $refineSite = '                If Not ReadAcceptedPoint(branch, prefix, index, load, estimate, actual) Then GoTo NextPoint'
        if (!$peakCode.Contains($supportSite) -or !$peakCode.Contains($fieldSite) -or !$peakCode.Contains($refineSite)) {
            throw 'Недоступна запись поля нижней опоры.'
        }
        $peakCode = $peakCode.Replace($fieldSite, $fieldSite + "`n" + '            Dim supportField() As Double: supportField = fields(index)').Replace(
            $refineSite, $refineSite + "`n" + '                supportField = corrected').Replace(
            $supportSite, $supportSite + "`n" + '                TestWritePeakSupportField index, load, supportField')
    }
    $codes['CCoupledFieldPeakSearch'] = $peakCode + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Регистрирует оценки для исходной и входящей фаз одного проверенного состояния.
Private Sub TestRecordPeakPhases(ByVal peak As Long, ByVal factor As Double, ByVal originalError As Double, _
        ByVal incomingError As Double, ByVal selectedError As Double, ByVal verified As Long)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestPeakPhases.csv" For Append As #channel
    Write #channel, peak, factor, originalError, incomingError, selectedError, verified
    Close #channel
    If mSupportLower > 0# Then
        channel = FreeFile
        Open ThisWorkbook.Path & "\TestPeakSupport.csv" For Append As #channel
        Write #channel, mSupportPoint, mSupportError, mSupportLower
        Close #channel
    End If
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет поле нижней опоры для независимого восстановления её равновесия.
Private Sub TestWritePeakSupportField(ByVal index As Long, ByVal factor As Double, ByRef field() As Double)
    Dim channel As Long, degree As Long, i As Long
    degree = UBound(field): channel = FreeFile
    Open ThisWorkbook.Path & "\TestPeakSupportField.bin" For Binary Access Write As #channel
    Put #channel, , index: Put #channel, , factor: Put #channel, , degree
    For i = 1 To degree: Put #channel, , field(i): Next i
    Close #channel
End Sub
'@
}
if ($CaptureRefinedDropField) {
    $site = '        TryRefineDropWitness = True'
    $peakCode = $codes['CCoupledFieldPeakSearch'].Replace("`r`n", "`n")
    if ($peakCode.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
        throw 'Изменилась точка приёмки уточнённого поля спада.'
    }
    $probe = @'
        Dim testDropChannel As Long, testDropDegree As Long
        testDropChannel = FreeFile
        Open ThisWorkbook.Path & "\TestRefinedDropField.bin" For Binary Access Write As #testDropChannel
        Put #testDropChannel, , last: Put #testDropChannel, , support
        Put #testDropChannel, , reached: Put #testDropChannel, , errorBound
        Put #testDropChannel, , load: Put #testDropChannel, , supportError
        For testDropDegree = 1 To UBound(corrected)
            Put #testDropChannel, , corrected(testDropDegree)
        Next testDropDegree
        Close #testDropChannel
'@
    $codes['CCoupledFieldPeakSearch'] = $peakCode.Replace($site, $probe.Replace("`r`n", "`n") + "`n" + $site)
}
$codes['CCoupledASDFlow'] += @'

Friend Property Get TestASDTensionFloor() As Double
    TestASDTensionFloor = mTension.StressFloor
End Property
'@
$codes['CCoupledConcreteResponse'] += @'

Friend Property Get TestASDTensionFloor() As Double
    If Not mASDFlow Is Nothing Then TestASDTensionFloor = mASDFlow.TestASDTensionFloor
End Property
'@
$codes['CCoupledReinforcedResponse'] += @'

Friend Function TestReadSteelYieldFaces(ByVal point As Long, ByRef strain() As Double, ByRef value As Double, _
        ByRef lower As Double, ByRef upper As Double, ByRef gradient() As Double) As Boolean
    If point < mFirstSteel Or point > mLastSteel Then Exit Function
    Dim calibration() As Double, stresses() As Double, i As Long
    mSteel(point).CopyCalibrationPoints calibration, stresses
    value = -mPlastic(point, mAcceptedBuffer) - mBackstress(point, mAcceptedBuffer) / mSteel(point).ElasticModulus
    For i = 1 To 6
        gradient(i) = mDirection(i, point)
        value = value + strain(i) * gradient(i)
    Next i
    lower = calibration(2): upper = calibration(4)
    TestReadSteelYieldFaces = True
End Function
'@
$arguments = 'Private Function TryRestore(ByRef coordinates() As Double, ByRef original() As Double, _' + "`n" +
    '        ByRef gradient() As Double, ByRef slope As Double) As Boolean'
$scope = '            If mOwner.TestPhaseArcScope(mSource, original, mRadius, mStrictScope) Then'
if (!$codes['CTestMaterialPhaseEquations'].Contains($arguments) -or !$codes['CTestMaterialPhaseEquations'].Contains($scope)) {
    throw 'Недоступна отдельная проверка геометрии пробного поля.'
}
$codes['CTestMaterialPhaseEquations'] = $codes['CTestMaterialPhaseEquations'].Replace($arguments, $arguments.Replace(
    'ByRef slope As Double)', 'ByRef slope As Double, Optional ByVal requireScope As Boolean = True)')).Replace(
    $scope, '            If Not requireScope Then TryRestore = True: Exit Function' + "`n" + $scope)
$slabCode = (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestPhaseSlabEquations.txt') -Raw -Encoding UTF8).Replace("`r`n", "`n")
$slabMember = 'Private mSlabWindow As CCoupledPhaseWindow'
if (!$slabCode.Contains($slabMember)) { throw 'Отсутствует подключение фазового окна.' }
$codes['CCoupledPhaseWindow'] = Read-Code (Join-Path $root 'src/Solver/CCoupledPhaseWindow.cls')
$numericalComponentTypes['CCoupledPhaseWindow'] = 2
$phaseCode = $codes['CTestMaterialPhaseEquations']
$unpack = 'Friend Function TryUnpack(ByRef coordinates() As Double, ByRef original() As Double) As Boolean'
$evaluate = "    mReady = False`n    If Not TryRestore(coordinates, original, gradient, slope) Then Exit Function"
$accept = '    If Not mAcceptance.IsConverged(mMapped) Then Exit Function'
foreach ($site in @($unpack,$evaluate,$accept,'Private mStrictScope As Boolean')) {
    if (!$phaseCode.Contains($site)) { throw 'Недоступна точка подготовки фазового диапазона.' }
}
$phaseCode = $phaseCode.Replace('Private mStrictScope As Boolean', 'Private mStrictScope As Boolean' + "`n" + $slabMember)
$phaseCode = $phaseCode.Replace($unpack, $unpack + "`n" + @'
    If Not mSlabWindow Is Nothing Then
        original = coordinates
        TryUnpack = mSlabWindow.Contains(original)
        Exit Function
    End If
'@)
$phaseCode = $phaseCode.Replace($evaluate, @'
    mReady = False
    If Not mSlabWindow Is Nothing Then
        ICoupledEquationSystem_TryEvaluate = TestReadSlabEquations(coordinates, withJacobian, residual, jacobian)
        Exit Function
    End If
    If Not TryRestore(coordinates, original, gradient, slope) Then Exit Function
'@)
$phaseCode = $phaseCode.Replace($accept, @'
    If Not mSlabWindow Is Nothing Then
        ICoupledEquationAcceptance_IsConverged = mSlabWindow.IsConverged(coordinates)
        Exit Function
    End If
    If Not mAcceptance.IsConverged(mMapped) Then Exit Function
'@)
$codes['CTestMaterialPhaseEquations'] = $phaseCode + "`n" + $slabCode.Replace($slabMember, '')
$codes['CTestMaterialPhaseEquations'] += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'ExactGroupBranchMinimax.txt') -Raw -Encoding UTF8)
if ($ArcPlanes) {
    $site = 'TestPhaseMaterialPlanes(mSource, full, directions, widths, planes, bounds, count)'
    if (!$codes['CTestMaterialPhaseEquations'].Contains($site)) { throw 'Недоступна сборка ограничений поправки.' }
    $codes['CTestMaterialPhaseEquations'] = $codes['CTestMaterialPhaseEquations'].Replace($site,
        'TestPhaseMaterialPlanes(mSource, full, directions, widths, planes, bounds, count, mRadius)')
}
$minimaxTest = Read-Code (Join-Path $root 'tests/modTestCoupledMinimax.bas')
$delayed = [regex]::Match($minimaxTest, '(?ms)^Private Function TestMinimizeDelayedRows\(.*?^End Function$')
if (!$delayed.Success) { throw 'Недоступен проверенный отбор неравенств минимакса.' }
$delayedBody = $delayed.Value.Replace('For Output As #channel', 'For Append As #channel').Replace(
    '        passes = passes + 1', "        If mOwner.WallTimeExpired Then Exit Function`n        passes = passes + 1")
$codes['CTestMaterialPhaseEquations'] += "`n" + $delayedBody
$codes['CCoupledNewtonSolver'] += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'ExactGroupMaterialPlanes.txt') -Raw -Encoding UTF8)
$nativeWindowOwner = Read-Code (Join-Path $root 'src/Solver/CCoupledNewtonSolver.cls')
foreach ($method in 'CopyPhaseWindowProjection', 'TryReadPhaseWindowMotion', 'RetainPhaseWindowPosition') {
    $codes['CCoupledNewtonSolver'] += "`n`n" + (Read-VbaProcedure $nativeWindowOwner $method)
}
$routeSetter = "Friend Sub TestUseExactGroupPhase(ByVal mode As Long)`n    mTestExactGroupPhase = mode"
if (!$codes['CCoupledNewtonSolver'].Contains($routeSetter)) { throw 'Недоступен выбор порядка фазовых поправок.' }
$route = @'
Friend Sub TestUseExactGroupPhase(ByVal mode As Long, Optional ByVal route As Long = 0, Optional ByVal pastPeak As Boolean = False)
    mTestExactGroupPhase = mode: mTestArcRoute = route: mTestArcAfterPeak = pastPeak
    If mode <> 0 Then mTestArcEvaluations = 0: mTestArcInitialNorm = -1#
'@
$codes['CCoupledNewtonSolver'] = $codes['CCoupledNewtonSolver'].Replace('Option Explicit',
    "Option Explicit`nPrivate mTestArcRoute As Long, mTestArcAfterPeak As Boolean`nPrivate mTestArcEvaluations As Long, mTestArcInitialNorm As Double").Replace($routeSetter, $route.Replace("`r`n", "`n"))
$codes['CCoupledNewtonSolver'] += @'

' ДЛЯ ТЕСТОВ. Передаёт фактическую стоимость и исходную норму последней проектированной пробы.
Friend Sub TestReadWindowArcWork(ByRef evaluations As Long, ByRef initialNorm As Double)
    evaluations = mTestArcEvaluations: initialNorm = mTestArcInitialNorm
End Sub
'@
$hook = '    If rectangular And mTestExactGroupPhase >= 7 Then'
if (!$codes['CCoupledNewtonSolver'].Contains($hook)) { throw 'Недоступна точка подключения локальной поправки.' }
$branch = @'
    If rectangular And mTestExactGroupPhase = 9 Then
        Dim branchPhase As New CTestMaterialPhaseEquations, branchInitial() As Double, branchResult() As Double
        seedName = seedName & "; ограничения ветвей при точном восстановлении фазы"
        If Not branchPhase.Prepare(Me, equations, normalized, fieldRadius, branchInitial, True) Then GoTo RestoreContext
        solved = branchPhase.TrySolveBranchMinimax(branchInitial, branchResult)
        If Not branchPhase.TryUnpack(branchResult, squareResult) Then GoTo RestoreContext
    ElseIf rectangular And mTestExactGroupPhase >= 7 Then
'@
$codes['CCoupledNewtonSolver'] = $codes['CCoupledNewtonSolver'].Replace($hook, $branch)
$finalGate = "    mReducedFieldDetails = ""независимое нелинейное решение"" & hybridDetails`n    If Not hybrid.HasBestPoint Then GoTo RestoreContext"
if (!$codes['CCoupledNewtonSolver'].Contains($finalGate)) { throw 'Недоступна проверка конечной точки локальной поправки.' }
$codes['CCoupledNewtonSolver'] = $codes['CCoupledNewtonSolver'].Replace($finalGate, $finalGate.Replace(
    'If Not hybrid.HasBestPoint Then', 'If mTestExactGroupPhase <> 9 And Not hybrid.HasBestPoint Then'))
$loop = "    For i = 7 To 8`n        TestHollowCompressionTrial i, material, phase, origin + width, width, startFactor, guess, forecast, anchor`n    Next i"
if (!$codes['CCoupledFieldContinuation'].Contains($loop)) { throw 'Недоступна парная локальная проверка.' }
$mode = if ($Combine) { 10 } else { 9 }
$codes['CCoupledFieldContinuation'] = $codes['CCoupledFieldContinuation'].Replace($loop, @'
    TestHollowCompressionTrial 7, material, phase, origin + width, width, startFactor, guess, forecast, anchor
    TestHollowCompressionTrial {MODE}, material, phase, origin + width, width, startFactor, guess, forecast, anchor
'@.Replace('{MODE}', [string]$mode))
if ($PSBoundParameters.ContainsKey('PhaseFraction')) {
    $start = @'
    TestHollowCompressionTrial 7, material, phase, origin + width, width, startFactor, guess, forecast, anchor
    TestHollowCompressionTrial {MODE}, material, phase, origin + width, width, startFactor, guess, forecast, anchor
'@.Replace('{MODE}', [string]$mode)
    $call = '    TestHollowPhaseSubdivision material, phase, origin, width, startFactor, guess, forecast, anchor, before, target, ' +
        $PhaseFraction.ToString([Globalization.CultureInfo]::InvariantCulture)
    if (!$codes['CCoupledFieldContinuation'].Contains($start)) { throw 'Недоступна замена парной пробы фазовым прогнозом.' }
    $field = $codes['CCoupledFieldContinuation'].Replace($start, $call)
    $signature = '        ByVal guess As Double, ByRef prediction() As Double, ByRef anchor() As Double)'
    $capture = @'
        ByVal guess As Double, ByRef prediction() As Double, ByRef anchor() As Double, _
        Optional ByRef recovered As Variant, Optional ByRef recoveredFactor As Double = 0#)
'@
    if (!$field.Contains($signature)) { throw 'Недоступна выдача найденного поля для фазового прогноза.' }
    $field = $field.Replace($signature, $capture)
    $site = '    If mSolver.AcceptedRevision <> revision Then InvalidInput "Проба изменила принятую историю."'
    if (!$field.Contains($site)) { throw 'Недоступна проверка принятой истории.' }
    $capture = @'
    If fit And Not IsMissing(recovered) Then
        recovered = field: recoveredFactor = factor
    End If
'@
    $codes['CCoupledFieldContinuation'] = $field.Replace($site, $capture + "`n" + $site) + "`n" +
        (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'ExactGroupPhaseSubdivision.txt') -Raw -Encoding UTF8)
}
if ($Combine -or $PSBoundParameters.ContainsKey('PhaseFraction')) {
    $site = '            seedName = seedName & "; восстановлено " & CStr(phaseMap.Restorations) & ", вне радиуса " & CStr(phaseMap.OutsideRadius)'
    if (!$codes['CCoupledNewtonSolver'].Contains($site)) { throw 'Недоступен результат штатной поправки.' }
    $tail = @'
            If mTestExactGroupPhase >= 10 And Not solved And hybrid.HasBestPoint And Not WallTimeExpired Then
                Dim branchTail() As Double
                solved = phaseMap.TrySolveBranchMinimax(phaseResult, branchTail, 14, True)
                phaseResult = branchTail
                seedName = seedName & "; доуточнение по материальным ветвям"
            End If
'@
    if ($CuttingPlanes) { $tail = $tail.Replace('14, True)', '14, True, True)') }
    $codes['CCoupledNewtonSolver'] = $codes['CCoupledNewtonSolver'].Replace($site, $tail + "`n" + $site).Replace(
        'phaseInitial, mTestExactGroupPhase = 7)', 'phaseInitial, mTestExactGroupPhase <> 8)')
}
if ($RelaxTrialCone) {
    $codes['CCoupledNewtonSolver'] = $codes['CCoupledNewtonSolver'].Replace(
        'phaseInitial, mTestExactGroupPhase <> 8)', 'phaseInitial, mTestExactGroupPhase = 7)')
}
if ($ProjectedLoad) {
    $name = 'CCoupledLoadMinimaxProjection'
    $codes[$name] = Read-Code (Join-Path $root "src/Solver/$name.cls")
    $numericalComponentTypes[$name] = 2
    $name = 'modTestCoupledWindowCore'
    $codes[$name] = Read-Code (Join-Path $root "tests/$name.bas")
    $numericalComponentTypes[$name] = 1
    $moduleName = 'CTestExactGroupProjectedLoad'
    $codes[$moduleName] = (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestExactGroupProjectedLoad.txt') -Raw -Encoding UTF8).Replace(
        '{TRACE_ARC_CORRECTIONS}', $(if ($TraceArcCorrections) { 'True' } else { 'False' })).Replace(
        '{REPAIR_ARC_SECANT}', $(if ($ArcSecantRepair) { 'True' } else { 'False' })).Replace(
        '{TRY_ARC_DIRECT_FIRST}', $(if ($ArcDirectFirst) { 'True' } else { 'False' })).Replace(
        '{GROWTH_AFTER_CHEAP_STAGE}', $(if ($GrowthAfterCheapDefectStage) { 'True' } else { 'False' })).Replace(
        '{BOUND_DEFECT_EXTRAPOLATION}', $(if ($BoundDefectExtrapolation) { 'True' } else { 'False' })).Replace(
        '{RETAIN_ARC_SEED}', $(if ($RetainArcSeed) { 'True' } else { 'False' }))
    if ($RecomputeArcBasis) {
        $probeSite = '        If Not optimizer.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, count, movement, predicted) Then'
        if (!$codes[$moduleName].Contains($probeSite)) { throw 'Недоступна изолированная линейная поправка.' }
        $reuse = if ($ReuseArcBasis) { 'True' } else { 'False' }
        $codes[$moduleName] = $codes[$moduleName].Replace($probeSite, "        optimizer.EnableWindowBasis $reuse" + "`n" + $probeSite)
    }
    if ($ReuseArcBasis) {
        $reuseSite = '        If Not optimizer.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, count, movement, predicted) Then'
        if (!$codes[$moduleName].Contains($reuseSite)) { throw 'Недоступен учёт повторного использования базиса.' }
        $codes[$moduleName] = $codes[$moduleName].Replace($reuseSite, @'
        Dim stepReady As Boolean, channel As Long
        stepReady = optimizer.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, count, movement, predicted)
        channel = FreeFile
        Open ThisWorkbook.Path & "\TestArcBasisReuse.csv" For Append As #channel
        Write #channel, count, optimizer.PivotCount, Abs(CLng(optimizer.ReusedPreviousBasis)), Abs(CLng(stepReady))
        Close #channel
        If Not stepReady Then
'@)
    }
    $begin = '            Set phaseEquations = phaseMap: Set phaseAcceptance = phaseMap'
    $end = '            If mTestExactGroupPhase >= 10 And Not solved And hybrid.HasBestPoint And Not WallTimeExpired Then'
    $sourceCode = $codes['CCoupledNewtonSolver']
    $first = $sourceCode.IndexOf($begin, [StringComparison]::Ordinal)
    if ($first -lt 0) { throw 'Недоступна фазовая система для исключения нагрузки.' }
    $last = $sourceCode.IndexOf($end, $first, [StringComparison]::Ordinal)
    if ($last -le $first) { throw 'Недоступен конец фазовой поправки.' }
    $previous = $sourceCode.Substring($first, $last - $first)
    $projected = @'
            If mTestExactGroupPhase >= 10 Then
                Dim projectedLoad As New CTestExactGroupProjectedLoad, projectedInitial() As Double, projectedResult() As Double
                Dim projectedSystem As ICoupledEquationSystem, projectedAcceptance As ICoupledEquationAcceptance
                If Not projectedLoad.Prepare(phaseMap, phaseInitial, projectedInitial) Then GoTo RestoreContext
                Set projectedSystem = projectedLoad: Set projectedAcceptance = projectedLoad
                solved = hybrid.TrySolveLeastSquaresTrust(projectedSystem, projectedInitial, GeomMax(1, remainingCalls \ 2), _
                    GeomMax(1, remainingSteps \ 2), 0.5, projectedResult, relativeDifferenceStep:=0#, _
                    initialRadius:=0.75, acceptance:=projectedAcceptance, residualCount:=projectedLoad.ResidualCount)
                If Not solved And hybrid.HasBestPoint And remainingCalls > hybrid.FunctionCalls And remainingSteps > hybrid.Steps Then
                    Set phaseMinimax = New CCoupledHybridSolver
                    solved = phaseMinimax.TrySolveMinimaxReserve(projectedSystem, projectedResult, _
                        remainingCalls - hybrid.FunctionCalls, remainingSteps - hybrid.Steps, phaseMinimaxResult, _
                        projectedAcceptance, projectedLoad.ResidualCount)
                    If phaseMinimax.HasBestPoint Then projectedResult = phaseMinimaxResult
                    mHybridSteps = mHybridSteps + phaseMinimax.Steps: mHybridMatrices = mHybridMatrices + phaseMinimax.JacobianCalls
                    mHybridEvaluations = mHybridEvaluations + phaseMinimax.FunctionCalls
                End If
                seedName = seedName & "; исключена линейная нагрузка; механических строк " & CStr(projectedLoad.ResidualCount)
                If Not hybrid.HasBestPoint Then GoTo RestoreContext
                If Not projectedLoad.TryUnpack(projectedResult, phaseResult) Then GoTo RestoreContext
            Else
'@
    if ($ArcMinimax) {
        $replaceFrom = $projected.IndexOf('                solved = hybrid.TrySolveLeastSquaresTrust', [StringComparison]::Ordinal)
        $replaceTo = $projected.IndexOf('                If Not projectedLoad.TryUnpack', [StringComparison]::Ordinal)
        if ($replaceFrom -lt 0 -or $replaceTo -le $replaceFrom) { throw 'Недоступна замена режима исключения нагрузки.' }
        $arcCall = @'
                solved = projectedLoad.TrySolveArcMinimax(projectedInitial, remainingCalls, projectedResult, geometricEvaluations, _
                    {ARC_CUTS}, supportCuts, initialArcNorm, bestArcNorm, {MATERIAL_FACES}, materialPasses)
'@
        if ($PSBoundParameters.ContainsKey('DefectFraction')) {
            $arcCall = @'
                Dim reachedDefect As Double, defectAttempts As Long, slabProjections As Long
                solved = projectedLoad.TestSolveDefectArc(projectedInitial, remainingCalls, {DEFECT_FRACTION}, projectedResult, _
                    geometricEvaluations, {ARC_CUTS}, supportCuts, initialArcNorm, bestArcNorm, reachedDefect, defectAttempts, _
                    {STAGE_SHARE}, {SLAB_RESERVE}, slabProjections, directRoute:=mTestArcRoute, _
                    adaptStageGrowth:=(Not {DEFECT_POSTPEAK_ONLY} Or mTestArcAfterPeak))
                seedName = seedName & "; снятая доля исходной невязки " & CStr(reachedDefect) & "; стадий " & CStr(defectAttempts)
                If slabProjections > 0 Then seedName = seedName & "; резервных проекций " & CStr(slabProjections)
'@.Replace('{DEFECT_FRACTION}', $DefectFraction.ToString('G17',[Globalization.CultureInfo]::InvariantCulture)).Replace(
                '{STAGE_SHARE}', $DefectStageShare.ToString('G17',[Globalization.CultureInfo]::InvariantCulture)).Replace(
                '{SLAB_RESERVE}', $(if ($SlabProjectionReserve) { 'True' } else { 'False' })).Replace(
                '{DEFECT_POSTPEAK_ONLY}', $(if ($DefectGrowthAfterPeakOnly) { 'True' } else { 'False' }))
        }
        $search = @'
                Dim geometricEvaluations As Long, supportCuts As Long, materialPasses As Long
                Dim initialArcNorm As Double, bestArcNorm As Double
                initialArcNorm = -1#: bestArcNorm = -1#
{ARC_CALL}
                mTestArcEvaluations = geometricEvaluations: mTestArcInitialNorm = initialArcNorm
                mHybridEvaluations = mHybridEvaluations + geometricEvaluations
                seedName = seedName & "; минимакс с геометрией дуги; проб " & CStr(geometricEvaluations)
                seedName = seedName & "; касательных " & CStr(supportCuts)
                If materialPasses > 0 Then seedName = seedName & "; поправок с материальными гранями " & CStr(materialPasses)
                If initialArcNorm >= 0# Then seedName = seedName & "; норма начальная " & CStr(initialArcNorm) & "; лучшая " & CStr(bestArcNorm)
                If Not solved Then
                    mReducedFieldDetails = seedName
                    GoTo RestoreContext
                End If
'@
        $search = $search.Replace('{ARC_CALL}', $arcCall)
        $search = $search.Replace('{ARC_CUTS}', $(if ($ArcCuts) { 'True' } else { 'False' }))
        $search = $search.Replace('{MATERIAL_FACES}', $(if ($ProtectMaterialFaces) { 'True' } else { 'False' }))
        $projected = $projected.Remove($replaceFrom, $replaceTo - $replaceFrom).Insert($replaceFrom, $search + "`n")
    }
    $codes['CCoupledNewtonSolver'] = $sourceCode.Remove($first, $last - $first).Insert($first,
        $projected + "`n" + $previous + "            End If`n")
    if ($ArcMinimax) {
        $codes['CCoupledNewtonSolver'] = $codes['CCoupledNewtonSolver'].Replace(
            '            If Not hybrid.HasBestPoint Then GoTo RestoreContext',
            '            If Not hybrid.HasBestPoint And Not solved Then GoTo RestoreContext').Replace(
            '    If mTestExactGroupPhase <> 9 And Not hybrid.HasBestPoint Then GoTo RestoreContext',
            '    If mTestExactGroupPhase <> 9 And Not hybrid.HasBestPoint And Not solved Then GoTo RestoreContext')
    }
}
if ($usesPhaseSpan) {
    $numeric = $codes['CCoupledNewtonSolver']
    $fixedRadius = '    If mTestExactGroupPhase >= 7 Then fieldRadius = testRadius'
    $prepare = '        If phaseMap.Prepare(Me, equations, normalized, fieldRadius, phaseInitial, mTestExactGroupPhase <> 8) Then'
    $checking = '    controlError = Abs(ControlResidual(field))'
    foreach ($site in @($fixedRadius,$prepare,$checking)) {
        if (!$numeric.Contains($site)) { throw 'Недоступна проверка открытой фазовой координаты.' }
    }
    $openPhase = @'
        Dim phaseReady As Boolean
        If mTestExactGroupPhase = 10 Then
            phaseReady = phaseMap.TestPrepareSlab(Me, equations, normalized, right, strainStep, strainStep * {SPAN}, forceTolerance, phaseInitial)
        Else
            phaseReady = phaseMap.Prepare(Me, equations, normalized, fieldRadius, phaseInitial, mTestExactGroupPhase <> 8)
        End If
        If phaseReady Then
'@.Replace('{SPAN}', $phaseSpanValue)
    $numeric = $numeric.Replace($fixedRadius, $fixedRadius + "`n" + "    If mTestExactGroupPhase = 10 Then fieldRadius = fieldRadius * $phaseSpanValue").Replace($prepare,$openPhase)
    $codes['CCoupledNewtonSolver'] = $numeric.Replace($checking,
        '    If mTestExactGroupPhase = 10 Then RetainPhaseWindowPosition field' + "`n" + $checking)
}
$nativeWindowProbe = ''
if ($CoreWindowCorrection) {
    $numeric = $codes['CCoupledNewtonSolver'].Replace("`r`n", "`n")
    foreach ($method in 'TryGuidedEquilibrium', 'TryReducedFieldCorrection', 'TryStrainMetricCorrection') {
        $numeric = $numeric.Replace((Read-VbaProcedure $numeric $method), (Read-VbaProcedure $nativeWindowOwner $method))
    }
    $codes['CCoupledNewtonSolver'] = $numeric + "`n" + @'
Friend Sub TestRecordWindowArcWork(ByVal evaluations As Long, ByVal initialNorm As Double)
    mTestArcEvaluations = evaluations: mTestArcInitialNorm = initialNorm
End Sub
'@
    $nativeWindowProbe = @'
    Dim coreCorrector As New CCoupledWindowCorrector
    coreCorrector.Configure phaseSpan, (mode <> 4), (mode <> 3), (TestPostPeakWidthLimit(factor, width) > width)
    TestSolveWindowPhase = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, _
        width, mAbsolute, mRelative, (maximumCalls + 4) \ 5, constraint:=control, refinedControl:=True, acceptedFieldRadius:=2# * width, _
        acceptedLambda:=factor, maximumFieldCalls:=maximumCalls, rectangularFieldCorrection:=True, windowCorrector:=coreCorrector)
    mSolver.TestRecordWindowArcWork coreCorrector.Evaluations, coreCorrector.InitialNorm
    Exit Function
'@
}
if ($TerminalWitness -or ($FollowPhase -and !$ProbeYieldTurn -and !$ColdYieldEntrance)) {
    $hook = @'
        TestHollowCompressionProbe
        StopUnfinished mBudget.IsExpired, "Завершён локальный опыт с опорной фазой сжатия."
'@
    if (!$codes['CCoupledFieldContinuation'].Contains($hook)) { throw 'Недоступна продолженная проверка предела.' }
    if ($TerminalWitness) {
        $followCall = '        TestVerifyMaterialWitness factor'
        $followSource = 'MaterialEndWitness.txt'
    } else {
        $culture = [Globalization.CultureInfo]::InvariantCulture
        $startWidth = ($InitialPhasePermille/1000).ToString('G17',$culture)
        $maxWidth = ($MaximumPhasePermille/1000).ToString('G17',$culture)
        $reserve = if ($ProjectedLoad) { 'True' } else { 'False' }
        $preferred = if ($PreferProjectedPhase) { 'True' } else { 'False' }
        $kind = @{'Window'=0; 'Last'=1; 'Tangent'=2; 'TangentThenWindow'=3; 'FiniteTangent'=4; 'WindowThenLast'=5}[$PhaseDirection]
        if ($ProbeSeeds) {
            $followCall = "        TestCompareWindowSeeds factor, $PhaseCalls" + "`n" +
                '        StopUnfinished mBudget.IsExpired, "Завершены локальные пробы от заданных прогнозов."'
        } elseif ($ProbeDirections) {
            $onlyDirection = if ($PSBoundParameters.ContainsKey('PhaseDirection')) { $kind } else { -1 }
            $followCall = "        TestProbePhaseDirections factor, $startWidth, $maxWidth, $onlyDirection, $PhaseCalls, $phaseSpanValue" + "`n" +
                '        StopUnfinished mBudget.IsExpired, "Завершено сравнение фазовых направлений."'
        } else {
            $followCall = "        TestFollowWindowPhase factor, $startWidth, $maxWidth, $reserve, $preferred, $kind, $PhaseCalls, False, $phaseSpanValue"
        }
        $followSource = 'TestWindowPhaseContinuation.txt'
    }
    $followCode = (Get-Content -LiteralPath (Join-Path $PSScriptRoot $followSource) -Raw -Encoding UTF8).Replace(
        '{INTERLEAVE_ARC}', $(if ($InterleaveArc) { 'True' } else { 'False' })).Replace(
        '{ADAPTIVE_ARC_ORDER}', $(if ($AdaptiveArcOrder) { 'True' } else { 'False' })).Replace(
        '{NATIVE_WINDOW_PROBE}', $nativeWindowProbe).Replace(
        '{DIAGNOSTIC_PHASE_RADIUS}', $(if ($AcceptedPhaseRadius -and $CoreWindowCorrection) { '2# * width' } else { '0#' }))
    if ($ProbeSeeds) { $followCode += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestWindowSeedComparison.txt') -Raw -Encoding UTF8) }
    $continuation = $codes['CCoupledFieldContinuation'].Replace($hook, $followCall) + "`n" + $followCode
    if ($FollowPhase) {
        # Прямой запуск оконной фазы не требует классов локального опыта с группой сжатия.
        $localProbe = '(?ms)^Private (?:Sub|Function) TestHollow(?:CompressionProbe|CompressionTrial|PhaseSubdivision|PhaseForecast)\(.*?^End (?:Sub|Function)\r?\n'
        $continuation = [regex]::Replace($continuation, $localProbe, '')
        $origin = '    FinishPathOrigin = True'
        if (!$continuation.Contains($origin)) { throw 'Нет точки записи принятого возврата к началу пути.' }
        $continuation = $continuation.Replace($origin, "    TestWriteAcceptedBranch mFields, mTrace`n$origin")
    }
    if ($ColdWindowHandoff) {
        $insertion = @'
        NotifyProgress
        If mBudget.IsExpired Then StopUnfinished True: Exit Sub
        If Not AdvanceField(factor) Then
'@
        $recorded = '    If designBranch Is Nothing Then TestLoadCondensedPrefix fields, trace'
        $entry = "    If designBranch Is Nothing Then`n$followCall`n        Exit Sub`n    End If"
        if (!$continuation.Contains($insertion) -or !$continuation.Contains($recorded) -or !$continuation.Contains($entry)) {
            throw 'Недоступна точка холодного переключения по принятой истории.'
        }
        $costHandoff = if ($CostWindowHandoff) { 'True' } else { 'False' }
        $postPeak = if ($PostPeakArcGrowth) { 'True' } else { 'False' }
        $slope = if ($WindowSlopeByFieldDistance) { 'True' } else { 'False' }
        $returnToStock = if ($ReturnToStockOnWindowFailure) { 'True' } else { 'False' }
        $rejectAfter = if ($PSBoundParameters.ContainsKey('RejectWindowCandidateAfter')) { $RejectWindowCandidateAfter } else { -1 }
        $coldCall = if ($KeepStockFieldContinuation) {
            "        ' Контроль сохраняет штатное продолжение после начальной ветви."
        } else {
            "        If TestColdWindowHandoff(factor, $maxWidth, $reserve, $preferred, $kind, $PhaseCalls, $phaseSpanValue, $costHandoff, $postPeak, $slope, $returnToStock, $rejectAfter) Then Exit Sub"
        }
        $continuation = $continuation.Replace($recorded + "`n", '').Replace($entry + "`n", '').Replace(
            $insertion, $insertion.Replace('        If Not AdvanceField(factor) Then', $coldCall + "`n" + '        If Not AdvanceField(factor) Then'))
        if ($CostWindowHandoff) {
            $stepBegin = '        Dim testStockStarted As Double: testStockStarted = mBudget.ElapsedSeconds'
            $continuation = $continuation.Replace($coldCall + "`n", $coldCall + "`n" + $stepBegin + "`n")
            $stock = @'
            StopUnfinished mBudget.IsExpired
            Exit Sub
        End If
        If Not mDesignBranch Is Nothing Then
'@
            if (!$continuation.Contains($stock)) { throw 'Недоступен учёт завершённого штатного шага.' }
            $continuation = $continuation.Replace($stock, $stock.Replace('        If Not mDesignBranch Is Nothing Then',
                '        TestRegisterStockCost mBudget.ElapsedSeconds - testStockStarted' + "`n" + '        If Not mDesignBranch Is Nothing Then'))
        }
        $continuation = [regex]::Replace($continuation,'(?ms)^Private Sub TestLoadCondensedPrefix\(.*?^End Sub\n','')
        $coldCode = (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestColdWindowHandoff.txt') -Raw -Encoding UTF8).Replace("`r`n", "`n")
        $costStorage = "Private mTestStockCosts(1 To 10) As Double`nPrivate mTestStockCount As Long"
        if (!$coldCode.Contains($costStorage)) { throw 'Недоступно окно стоимости штатной поправки.' }
        $continuation = $continuation.Replace('Option Explicit', "Option Explicit`n" + $costStorage)
        $continuation += "`n" + $coldCode.Replace($costStorage, '')
    }
    if ($CoreWindowContinuation) {
        $testWriter = Read-VbaProcedure $continuation 'TestWriteAcceptedBranch'
        $continuation = & (Join-Path $PSScriptRoot 'Add-NativeWindowTrace.ps1') `
            -Source $currentContinuation -BranchWriter $testWriter `
            -RejectAfter $(if ($PSBoundParameters.ContainsKey('RejectWindowCandidateAfter')) { $RejectWindowCandidateAfter } else { -1 }) `
            -UseAdjacentInitialWindow:$UseAdjacentInitialWindow -NarrowAdjacentWindow:$NarrowAdjacentWindow `
            -ExactAdjacentPhase:$ExactAdjacentPhase -OrthogonalPhaseTrust:$OrthogonalPhaseTrust `
            -ReplayInitialWindow:$ReplayInitialWindow -ExtendFixedPhaseBudget:$ExtendFixedPhaseBudget `
            -TraceWindowTrials:$TraceWindowTrials -PreferShortWindowAfterContraction:$PreferShortWindowAfterContraction `
            -ProbeHalfInitialWindow:$ProbeHalfInitialWindow -PreferOrdinaryAfterOrdinaryWindow:$PreferOrdinaryAfterOrdinaryWindow `
            -PreferOrdinaryOnFirstCut:$PreferOrdinaryOnFirstCut -CloseContractedWindowGap:$CloseContractedWindowGap `
            -ResumeAcceptedWindow:$ResumeAcceptedWindow
    }
    if ($ProfileStockField) {
        $continuation = & (Join-Path $PSScriptRoot 'Add-FieldCostProfile.ps1') -Source $continuation `
            -TraceTensilePhase:$TraceTensilePhase -PreferHalfTensilePhase:$PreferHalfTensilePhase `
            -KeepTensileTrustTrial:$KeepTensileTrustTrial
    }
    if ($DeferNearbyRectangularReserve -or $DeferRepeatedNearbyRectangularReserve) {
        $continuation = & (Join-Path $PSScriptRoot 'Add-DeferredNearbyReserve.ps1') -Source $continuation `
            -AfterFirstFailure:$DeferRepeatedNearbyRectangularReserve
    }
    if ($EarlyShortSecantAfterTangentFail) {
        $site = '                    ElseIf cut = MAX_STEP_CUTS \ 2 And lastLength < nominal Then'
        if ($continuation.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
            throw 'Не найдена точка перестановки секущей пробы.'
        }
        $earlySecant = @'
                    ElseIf interleave And cut = lastTangentCut And lastTangentCut < middleCut And lastLength < nominal{RESOLVED_WIDTH} Then
                        ' При замедлении и отказе широких касательных сначала пробуем штатную короткую секущую.
                        Dim testShortWidth As Double, testShortPhase() As Double, testShortTarget As Double, testShortLoad As Double
                        Dim testShortStart As Double, testShortFile As Long
                        testShortWidth = STEP_GROWTH * lastLength / (2# ^ MAX_STEP_CUTS)
                        testShortStart = mBudget.ElapsedSeconds
                        solved = TryForwardSecant(priorAccepted, anchor, factor, testShortPhase, testShortTarget, testShortWidth, testShortLoad)
                        testShortFile = FreeFile
                        Open ThisWorkbook.Path & "\TestEarlyShortSecant.tsv" For Append As #testShortFile
                        Print #testShortFile, mFields.Count & vbTab & factor & vbTab & testShortWidth & vbTab & testShortLoad & _
                            vbTab & CLng(solved) & vbTab & testShortStart & vbTab & mBudget.ElapsedSeconds
                        Close #testShortFile
                        If solved Then
                            phase = testShortPhase: desiredCoordinate = testShortTarget: found = testShortLoad: h = testShortWidth
                        End If
'@
        $widthGuard = if ($RequireResolvedSecantWidth) {
            # Раннее деление не повторяется после уже принятого движения ниже среднего фазового деления.
            ' And lastLength >= nominal / (2# ^ middleCut)'
        } else { '' }
        $earlySecant = $earlySecant.Replace('{RESOLVED_WIDTH}', $widthGuard)
        $continuation = $continuation.Replace($site, $earlySecant.Replace("`r`n", "`n") + "`n" + $site)
    }
    if ($PreferRecentStockWidth) {
        $widthOptions = @{ Source=$continuation; RequireContraction=[bool]$RecentWidthRequiresRejection;
            RejectionLookback=$RecentWidthRejectionLookback; ConfirmSpeculativeDrop=[bool]$ConfirmSpeculativeStockDrop;
            RetainVerifiedDrop=[bool]$RetainVerifiedStockDrop; RespectMaterialProbeOrder=[bool]$RespectMaterialProbeOrder }
        $continuation = & (Join-Path $PSScriptRoot 'Add-StockPhaseWidthOrder.ps1') @widthOptions
    }
    if ($PreferCloserMaterialOnContraction) {
        $site = '            cut = attempt: stage = fcsUsual: earlyAffine = False: solvedTensionPhase = False'
        $order = @'
            ' После сужения принятого шага сначала проверяем меньшую из двух ближайших целей.
            If sweep = fsNearbyMaterial And lastLength > 0# And STEP_GROWTH * lastLength <= nominal Then
                cut = middleCut + (lastAttempt - attempt)
            End If
'@
        if ($continuation.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
            throw 'Изменилась точка выбора соседней материальной цели.'
        }
        $continuation = $continuation.Replace($site, $site + "`n" + $order.Replace("`r`n", "`n"))
    }
    if ($AdvanceNearbyMaterialOnSlowdown) {
        $site = '    For sweep = fsTangent To fsRemainingMaterial'
        $order = @'
    ' Сравниваем два измеренных наклона и длину шага до перебора широких поправок.
    ' Если соседние материальные цели не приняты, выполняются все отложенные фазовые пробы.
{BOUNDARY_DECLARATION}
    If interleave And {BOUNDARY} > 1 And mFields.Count >= mVariableStart + 2 And (factor > previousLoad Or {FIRST_DECLINE}) Then
        Dim testEarlierLoad As Double, testEarlierFraction As Double, testOlder() As Double, testPrevious() As Double
        Dim testRecentLength As Double, testPriorLength As Double
        testPrevious = mFields(mFields.Count - 1): testOlder = mFields(mFields.Count - 2)
        testRecentLength = mSolver.SpatialFieldDistance(testPrevious, anchor)
        testPriorLength = mSolver.SpatialFieldDistance(testOlder, testPrevious)
        mTrace.ReadPoint mFields.Count - 2, testEarlierFraction, testEarlierLoad
        If testRecentLength > 0# And testPriorLength > 0# And testEarlierFraction = 1# And previousLoad > testEarlierLoad Then
            If {SHORT_STEP} Or _
                    ({BEFORE_SLOPE}STEP_GROWTH * Abs(factor - previousLoad) * testPriorLength <= _
                    (previousLoad - testEarlierLoad) * testRecentLength) Then
                Dim testOrderFile As Long: testOrderFile = FreeFile
                Open ThisWorkbook.Path & "\TestEarlyMaterialOrder.tsv" For Append As #testOrderFile
                Print #testOrderFile, mFields.Count & vbTab & factor & vbTab & {BOUNDARY} & vbTab & _
                    testRecentLength & vbTab & testPriorLength & vbTab & mBudget.ElapsedSeconds
                Close #testOrderFile
                {BOUNDARY} = 1
            End If
        End If
    End If
'@
        $originalCut = if ($CurrentNearbyMaterialOrder) { 'lastTangentCut' } else { 'middleCut' }
        $testCut = if ($CurrentNearbyMaterialOrder) { 'lastTangentCut' } else { 'testTangentBeforeMaterial' }
        $tangentCase = "Case fsTangent: lastAttempt = $originalCut"
        $remainingCase = "Case fsRemainingTangent: firstAttempt = $originalCut + 1"
        if ($continuation.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2 -or
                !$continuation.Contains($tangentCase) -or !$continuation.Contains($remainingCase)) {
            throw 'Изменилась точка перехода между фазовыми и материальными пробами.'
        }
        $declaration = if ($CurrentNearbyMaterialOrder) { '' } else { '    Dim testTangentBeforeMaterial As Long: testTangentBeforeMaterial = middleCut' }
        $order = $order.Replace('{BOUNDARY_DECLARATION}', $declaration).Replace('{BOUNDARY}', $testCut)
        $order = $order.Replace('{FIRST_DECLINE}', $(if ($AdvanceNearbyMaterialAtFirstDecline) { 'factor < previousLoad' } else { 'False' }))
        $short = 'STEP_GROWTH * testRecentLength <= nominal'
        $beforeSlope = ''
        if ($RequireMeasuredMaterialStepScale) {
            # При резком дроблении доверяем смене координаты только после принятого шага такого же масштаба.
            $short = 'testRecentLength <= STEP_GROWTH * nominal / (2# ^ middleCut)'
            $beforeSlope = "STEP_GROWTH * testRecentLength >= testPriorLength And _`n                    "
        }
        $order = $order.Replace('{SHORT_STEP}', $short).Replace('{BEFORE_SLOPE}', $beforeSlope)
        $continuation = $continuation.Replace($site, $order.Replace("`r`n", "`n") + "`n" + $site)
        if (!$CurrentNearbyMaterialOrder) {
            $continuation = $continuation.Replace($tangentCase, "Case fsTangent: lastAttempt = $testCut")
            $continuation = $continuation.Replace($remainingCase, "Case fsRemainingTangent: firstAttempt = $testCut + 1")
        }
    }
    if ($ProfileTangentReuse) {
        $marker = 'TestReportFieldStep initialCount, initialLambda, factor, advanceStarted, advanced'
        $continuation = $continuation.Replace($marker, "$marker`n        mSolver.TestLogTangentInput mFields.Count")
    }
    if ($ClampRecentWidthToPhaseRange) {
        $site = '            If preferredCut > 0 And preferredCut <= lastAttempt Then preferredCount = lastAttempt - preferredCut + 1'
        if ($continuation.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
            throw 'Не найдена точка ограничения предпочтительной ширины фазового шага.'
        }
        $clipWidth = @'
            If preferredCut > lastAttempt Then
                Dim testPriorField() As Double, testLastMovement As Double, testShortestWidth As Double
                testPriorField = mFields(mFields.Count - 1)
                testLastMovement = mSolver.SpatialFieldDistance(testPriorField, anchor)
                testShortestWidth = firstWidth / (2# ^ lastAttempt)
                ' После подтверждённого короткого движения начинаем с ближайшей доступной ширины этого прохода.
                If testLastMovement > 0# And testLastMovement <= GeomMin(testShortestWidth, 2# * mPreviousPhaseWidth) Then
                    preferredCut = lastAttempt
                    Dim testWidthFile As Long: testWidthFile = FreeFile
                    Open ThisWorkbook.Path & "\TestClampedPhaseWidth.tsv" For Append As #testWidthFile
                    Print #testWidthFile, mFields.Count & vbTab & factor & vbTab & testLastMovement & vbTab & testShortestWidth & _
                        vbTab & preferredCut & vbTab & mBudget.ElapsedSeconds
                    Close #testWidthFile
                End If
            End If
'@
        $continuation = $continuation.Replace($site, $clipWidth.Replace("`r`n", "`n") + "`n" + $site)
    }
    if ($PreferMidpointAfterShortPhase) {
        $site = "        For orderedAttempt = firstAttempt To lastAttempt + preferredCount`n            attempt = orderedAttempt"
        if ($continuation.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
            throw 'Не найдена точка перестановки оставшихся ширин.'
        }
        $midpoint = @'
        Dim testStartAttempt As Long, testMiddleFirst As Boolean
        testStartAttempt = firstAttempt: testMiddleFirst = False
        If sweep = fsRemainingTangent And firstAttempt < middleCut And middleCut <= lastAttempt And _
                hasRecentRejection And factor > previousLoad And mPreviousPhaseWidth > 0# Then
            Dim testPreviousPhaseField() As Double, testRecentPhaseLength As Double, testMiddleWidth As Double
            testPreviousPhaseField = mFields(mFields.Count - 1)
            testRecentPhaseLength = mSolver.SpatialFieldDistance(testPreviousPhaseField, anchor)
            testMiddleWidth = firstWidth / (2# ^ middleCut)
            If testRecentPhaseLength > 0# And testRecentPhaseLength <= 0.5 * testMiddleWidth And _
                    testRecentPhaseLength <= 2# * mPreviousPhaseWidth Then
                testMiddleFirst = True: testStartAttempt = firstAttempt - 1
                Dim testMiddleFile As Long: testMiddleFile = FreeFile
                Open ThisWorkbook.Path & "\TestMidpointAfterShortPhase.tsv" For Append As #testMiddleFile
                Print #testMiddleFile, mFields.Count & vbTab & factor & vbTab & testRecentPhaseLength & vbTab & _
                    testMiddleWidth & vbTab & mBudget.ElapsedSeconds
                Close #testMiddleFile
            End If
        End If
        For orderedAttempt = testStartAttempt To lastAttempt + preferredCount
            attempt = orderedAttempt
            If testMiddleFirst Then
                If orderedAttempt < firstAttempt Then
                    attempt = middleCut
                ElseIf orderedAttempt = middleCut Then
                    GoTo NextCut
                End If
            End If
'@
        $continuation = $continuation.Replace($site, $midpoint.Replace("`r`n", "`n"))
    }
    if ($ProfilePhaseRecovery) {
        $continuation = & (Join-Path $PSScriptRoot 'Add-PhaseRecoveryProfile.ps1') -Source $continuation
    }
    if ($MaterialBandEntryFraction -ne 0.5) {
        $complement = (1.0 - $MaterialBandEntryFraction).ToString('0.###############', [Globalization.CultureInfo]::InvariantCulture)
        $goal = 'materialGoal = GeomMin(1#, 1# - 0.5 * (1# - GeomMax(bandFloor, materialUse))) * material.LimitValue'
        $probe = 'material.SetTarget (1# - 0.5 * mPolicy.MaterialStrainRelativeTolerance) * material.LimitValue'
        foreach ($site in $goal, $probe) {
            if ([regex]::Matches($continuation, [regex]::Escape($site)).Count -ne 1) { throw 'Не найдена единственная цель входа в полосу деформации.' }
        }
        $newGoal = "If materialUse < bandFloor Then`n                materialGoal = (1# - $complement * mPolicy.MaterialStrainRelativeTolerance) * material.LimitValue`n            Else`n                $goal`n            End If"
        $continuation = $continuation.Replace($goal, $newGoal).Replace($probe, $probe.Replace('0.5', $complement))
    }
    $codes['CCoupledFieldContinuation'] = $continuation
}
if ($ReuseStockResidual) {
    $codes['CCoupledNewtonSolver'] = & (Join-Path $PSScriptRoot 'Add-ForceResidualCache.ps1') -Newton $codes['CCoupledNewtonSolver']
}
if ($ReserveLinearization) {
    $probe = & (Join-Path $PSScriptRoot 'Add-ReserveLinearizationReuse.ps1') -Hybrid $codes['CCoupledHybridSolver'] `
        -Newton $codes['CCoupledNewtonSolver'] -Verify:($ReserveLinearization -eq 'Verify')
    $codes['CCoupledHybridSolver'] = $probe.Hybrid
    $codes['CCoupledNewtonSolver'] = $probe.Newton
}
if ($FollowPhase -and !$ProbeYieldTurn -and !$ColdYieldEntrance) {
    $site = @'
        ByRef motion() As Double, ByRef plane() As Double, ByRef slope As Double) As Boolean
    Dim physical As Long, free As Long, j As Long, loadScale As Double, distance As Double
'@
    $signature = @'
        ByRef motion() As Double, ByRef plane() As Double, ByRef slope As Double, _
        Optional ByVal sampleDistance As Double = 0#) As Boolean
    Dim physical As Long, free As Long, j As Long, loadScale As Double, distance As Double
'@
    $anchor = '    incoming = current: forward = current'
    $position = 'forward(j) = current(j) + 0.00000001 * incoming(j)'
    $numeric = $codes['CCoupledNewtonSolver']
    if (!$numeric.Contains($site) -or !$numeric.Contains($anchor) -or !$numeric.Contains($position)) {
        throw 'Недоступна касательная в пробном поле.'
    }
    $codes['CCoupledNewtonSolver'] = $numeric.Replace($site, $signature).Replace($anchor,
        $anchor + "`n" + '    Dim sampleFraction As Double: sampleFraction = GeomMax(0.00000001, sampleDistance / distance)').Replace(
        $position, 'forward(j) = current(j) + sampleFraction * incoming(j)')
}
if ($AcceptedPhaseRadius -and !$CoreWindowCorrection) {
    $site = @'
                If SpatialFieldDistance(centered, field) <= width Then
                    candidateScore = 0#: candidateSquares = 0#
'@
    $replacement = @'
                Dim insidePhaseRadius As Boolean
                If balanceLinear Then
                    insidePhaseRadius = (SpatialFieldDistance(mAccepted, field) <= 2# * width)
                Else
                    insidePhaseRadius = (SpatialFieldDistance(centered, field) <= width)
                End If
                If insidePhaseRadius Then
                    candidateScore = 0#: candidateSquares = 0#
'@
    if (!$codes['CCoupledNewtonSolver'].Contains($site)) { throw 'Недоступна проверка радиуса метрической поправки.' }
    $codes['CCoupledNewtonSolver'] = $codes['CCoupledNewtonSolver'].Replace($site, $replacement)
}
if ($KeepStockPostTargetOrder -or $ProbeYieldTurn -or $ColdYieldEntrance) {
    # В штатной сборке меняется только запись принятых полей и переключений.
    foreach ($name in 'CCoupledNewtonSolver', 'CCoupledProjectedEquations') {
        $revision = if ($name -eq 'CCoupledNewtonSolver') { $tensileTrialRevision } else { $null }
        $codes[$name] = Read-Code (Join-Path $root "src/Solver/$name.cls") $revision
    }
    $codes.Remove('CTestMaterialPhaseEquations')
    $codes.Remove('CTestExactGroupProjectedLoad')
}
if ($AuditMaterialResultantBound) {
    $codes['CCoupledNewtonSolver'] = & (Join-Path $PSScriptRoot 'Add-MaterialResultantBoundAudit.ps1') `
        -Source $codes['CCoupledNewtonSolver']
}
if ($WarmStartWindowDefect) {
    $windowTurn = if ($JoinWindowDefectStagesAfterTurn) { $codes['CCoupledFieldContinuation'] } else { '' }
    $probe = & (Join-Path $PSScriptRoot 'Add-WindowDefectWarmStart.ps1') `
        -Source $codes['CCoupledWindowCorrector'] -Continuation $windowTurn
    $codes['CCoupledWindowCorrector'] = $probe.Corrector
    if ($JoinWindowDefectStagesAfterTurn) { $codes['CCoupledFieldContinuation'] = $probe.Continuation }
}
$routePlanarToASD = $singleComponent -and $singleMask -in 1,2,4
if ($routePlanarToASD) {
    $name = 'CBatchSectionCalculator'
    $body = Read-Code (Join-Path $root "src/Batch/$name.cls")
    $codes[$name] = & (Join-Path $PSScriptRoot 'Add-PlanarTestRoute.ps1') -Source $body
}
if ($ProfileTangentReuse) {
    $codes['CCoupledNewtonSolver'] = & (Join-Path $PSScriptRoot 'Add-TangentReuseProfile.ps1') -Source $codes['CCoupledNewtonSolver']
}
if ($ProfileSpatialAssembly) {
    $codes['CCoupledNewtonSolver'] = & (Join-Path $PSScriptRoot 'Add-SpatialAssemblyProfile.ps1') -Source $codes['CCoupledNewtonSolver']
}
if ($ReuseUniformConcreteAssembly) {
    $profile = & (Join-Path $PSScriptRoot 'Add-UniformConcreteAssembly.ps1') `
        -Section $codes['CCoupledElasticState'] -Newton $codes['CCoupledNewtonSolver']
    $codes['CCoupledElasticState'] = $profile.Section
    $codes['CCoupledNewtonSolver'] = $profile.Newton
}
if ($ForceCacheCapacity -ne 48) {
    $module = $codes['CCoupledNewtonSolver']
    foreach ($cache in 'mForceCache', 'mForceResidualCache') {
        $site = "Private $cache(1 To 48) As TForceTangent"
        if ([regex]::Matches($module, [regex]::Escape($site)).Count -ne 1) {
            throw "Не найдено объявление массива $cache."
        }
        $module = $module.Replace($site, $site.Replace('1 To 48', "1 To $ForceCacheCapacity"))
    }
    $codes['CCoupledNewtonSolver'] = $module
}
if ($TrustChordStep) {
    $probe = & (Join-Path $PSScriptRoot 'Add-TrustChordStep.ps1') -Hybrid $codes['CCoupledHybridSolver'] `
        -Newton $codes['CCoupledNewtonSolver']
    $codes['CCoupledHybridSolver'] = $probe.Hybrid
    $codes['CCoupledNewtonSolver'] = $probe.Newton
}
if ($MinimaxProjectedReactions) {
    $codes['CCoupledProjectedEquations'] = & (Join-Path $PSScriptRoot 'Add-MinimaxProjectedReactions.ps1') `
        -Source $codes['CCoupledProjectedEquations']
}
if ($WindowMinimaxReactions) {
    $probe = & (Join-Path $PSScriptRoot 'Add-WindowMinimaxReactions.ps1') -Window $codes['CCoupledPhaseWindow'] `
        -Equations $codes['CCoupledProjectedEquations']
    $codes['CCoupledPhaseWindow'] = $probe.Window
    $codes['CCoupledProjectedEquations'] = $probe.Equations
}
if ($CoupleProjectedReactions) {
    $probe = & (Join-Path $PSScriptRoot 'Add-CoupledProjectedReactionStep.ps1') -Hybrid $codes['CCoupledHybridSolver'] `
        -Equations $codes['CCoupledProjectedEquations']
    $codes['CCoupledHybridSolver'] = $probe.Hybrid
    $codes['CCoupledProjectedEquations'] = $probe.Equations
}
if ($ProfilePhaseRecovery) {
    $codes['CCoupledNewtonSolver'] = & (Join-Path $PSScriptRoot 'Add-PhaseRecoveryProfile.ps1') `
        -Source $codes['CCoupledNewtonSolver'] -ForceSolver -PreferTrustBeforeAlternative:$PreferTrustBeforeAlternative
}
if ($FactorizationProfile) {
    $probe = & (Join-Path $PSScriptRoot 'Add-ExactQrProfile.ps1') -Source $codes['CCoupledHybridFactorization'] `
        -Newton $codes['CCoupledNewtonSolver'] -Mode $FactorizationProfile -Minimax $codes['CCoupledMinimaxStep']
    $codes['CCoupledHybridFactorization'] = $probe.Factorization
    $codes['CCoupledNewtonSolver'] = $probe.Newton
    if ($FactorizationProfile -eq 'Minimax') { $codes['CCoupledMinimaxStep'] = $probe.Minimax }
    $codes['modTestExactQrProfile'] = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestExactQrProfile.txt') -Raw -Encoding utf8
    $numericalComponentTypes['modTestExactQrProfile'] = 1
}
if ($KeepTensileTrustTrial) {
    $codes['CCoupledNewtonSolver'] = & (Join-Path $PSScriptRoot 'Add-TensileTrustProbe.ps1') -Source $codes['CCoupledNewtonSolver']
}
if ($ProbeYieldTurn -or $ColdYieldEntrance) {
    $writer = Read-VbaProcedure $codes['CCoupledFieldContinuation'] 'TestWriteAcceptedBranch'
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-YieldTurnProbe.ps1') `
        -Source (Read-Code (Join-Path $root 'src/Solver/CCoupledFieldContinuation.cls')) -BranchWriter $writer `
        -InitialWidth ($InitialPhasePermille / 1000) -MaximumWidth ($MaximumPhasePermille / 1000) -PhaseCalls $PhaseCalls `
        -FitDirection:$FitYieldDirection -ColdStart:$ColdYieldEntrance -RefreshDirection:$RefreshColdYieldDirection `
        -TraceWindowTrials:$TraceWindowTrials
    $codes['CCoupledNewtonSolver'] += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestYieldDirectionNewton.txt') -Raw -Encoding UTF8)
}
if ($ExactAdjacentPhase -and ($ReplayInitialWindow -or $ExtendFixedPhaseBudget)) {
    $codes['CCoupledWindowCorrector'] = & (Join-Path $PSScriptRoot 'Add-FixedPhaseStageTrace.ps1') `
        -Source $codes['CCoupledWindowCorrector'] -ExtendFixedPhaseBudget:$ExtendFixedPhaseBudget `
        -ShortFirstFixedPhaseStage:$ShortFirstFixedPhaseStage -LimitFixedPhaseGrowth:$LimitFixedPhaseGrowth `
        -TraceStageForecasts:$TraceWindowTrials -UseBestFixedStageForecast:$UseBestFixedStageForecast
}
if ($SurveyWindowWidths) {
    $surveyed = & (Join-Path $PSScriptRoot 'Add-WindowWidthSurvey.ps1') `
        -Continuation $codes['CCoupledFieldContinuation'] -Corrector $codes['CCoupledWindowCorrector']
    $codes['CCoupledFieldContinuation'] = $surveyed.Continuation
    $codes['CCoupledWindowCorrector'] = $surveyed.Corrector
}
if ($DeferWideWindowOnSpike) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-WindowContractionProbe.ps1') `
        -Source $codes['CCoupledFieldContinuation']
}
if ($ContractOnInitialResidual) {
    $probe = & (Join-Path $PSScriptRoot 'Add-WindowInitialResidualProbe.ps1') `
        -Continuation $codes['CCoupledFieldContinuation'] -Corrector $codes['CCoupledWindowCorrector']
    $codes['CCoupledFieldContinuation'] = $probe.Continuation
    $codes['CCoupledWindowCorrector'] = $probe.Corrector
}
if ($ProbeWindowMaterialCoordinate) {
    $site = '    If designBranch Is Nothing Then TestRestoreWindowCheckpoint'
    $refine = if ($RefineMaterialArcPhase) { 'True' } else { 'False' }
    $finish = if ($FinishMaterialArcWithWindow) { 'True' } else { 'False' }
    $replacement = @"
    If designBranch Is Nothing Then
        TestRestoreWindowCheckpoint
        TestWindowMaterialCoordinate factor, $PhaseCalls, $refine, $finish
        StopUnfinished mBudget.IsExpired, "Завершено сравнение координат на сохранённой истории."
        Exit Sub
    End If
"@
    $name = 'CCoupledFieldContinuation'
    if ($codes[$name].Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
        throw 'Недоступна точка сравнения материальных координат.'
    }
    $codes[$name] = $codes[$name].Replace($site, $replacement.Replace("`r`n", "`n")) + "`n" +
        (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestWindowMaterialCoordinate.txt') -Raw -Encoding UTF8)
}
if ($ContinueWindowWithMaterialForecast) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-WindowMaterialContinuation.ps1') `
        -Source $codes['CCoupledFieldContinuation'] -MaterialCalls $PhaseCalls
}
if ($AnalyticalMaterialArcGradient) {
    & (Join-Path $PSScriptRoot 'Add-AnalyticalMaterialArc.ps1') -Sources $codes -Benchmark:$BenchmarkMaterialArcGradient
}
if ($TraceWindowAdmission) {
    $admission = & (Join-Path $PSScriptRoot 'Add-WindowAdmissionTrace.ps1') `
        -Continuation $codes['CCoupledFieldContinuation'] -Newton $codes['CCoupledNewtonSolver'] `
        -Corrector $codes['CCoupledWindowCorrector']
    $codes['CCoupledFieldContinuation'] = $admission.Continuation
    $codes['CCoupledNewtonSolver'] = $admission.Newton
    $codes['CCoupledWindowCorrector'] = $admission.Corrector
}
if ($CheckExpandedSecant) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Use-CheckedExpandedSecant.ps1') `
        -Source $codes['CCoupledFieldContinuation'] -UseRejectedWidth:$UseRejectedSecantWidth `
        -BeforeCorrection:$CheckSecantBeforeCorrection -AnchorTangentReserve:$CheckAnchorTangentAfterSecant `
        -ReboundSecant:$CheckReboundSecant
}
if ($DeferNearbyMaterialOnRebound) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Defer-NearbyMaterialOnRebound.ps1') `
        -Source $codes['CCoupledFieldContinuation']
}
if ($RecoverContractedSecant) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-ContractedSecantRecovery.ps1') `
        -Source $codes['CCoupledFieldContinuation']
}
if ($GrowContractedPredictor) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-ContractedPredictorGrowth.ps1') `
        -Source $codes['CCoupledFieldContinuation'] -ProbeCount $ContractedPredictorCuts
}
if ($ColdWorksheetWindowReserve) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-RecordedWindowReserve.ps1') `
        -Source $codes['CCoupledFieldContinuation'] -Span $RecordedReserveSpan -NearPeakOnly -FirstRefusal:$ColdWindowAtFirstRefusal `
        -ContractedBeforeCorrection:$WindowBeforeCorrectionAfterContraction -RetryContractedWidth:$RetryContractedWindowWidth
}
if ($OutgoingWindowRecovery) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-NativeOutgoingWindowRecovery.ps1') `
        -Source $codes['CCoupledFieldContinuation'] -PrimeRecordedAnchor:$FollowRecordedWorksheet -ReleaseAfterRecovery:$ReleaseOutgoingWindow
}
if ($ConditionedEnvelopeWindow -or $ColdConditionedEnvelopeWindow) {
    & (Join-Path $PSScriptRoot 'Add-ConditionedEnvelopeWindow.ps1') -Codes $codes `
        -AuditSeed:([bool]$ConditionedEnvelopeSeedAuditPath) -RankSeeds:$RankEnvelopeWindowSeeds `
        -ColdReserve:$ColdConditionedEnvelopeWindow -ReopenWindow:$ReopenConditionedEnvelopeWindow
}
if ($GrowStableWindow) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-StableWindowGrowthProbe.ps1') `
        -Source $codes['CCoupledFieldContinuation']
}
if ($ProbeWindowAdmissibleCorrection) {
    if (!$CoreWindowCorrection) { throw 'Проверка короткой поправки требует штатного оконного корректора.' }
    $codes['CCoupledWindowCorrector'] = & (Join-Path $PSScriptRoot 'Add-WindowAdmissibleCorrection.ps1') `
        -Source $codes['CCoupledWindowCorrector']
}
if ($JointWindowReactionStep) {
    $probe = & (Join-Path $PSScriptRoot 'Add-JointWindowReactionStep.ps1') -Corrector $codes['CCoupledWindowCorrector'] `
        -Window $codes['CCoupledPhaseWindow'] -Equations $codes['CCoupledProjectedEquations']
    $codes['CCoupledWindowCorrector'] = $probe.Corrector
    $codes['CCoupledPhaseWindow'] = $probe.Window
    $codes['CCoupledProjectedEquations'] = $probe.Equations
}
if ($AcceptAffineWindowSeed) {
    $codes['CCoupledWindowCorrector'] = & (Join-Path $PSScriptRoot 'Add-AffineWindowSeedAcceptance.ps1') `
        -Source $codes['CCoupledWindowCorrector']
}
if ($ClosestFeasibleWindowSeed) {
    $codes['CCoupledWindowCorrector'] = & (Join-Path $PSScriptRoot 'Add-ClosestFeasibleWindowSeed.ps1') `
        -Source $codes['CCoupledWindowCorrector']
}
if ($KinematicCompressionWindow) {
    $probe = & (Join-Path $PSScriptRoot 'Add-KinematicCompressionWindow.ps1') `
        -Continuation $codes['CCoupledFieldContinuation'] -Newton $codes['CCoupledNewtonSolver'] `
        -PrimeRecordedAnchor:$FollowRecordedWorksheet
    $codes['CCoupledFieldContinuation'] = $probe.Continuation
    $codes['CCoupledNewtonSolver'] = $probe.Newton
}
if ($IndependentKinematicCone) {
    $probe = & (Join-Path $PSScriptRoot 'Add-IndependentKinematicCone.ps1') `
        -Continuation $codes['CCoupledFieldContinuation'] -Newton $codes['CCoupledNewtonSolver'] `
        -Window $codes['CCoupledPhaseWindow'] -UsePhysicalStepScale:$KinematicPhysicalStepScale `
        -UseRecentPhysicalWidth:$KinematicRecentPhysicalWidth
    $codes['CCoupledFieldContinuation'] = $probe.Continuation
    $codes['CCoupledNewtonSolver'] = $probe.Newton
    $codes['CCoupledPhaseWindow'] = $probe.Window
}
if ($RetryOrdinaryAfterWindowTurn) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-OrdinaryWindowTurnReserve.ps1') `
        -Source $codes['CCoupledFieldContinuation'] -WaitForRegrowth:$OrdinaryWindowWaitForRegrowth
}
if ($CoreWindowContinuation -and $KeepStockPostTargetOrder) {
    $branchWriter = Read-VbaProcedure $codes['CCoupledFieldContinuation'] 'TestWriteAcceptedBranch'
    $codes['CCoupledSectionAnalysis'] = & (Join-Path $PSScriptRoot 'Add-RetainedCapacityTrace.ps1') `
        -Source $codes['CCoupledSectionAnalysis'] -BranchWriter $branchWriter
}
if ($RetargetWithinMaterialBand) {
    $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-MaterialBandRetarget.ps1') `
        -Source $codes['CCoupledFieldContinuation']
}
if ($ReplayWorksheetFieldsPath) {
    $site = '    Set solver = CreateNewtonSolver(response, fc, ft, models, prepareJointArc)'
    $replay = @'
    TestReplayWorksheetFields solver, path, mOperators.DegreeCount, {REPLAY_AFTER}, {COMPARE_DIRECTIONS}, models, _
        {COMPARE_ANCHOR_TANGENT}, compareOutgoingTangent:={COMPARE_OUTGOING_TANGENT}, _
        compareTranslatedSeed:={COMPARE_TRANSLATED_SEED}, compareFixedWindow:={COMPARE_FIXED_WINDOW}
    capacity.InitializeSkipped "Диагностическая проверка сохранённых полей завершена.", loadPath
    Exit Function
'@.Replace('{REPLAY_AFTER}', [string]$ReplayWorksheetStepAfter).Replace('{COMPARE_DIRECTIONS}', [string][bool]$CompareWorksheetPhaseDirections)
    $replay = $replay.Replace('{COMPARE_ANCHOR_TANGENT}', [string][bool]$CompareWorksheetAnchorTangent)
    $replay = $replay.Replace('{COMPARE_OUTGOING_TANGENT}', [string][bool]$CompareWorksheetOutgoingTangent)
    $replay = $replay.Replace('{COMPARE_TRANSLATED_SEED}', [string][bool]$CompareWorksheetTranslatedSeed)
    $replay = $replay.Replace('{COMPARE_FIXED_WINDOW}', [string][bool]$CompareWorksheetFixedWindow)
    $section = $codes['CCoupledSectionAnalysis']
    if ([regex]::Matches($section, [regex]::Escape($site)).Count -ne 1) { throw 'Недоступна подготовка решателя для повтора полей.' }
    $helper = (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestRecordedWorksheetFields.txt') -Raw -Encoding UTF8) + "`n" +
        (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestOutgoingTangentSeed.txt') -Raw -Encoding UTF8)
    if ($MeasureRecordedMaterialProof) {
        $accept = '        solver.AcceptStep'
        if ([regex]::Matches($helper, [regex]::Escape($accept)).Count -ne 1) { throw 'Не найдено принятие сохранённого поля.' }
        $measure = @'
        If stepIndex > 1 And fraction = 1# And mCapacityPolicy.IsMaterialStrainLocalized(material) Then
            TestMeasureRecordedMaterialProof solver, stepIndex, load, offset, direction, previous, field, _
                factors(stepIndex - 1), factors(stepIndex), point, station, kind
        End If
'@
        $materialHelper = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestRecordedMaterialProof.txt') -Raw -Encoding UTF8
        if ($MeasureRecordedSignedSteelBound) {
            if ($null -eq $codes['CCoupledSignedTerminalBound'] -or
                !$codes['CCoupledNewtonSolver'].Contains('Friend Function TrySignedSteelTerminalBound(')) {
                throw 'В выбранных исходниках отсутствует нативная знаковая оценка.'
            }
            $measure = $measure.Replace('If stepIndex > 1 And fraction = 1#', 'If stepIndex = count And fraction = 1#')
            $signedSite = '            If Not solver.TrialLambdaUncertainty(STRESS_TOLERANCE, 0#, uncertainty, componentwise:=True) Then uncertainty = -1#'
            if ([regex]::Matches($materialHelper, [regex]::Escape($signedSite)).Count -ne 1) {
                throw 'Не найдена точка сравнения оценок нагрузки.'
            }
            $materialHelper = $materialHelper.Replace($signedSite, $signedSite + "`n" +
                '            TestRecordedSignedSteelProof solver, material, index, factor, value') + "`n" +
                (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestRecordedSignedSteelProof.txt') -Raw -Encoding UTF8)
        }
        $helper = $helper.Replace($accept, $measure + "`n" + $accept) + "`n" + $materialHelper
    }
    if ($MeasureRecordedDropPhasesAt) {
        $accept = '        solver.AcceptStep'
        if ([regex]::Matches($helper, [regex]::Escape($accept)).Count -ne 1) { throw 'Не найдено принятие сохранённого поля.' }
        $measure = @'
        If InStr(1, ",{INDICES},", "," & CStr(stepIndex) & ",") > 0 Then
            If fraction <> 1# Then Err.Raise 5, , "Для оценки нужен путь с полностью приложенной постоянной частью."
            TestMeasureRecordedDropPhases solver, accepted, field, load, offset, direction, factors(stepIndex)
        End If
'@.Replace('{INDICES}', ($dropPhaseIndices -join ','))
        $helper = $helper.Replace($accept, $measure + "`n" + $accept) + "`n" +
            (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestRecordedDropPhases.txt') -Raw -Encoding UTF8)
    }
    if ($FollowRecordedWorksheet) {
        $site = '    branch.Initialize solver, firstPath, INITIAL_STEPS, STEP_ATTEMPTS, maxIterations, STRESS_TOLERANCE, RELATIVE_TOLERANCE, True'
        if ([regex]::Matches($section, [regex]::Escape($site)).Count -ne 1) { throw 'Недоступен вход продолжения с опоры.' }
        $replay = @'
    Dim testContinuation As New CCoupledFieldContinuation
    testContinuation.Initialize solver, path, mCapacityPolicy, mCapacityBudget, maximumLambda, STRESS_TOLERANCE, RELATIVE_TOLERANCE, _
        maxIterations, tryOrdinaryCorrection:=True, allowPhaseWindow:=Not mAutomaticIntegration
    TestReplayWorksheetFields solver, path, mOperators.DegreeCount, 0, False, models, False, testContinuation
    Dim testPeak As New CCoupledFieldPeakSearch
    testPeak.Initialize Me, spec, path, mCapacityPolicy, mCapacityBudget, maxIterations
    TestWriteRecordedContinuation testContinuation, testPeak
    TestWriteRecordedMaterialEnd testContinuation, mCapacityBudget
    capacity.InitializeSkipped "Диагностическое продолжение сохранённой истории завершено.", loadPath
    Exit Function
'@
        $helper += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestRecordedContinuationMaterialEnd.txt') -Raw -Encoding UTF8)
        if ($UseSignedSteelInRecordedContinuation) {
            $initialization = 'maxIterations, tryOrdinaryCorrection:=True, allowPhaseWindow:=Not mAutomaticIntegration'
            if ([regex]::Matches($replay, [regex]::Escape($initialization)).Count -ne 1 -or
                !$codes['CCoupledFieldContinuation'].Contains('Optional ByVal useSignedSteelTerminal As Boolean')) {
                throw 'В выбранных исходниках отсутствует знаковый режим продолжения.'
            }
            $replay = $replay.Replace($initialization, $initialization + ', useSignedSteelTerminal:=True')
        }
        if ($UseSteelResolutionFloor) {
            $replay = $replay.Replace('useSignedSteelTerminal:=True', 'useSignedSteelTerminal:=True, useSteelResolutionFloor:=True')
        }
        if ($FollowWorksheetWindowReserve) {
            $codes['CCoupledFieldContinuation'] = & (Join-Path $PSScriptRoot 'Add-RecordedWindowReserve.ps1') `
                -Source $codes['CCoupledFieldContinuation'] -Span $RecordedReserveSpan `
                -ContractedBeforeCorrection:$WindowBeforeCorrectionAfterContraction -RetryContractedWidth:$RetryContractedWindowWidth
        }
    }
    if ($ExportWorksheetMaterialReplay) {
        $closeFiles = '    Close #inputFile: Close #outputFile'
        if ([regex]::Matches($helper, [regex]::Escape($closeFiles)).Count -ne 1) { throw 'Недоступна принятая история для передачи материала.' }
        $helper = $helper.Replace($closeFiles, $closeFiles + "`n" + '    TestExportWorksheetMaterialReplay accepted, models, load, actual')
        $helper += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestWorksheetMaterialReplay.txt') -Raw -Encoding UTF8)
        $materialExport = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestASDExportMaterialReplay.txt') -Raw -Encoding UTF8
        $codes['CCoupledASDFlow'] += "`n" + $materialExport.Replace("`r`n", "`n")
    }
    $codes['CCoupledSectionAnalysis'] = $section.Replace($site, $site + "`n" + $replay.Replace("`r`n", "`n")) + "`n" + $helper.Replace("`r`n", "`n")
}
$useStrengthSnapshot = !$ReplayWorksheetFieldsPath -and ($TerminalWitness -or $FollowPhase)
if ($useStrengthSnapshot) {
    $name = 'modTestNativeStrengthSnapshot'
    $codes[$name] = Read-Code (Join-Path $PSScriptRoot 'TestNativeStrengthSnapshot.txt')
    $numericalComponentTypes[$name] = 1
}
if (!$SkipSourceExport) {
    $prepared = [IO.Directory]::CreateDirectory((Join-Path $Output 'Sources')).FullName
    foreach ($name in $codes.Keys) {
        Set-Content -LiteralPath (Join-Path $prepared "$name.txt") -Value $codes[$name] -Encoding UTF8
    }
}

if (-not ('ExactGroupBranchWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Threading;
using System.Runtime.InteropServices;
public static class ExactGroupBranchWindow {
    public delegate bool WindowVisitor(IntPtr window, IntPtr context);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr window, out uint pid);
    [DllImport("user32.dll")] private static extern bool EnumWindows(WindowVisitor visitor, IntPtr context);
    [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr window, WindowVisitor visitor, IntPtr context);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetWindowText(IntPtr window, StringBuilder text, int length);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetClassName(IntPtr window, StringBuilder text, int length);
    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr window, uint message, IntPtr wp, IntPtr lp);
    public static Timer WatchCompileDialog(uint pid) {
        return new Timer(unused => {
            EnumWindows((window, context) => {
                uint owner;
                GetWindowThreadProcessId(window, out owner);
                if (owner != pid) return true;
                var name = new StringBuilder(128);
                GetClassName(window, name, name.Capacity);
                if (name.ToString() != "#32770") return true;
                var title = new StringBuilder(128);
                GetWindowText(window, title, title.Capacity);
                if (!title.ToString().Contains("Visual Basic")) return true;
                EnumChildWindows(window, (child, more) => {
                    var message = new StringBuilder(512);
                    GetWindowText(child, message, message.Capacity);
                    if (!message.ToString().Contains("Compile error:")) return true;
                    PostMessage(window, 0x111, new IntPtr(1), IntPtr.Zero);
                    return false;
                }, IntPtr.Zero);
                return true;
            }, IntPtr.Zero);
        }, null, 250, 250);
    }
}
'@
}
$prior = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = New-Object -ComObject Excel.Application
$own = $false
$book = $null
$readbackError = $null
try {
    [uint32]$owner = 0
    [void][ExactGroupBranchWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$owner)
    if (!$owner -or $owner -in $prior -or (Get-Process -Id $owner).ProcessName -ine 'EXCEL') {
        throw 'Не подтверждён отдельный процесс Excel.'
    }
    $own = $true
    [ordered]@{ PID = $owner; StartTime = (Get-Process -Id $owner).StartTime; Workbook = $copy } |
        ConvertTo-Json | Set-Content -LiteralPath (Join-Path $case 'OwnedExcel.json') -Encoding UTF8
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($copy, 0, $true)
    if (!$book.ReadOnly) { throw 'Тестовая копия должна быть открыта в режиме чтения.' }
    $criteria = $book.Names.Item('rngCapacityCriteria').RefersToRange
    $worksheetPath = $null
    if ($ConfigureWorksheetPath) {
        # ДЛЯ ТЕСТОВ. Сохраняет геометрию и нагрузки готовой книги, заменяет только маску и критерий спада.
        $caseParts = $CaseName.Split('-')
        $peakMode = $caseParts[0] -eq 'peak'
        $mask = [int]$caseParts[1]
        $combinations = $book.Names.Item('rngLoadCombinations').RefersToRange
        $row = $combinations.Rows.Item(2)
        $loadColumns = 2,3,4,7,8,9
        $flags = @(for ($axis = 0; $axis -lt 6; $axis++) { [int](($mask -shr $axis) -band 1) })
        if ($singleComponent) {
            $expectedLoads = @(foreach ($flag in $flags) { if ($flag) { $SoleComponentLoad } else { 0.0 } })
            for ($axis = 0; $axis -lt 6; $axis++) {
                $row.Cells.Item(1,$loadColumns[$axis]).Value2 = [double]$expectedLoads[$axis]
            }
        }
        $settings = $book.Names.Item('rngSystemSettings').RefersToRange
        $settingsValues = $settings.Value2
        $offsets = @(foreach ($key in 'Load.ReferenceOffsetX','Load.ReferenceOffsetY') {
            $selectedRows = @(for ($i = 2; $i -le $settingsValues.GetLength(0); $i++) {
                if ($settingsValues.GetValue($i,1) -ceq $key) { $i }
            })
            if ($selectedRows.Count -ne 1) { throw "Ожидалась одна настройка $key." }
            $value = $settings.Cells.Item($selectedRows[0],2)
            if ($singleComponent) { $value.Value2 = 0.0 }
            $value.Value2
        })
        $loads = @(foreach ($column in $loadColumns) { $row.Cells.Item(1,$column).Value2 })
        for ($axis = 0; $axis -lt 6; $axis++) {
            $row.Cells.Item(1,10 + $axis).Value2 = [double]$flags[$axis]
        }
        $dropCell = $criteria.Cells.Item(6,2)
        if ($peakMode) { $dropCell.Value2 = 5.0 }
        else { [void]$dropCell.ClearContents() }
        $actualFlags = @(foreach ($column in 10..15) { $row.Cells.Item(1,$column).Value2 })
        if (($actualFlags -join ',') -cne ($flags -join ',') -or
            (!$peakMode -and $null -ne $dropCell.Value2) -or
            ($peakMode -and $dropCell.Value2 -ne 5.0)) {
            throw 'Настроенный путь или критерий спада не прочитан из книги.'
        }
        $worksheetPath = [ordered]@{ Mask = $mask; Flags = $actualFlags; Loads = $loads; DropPercent = $dropCell.Value2; Offset = $offsets }
        if ($singleComponent) {
            if (($loads -join ',') -cne ($expectedLoads -join ',') -or ($offsets -join ',') -cne '0,0') {
                throw 'Одиночное усилие и положение точки приложения не подтверждены чтением из книги.'
            }
            $worksheetPath['SingleComponent'] = $true
            $worksheetPath['ForcedASD'] = $routePlanarToASD
        }
    }
    $timeCell = $criteria.Cells.Item(7,2)
    if ($PSBoundParameters.ContainsKey('SearchSeconds')) { $timeCell.Value2 = [double]$SearchSeconds }
    $actualSearchSeconds = [double]$timeCell.Value2
    $actualRelativeTolerance = $null
    if ($PSBoundParameters.ContainsKey('CapacityRelativeTolerancePercent')) {
        $settings = $book.Names.Item('rngSystemSettings').RefersToRange
        $keys = $settings.Columns.Item(1).Value2
        $rows = @(for ($rowIndex = 2; $rowIndex -le $keys.GetLength(0); $rowIndex++) {
            if ($keys.GetValue($rowIndex,1) -ceq 'Capacity.CoupledRelativeTolerancePercent') { $rowIndex }
        })
        if ($rows.Count -ne 1) { throw 'Не найдена единственная настройка точности нагрузки.' }
        $toleranceCell = $settings.Cells.Item($rows[0],2)
        $toleranceCell.Value2 = $CapacityRelativeTolerancePercent
        $actualRelativeTolerance = [double]$toleranceCell.Value2
        if ($actualRelativeTolerance -ne $CapacityRelativeTolerancePercent) { throw 'Не подтверждена запись точности нагрузки.' }
    }
    $components = $book.VBProject.VBComponents
    $componentNames = @($components | Select-Object -ExpandProperty Name)
    if ($KeepStockPostTargetOrder -or $ProbeYieldTurn -or $ColdYieldEntrance) {
        foreach ($name in $componentNames) {
            if ($name -match '^(CTest|modTest)' -and !$codes.Contains($name)) {
                # Служебные классы замороженной книги могут ссылаться на старые тестовые методы решателя.
                $components.Remove($components.Item($name))
            }
        }
    }
    foreach ($name in $codes.Keys) {
        if ($name -in $componentNames) {
            $component = $components.Item($name)
        } elseif ($name -eq 'CTestMaterialPhaseEquations' -or ($ProjectedLoad -and $name -eq $moduleName)) {
            $component = $components.Add(2)
            $component.Name = $name
        } elseif ($numericalComponentTypes.ContainsKey($name)) {
            $component = $components.Add($numericalComponentTypes[$name])
            $component.Name = $name
        } else {
            throw "В исходной книге отсутствует расчётный модуль $name."
        }
        $module = $component.CodeModule
        if ($module.CountOfLines) { $module.DeleteLines(1, $module.CountOfLines) }
        $module.AddFromString($codes[$name])
    }
    $excel.VBE.ActiveVBProject = $book.VBProject
    $compile = $excel.VBE.CommandBars.FindControl(1, 578)
    if (!$compile) { throw 'Недоступна команда компиляции VBA.' }
    $watch = [ExactGroupBranchWindow]::WatchCompileDialog($owner)
    try {
        if ($compile.Enabled) { $compile.Execute() }
    } finally { $watch.Dispose() }
    if ($compile.Enabled) {
        $pane = $excel.VBE.ActiveCodePane
        [int]$first = 0; [int]$column = 0; [int]$last = 0; [int]$ending = 0
        $pane.GetSelection([ref]$first, [ref]$column, [ref]$last, [ref]$ending)
        throw "Ошибка компиляции $($pane.CodeModule.Parent.Name), строка $($first): $($pane.CodeModule.Lines($first, 1))"
    }
    $projectionCheck = $null
    if ($ProjectedLoad) {
        $projectionCheck = $excel.Run("'Route.xlsm'!modTestCoupledWindowCore.TestLoadMinimaxProjection")
        if ($projectionCheck -ne 'OK') { throw 'Не пройден контроль исключения множителя нагрузки.' }
    }
    $basisCheck = $null
    if ($ProjectedLoad -and $ReuseArcBasis) {
        $basisCheck = $excel.Run("'Route.xlsm'!modTestCoupledWindowCore.TestWindowMinimaxBasis")
        if ($basisCheck -ne 'OK') { throw 'Не пройден контроль повторного использования ограниченного базиса.' }
    }
    $formed = $excel.Run("'Route.xlsm'!modWorkbookCalculation.FormSectionForWorkbook", $book)
    try {
        $calculated = if ($useStrengthSnapshot) {
            $excel.Run("'Route.xlsm'!modTestNativeStrengthSnapshot.TestRunWithStrengthSnapshot", $book)
        } else {
            $excel.Run("'Route.xlsm'!modWorkbookCalculation.RunSectionCalculationForWorkbook", $book, $false)
        }
    } catch {
        if (!(Test-CompletedRpcResult $_ $case)) { throw }
        $readbackError = '0x80010100'
        $calculated = 'Расчёт завершил запись журнала и принятой ветви. Ответ Excel через COM недоступен.'
    }
    $passport = [ordered]@{ SourceSHA256 = $hash; OwnerPID = $owner; ReadOnly = $true; Formation = $formed; Calculation = $calculated;
        WorksheetPath = $worksheetPath
        ForcePointQuarterTurn = [bool]$ForcePointQuarterTurn
        CheckExpandedSecant = [bool]$CheckExpandedSecant; UseRejectedSecantWidth = [bool]$UseRejectedSecantWidth
        CheckSecantBeforeCorrection = [bool]$CheckSecantBeforeCorrection
        CheckAnchorTangentAfterSecant = [bool]$CheckAnchorTangentAfterSecant
        CheckReboundSecant = [bool]$CheckReboundSecant
        RecoverContractedSecant = [bool]$RecoverContractedSecant
        GrowContractedPredictor = [bool]$GrowContractedPredictor
        ContractedPredictorCuts = $ContractedPredictorCuts
        DeferNearbyMaterialOnRebound = [bool]$DeferNearbyMaterialOnRebound
        ColdWorksheetWindowReserve = [bool]$ColdWorksheetWindowReserve
        ColdWindowAtFirstRefusal = [bool]$ColdWindowAtFirstRefusal
        WindowBeforeCorrectionAfterContraction = [bool]$WindowBeforeCorrectionAfterContraction
        RetryContractedWindowWidth = [bool]$RetryContractedWindowWidth
        ColdWorksheetReserveSpan = $(if ($ColdWorksheetWindowReserve) { $RecordedReserveSpan } else { $null })
        CurrentSolverSources = [bool]$UseCurrentSolverSources
        CurrentColdPhaseCore = [bool]$UseCurrentColdPhaseCore
        LoadMinimaxProjectionCheck = $projectionCheck
        CorePhaseWindow = [bool]$usesPhaseSpan
        CoreWindowCorrection = ($CoreWindowCorrection -or $ProbeYieldTurn -or $ColdYieldEntrance)
        NativeWindowEntry = ($CoreWindowCorrection -or $ProbeYieldTurn -or $ColdYieldEntrance)
        CoreWindowContinuation = [bool]$CoreWindowContinuation
        OutgoingWindowRecovery = [bool]$OutgoingWindowRecovery
        ReleaseOutgoingWindow = [bool]$ReleaseOutgoingWindow
        KeepStockPostTargetOrder = [bool]$KeepStockPostTargetOrder
        NormalizeCorePostTargetStart = [bool]$NormalizeCorePostTargetStart
        SourceExportSkipped = [bool]$SkipSourceExport
        WindowMinimaxBasisCheck = $basisCheck
        ReturnToStockOnWindowFailure = [bool]$ReturnToStockOnWindowFailure
        RejectWindowCandidateAfter = if ($PSBoundParameters.ContainsKey('RejectWindowCandidateAfter')) { $RejectWindowCandidateAfter } else { -1 }
        PhaseFraction = $PhaseFraction; RelaxTrialCone = [bool]$RelaxTrialCone; ArcPlanes = [bool]$ArcPlanes;
        ProjectedLoad = [bool]$ProjectedLoad; TerminalWitness = [bool]$TerminalWitness;
        FollowPhase = [bool]$FollowPhase; AcceptedPhaseRadius = [bool]$AcceptedPhaseRadius;
        InitialPhasePermille = $InitialPhasePermille; MaximumPhasePermille = $MaximumPhasePermille;
        SearchSeconds = $actualSearchSeconds; ArcMinimax = [bool]$ArcMinimax; ArcCuts = [bool]$ArcCuts; PhaseCalls = $PhaseCalls;
        CapacityRelativeTolerancePercent = $actualRelativeTolerance
        PreferProjectedPhase = [bool]$PreferProjectedPhase; ProbeDirections = ($ProbeDirections -or $ProbeYieldTurn);
        PhaseDirection = $PhaseDirection; ProbeSeeds = [bool]$ProbeSeeds; ProtectMaterialFaces = [bool]$ProtectMaterialFaces;
        ProbeYieldTurn = [bool]$ProbeYieldTurn
        FitYieldDirection = ($FitYieldDirection -or $ColdYieldEntrance)
        ColdYieldEntrance = [bool]$ColdYieldEntrance
        RefreshColdYieldDirection = [bool]$RefreshColdYieldDirection
        DefectFraction = $DefectFraction; DefectStageShare = $DefectStageShare; ColdWindowHandoff = [bool]$ColdWindowHandoff;
        KeepStockFieldContinuation = [bool]$KeepStockFieldContinuation
        WindowSlopeByFieldDistance = [bool]$WindowSlopeByFieldDistance
        UseAdjacentInitialWindow = [bool]$UseAdjacentInitialWindow
        NarrowAdjacentWindow = [bool]$NarrowAdjacentWindow
        ExactAdjacentPhase = [bool]$ExactAdjacentPhase
        OrthogonalPhaseTrust = [bool]$OrthogonalPhaseTrust
        ReplayInitialWindow = [bool]$ReplayInitialWindow
        ExtendFixedPhaseBudget = [bool]$ExtendFixedPhaseBudget
        ShortFirstFixedPhaseStage = [bool]$ShortFirstFixedPhaseStage
        LimitFixedPhaseGrowth = [bool]$LimitFixedPhaseGrowth
        TraceWindowTrials = [bool]$TraceWindowTrials
        PreferShortWindowAfterContraction = [bool]$PreferShortWindowAfterContraction
        ProbeHalfInitialWindow = [bool]$ProbeHalfInitialWindow
        PreferOrdinaryAfterOrdinaryWindow = [bool]$PreferOrdinaryAfterOrdinaryWindow
        CloseContractedWindowGap = [bool]$CloseContractedWindowGap
        ProbeWindowAdmissibleCorrection = [bool]$ProbeWindowAdmissibleCorrection
        PreferOrdinaryOnFirstCut = [bool]$PreferOrdinaryOnFirstCut
        UseBestFixedStageForecast = [bool]$UseBestFixedStageForecast
        ResumeAcceptedWindow = [bool]$ResumeAcceptedWindow
        SurveyWindowWidths = [bool]$SurveyWindowWidths
        DeferWideWindowOnSpike = [bool]$DeferWideWindowOnSpike
        ContractOnInitialResidual = [bool]$ContractOnInitialResidual
        ProbeWindowMaterialCoordinate = [bool]$ProbeWindowMaterialCoordinate
        RefineMaterialArcPhase = [bool]$RefineMaterialArcPhase
        FinishMaterialArcWithWindow = [bool]$FinishMaterialArcWithWindow
        ContinueWindowWithMaterialForecast = [bool]$ContinueWindowWithMaterialForecast
        AnalyticalMaterialArcGradient = [bool]$AnalyticalMaterialArcGradient
        BenchmarkMaterialArcGradient = [bool]$BenchmarkMaterialArcGradient
        TraceWindowAdmission = [bool]$TraceWindowAdmission
        GrowStableWindow = [bool]$GrowStableWindow
        GrowthAfterCheapDefectStage = [bool]$GrowthAfterCheapDefectStage
        DefectGrowthAfterPeakOnly = [bool]$DefectGrowthAfterPeakOnly
        BoundDefectExtrapolation = [bool]$BoundDefectExtrapolation
        PhaseSpan = $(if ($ProbeYieldTurn -or $ColdYieldEntrance) { 1.5 } elseif ($usesPhaseSpan) { $PhaseSpan } else { 1.0 }); SlabProjectionReserve = [bool]$SlabProjectionReserve
        RecomputeArcBasis = [bool]$RecomputeArcBasis; ReuseArcBasis = [bool]$ReuseArcBasis
        TraceArcCorrections = [bool]$TraceArcCorrections
        ArcSecantRepair = [bool]$ArcSecantRepair; ArcDirectFirst = [bool]$ArcDirectFirst
        CostWindowHandoff = [bool]$CostWindowHandoff; PostPeakArcGrowth = [bool]$PostPeakArcGrowth
        ProfileStockField = [bool]$ProfileStockField; ReuseStockResidual = [bool]$ReuseStockResidual
        ProfilePhaseRecovery = [bool]$ProfilePhaseRecovery
        PreferTrustBeforeAlternative = [bool]$PreferTrustBeforeAlternative
        MaterialBandEntryFraction = $MaterialBandEntryFraction
        TraceTensilePhase = [bool]($TraceTensilePhase -or $PreferHalfTensilePhase)
        PreferHalfTensilePhase = [bool]$PreferHalfTensilePhase
        KeepTensileTrustTrial = [bool]$KeepTensileTrustTrial
        ReserveLinearization = $ReserveLinearization
        PreferRecentStockWidth = [bool]$PreferRecentStockWidth
        RecentWidthRequiresRejection = [bool]$RecentWidthRequiresRejection
        RecentWidthRejectionLookback = $RecentWidthRejectionLookback
        PreferCloserMaterialOnContraction = [bool]$PreferCloserMaterialOnContraction
        AdvanceNearbyMaterialOnSlowdown = [bool]$AdvanceNearbyMaterialOnSlowdown
        CurrentNearbyMaterialOrder = [bool]$CurrentNearbyMaterialOrder
        DeferNearbyRectangularReserve = [bool]$DeferNearbyRectangularReserve
        DeferRepeatedNearbyRectangularReserve = [bool]$DeferRepeatedNearbyRectangularReserve
        EarlyShortSecantAfterTangentFail = [bool]$EarlyShortSecantAfterTangentFail
        RequireResolvedSecantWidth = [bool]$RequireResolvedSecantWidth
        ClampRecentWidthToPhaseRange = [bool]$ClampRecentWidthToPhaseRange
        PreferMidpointAfterShortPhase = [bool]$PreferMidpointAfterShortPhase
        AdvanceNearbyMaterialAtFirstDecline = [bool]$AdvanceNearbyMaterialAtFirstDecline
        RequireMeasuredMaterialStepScale = [bool]$RequireMeasuredMaterialStepScale
        MaterialOrderReferenceRevision = $materialOrderRevision
        ConfirmSpeculativeStockDrop = [bool]$ConfirmSpeculativeStockDrop
        RetainVerifiedStockDrop = [bool]$RetainVerifiedStockDrop
        RespectMaterialProbeOrder = [bool]$RespectMaterialProbeOrder
        WidthOrderReferenceRevision = $widthOrderRevision
        ProfileTangentReuse = [bool]$ProfileTangentReuse
        ProfileSpatialAssembly = [bool]$ProfileSpatialAssembly
        ReuseUniformConcreteAssembly = [bool]$ReuseUniformConcreteAssembly
        WarmStartWindowDefect = [bool]$WarmStartWindowDefect
        JoinWindowDefectStagesAfterTurn = [bool]$JoinWindowDefectStagesAfterTurn
        ForceCacheCapacity = $ForceCacheCapacity
        TrustChordStep = [bool]$TrustChordStep
        MinimaxProjectedReactions = [bool]$MinimaxProjectedReactions
        CoupleProjectedReactions = [bool]$CoupleProjectedReactions
        WindowMinimaxReactions = [bool]$WindowMinimaxReactions
        JointWindowReactionStep = [bool]$JointWindowReactionStep
        AcceptAffineWindowSeed = [bool]$AcceptAffineWindowSeed
        ClosestFeasibleWindowSeed = [bool]$ClosestFeasibleWindowSeed
        ColdConditionedEnvelopeWindow = [bool]$ColdConditionedEnvelopeWindow
        ReopenConditionedEnvelopeWindow = [bool]$ReopenConditionedEnvelopeWindow
        KinematicCompressionWindow = [bool]$KinematicCompressionWindow
        IndependentKinematicCone = [bool]$IndependentKinematicCone
        KinematicPhysicalStepScale = [bool]$KinematicPhysicalStepScale
        KinematicRecentPhysicalWidth = [bool]$KinematicRecentPhysicalWidth
        RetryOrdinaryAfterWindowTurn = [bool]$RetryOrdinaryAfterWindowTurn
        OrdinaryWindowWaitForRegrowth = [bool]$OrdinaryWindowWaitForRegrowth
        RetargetWithinMaterialBand = [bool]$RetargetWithinMaterialBand
        FactorizationProfile = $FactorizationProfile
        InterleaveArc = [bool]$InterleaveArc; AdaptiveArcOrder = [bool]$AdaptiveArcOrder; ComparePeakPhases = [bool]$ComparePeakPhases
        PeakSupportProbe = [bool]$PeakSupportProbe; CaptureRefinedDropField = [bool]$CaptureRefinedDropField
        RetainArcSeed = [bool]$RetainArcSeed }
    if ($ReplayWorksheetFieldsPath) {
        $replayData = Join-Path $case 'TestRecordedWorksheetFields.tsv'
        $replayInput = Join-Path $case 'TestReplayInput.bin'
        $replayFailure = Join-Path $case 'TestRecordedWorksheetFailure.tsv'
        if (Test-Path -LiteralPath $replayFailure -PathType Leaf) {
            $failure = (Get-Content -LiteralPath $replayFailure -Raw -Encoding ASCII).Trim() -split "`t"
            throw "Повтор сохранённой истории прерван. Поле $($failure[0]), проверка $($failure[1]), код VBA $($failure[2])."
        }
        $inputReader = [IO.BinaryReader]::new([IO.File]::OpenRead($replayInput))
        try { $expectedFields = $inputReader.ReadInt32() } finally { $inputReader.Dispose() }
        if (!(Test-Path -LiteralPath $replayData -PathType Leaf) -or
            ([IO.File]::ReadAllLines($replayData)).Length -ne $expectedFields + 1) {
            throw 'Не завершена проверка сохранённых полей.'
        }
        if ($ReplayWorksheetStepAfter -gt 0) {
            $phaseData = Join-Path $case 'TestRecordedWorksheetPhases.tsv'
            $expectedTrials = if ($CompareWorksheetAnchorTangent) { 16 } elseif ($CompareWorksheetPhaseDirections) { 12 } else { 2 }
            if ($CompareWorksheetOutgoingTangent) { $expectedTrials = 10 }
            if ($CompareWorksheetTranslatedSeed -or $CompareWorksheetFixedWindow) {
                $expectedTrials = 2 * (1 + [int][bool]$CompareWorksheetTranslatedSeed + [int][bool]$CompareWorksheetFixedWindow)
            }
            if (!(Test-Path -LiteralPath $phaseData -PathType Leaf) -or
                ([IO.File]::ReadAllLines($phaseData)).Length -ne $expectedTrials + 1) { throw 'Не записаны все фазовые пробы.' }
        }
        $passport['ReplayInputSHA256'] = (Get-FileHash -LiteralPath $replayInput).Hash
        $passport['ReplayWorksheetStepAfter'] = $ReplayWorksheetStepAfter
        $passport['CompareWorksheetPhaseDirections'] = [bool]$CompareWorksheetPhaseDirections
        $passport['CompareWorksheetAnchorTangent'] = [bool]$CompareWorksheetAnchorTangent
        if ($CompareWorksheetOutgoingTangent) { $passport['CompareWorksheetOutgoingTangent'] = $true }
        if ($CompareWorksheetTranslatedSeed) { $passport['CompareWorksheetTranslatedSeed'] = $true }
        if ($CompareWorksheetFixedWindow) { $passport['CompareWorksheetFixedWindow'] = $true }
        $passport['ExportWorksheetMaterialReplay'] = [bool]$ExportWorksheetMaterialReplay
        $passport['MeasureRecordedMaterialProof'] = [bool]$MeasureRecordedMaterialProof
        $passport['MeasureRecordedSignedSteelBound'] = [bool]$MeasureRecordedSignedSteelBound
        $passport['AuditMaterialResultantBound'] = [bool]$AuditMaterialResultantBound
        if ($MeasureRecordedDropPhasesAt) {
            $dropPhases = @(Import-Csv -LiteralPath (Join-Path $case 'TestRecordedDropPhases.tsv') -Delimiter "`t")
            foreach ($index in $dropPhaseIndices) {
                $expectedPhases = if ($index -gt 9) { 6 } elseif ($index -gt 5) { 4 } else { 2 }
                if (@($dropPhases | Where-Object { [int]$_.index -eq $index }).Count -ne $expectedPhases) {
                    throw "Не записаны все оценки для поля $index."
                }
            }
            $passport['MeasureRecordedDropPhasesAt'] = $dropPhaseIndices
        }
        $passport['FollowRecordedWorksheet'] = [bool]$FollowRecordedWorksheet
        $passport['UseSignedSteelInRecordedContinuation'] = [bool]$UseSignedSteelInRecordedContinuation
        $passport['UseSteelResolutionFloor'] = [bool]$UseSteelResolutionFloor
        if ($ConditionedEnvelopeWindow) { $passport['ConditionedEnvelopeWindow'] = $true }
        if ($RankEnvelopeWindowSeeds) { $passport['RankEnvelopeWindowSeeds'] = $true }
        if ($ConditionedEnvelopeSeedAuditPath) {
            $passport['ConditionedEnvelopeSeedAuditSHA256'] = (Get-FileHash -LiteralPath (Join-Path $case 'TestEnvelopeSeedAuditInput.bin')).Hash
            if (!(Test-Path -LiteralPath (Join-Path $case 'TestEnvelopeSeedAudit.tsv') -PathType Leaf)) {
                throw 'Сравнение внешнего и нативного прогнозов не записано.'
            }
        }
        $passport['FollowWorksheetWindowReserve'] = [bool]$FollowWorksheetWindowReserve
        $passport['RecordedReserveSpan'] = $(if ($FollowWorksheetWindowReserve) { $RecordedReserveSpan } else { $null })
        if ($FollowRecordedWorksheet) {
            foreach ($name in 'TestFollowedWorksheetBranch.bin','TestFollowedWorksheetSummary.tsv','TestFollowedWorksheetMaterialEnd.tsv') {
                if (!(Test-Path -LiteralPath (Join-Path $case $name) -PathType Leaf)) {
                    throw "Не завершено сохранение продолжения $name."
                }
            }
        }
        if ($ExportWorksheetMaterialReplay) {
            foreach ($name in 'TestHollowGrid100.bin','TestHollowMaterial.bin','TestWorksheetForceScales.bin','TestHollowEquations.bin') {
                if (!(Test-Path -LiteralPath (Join-Path $case $name) -PathType Leaf)) { throw "Отсутствуют данные $name." }
            }
        }
    } elseif ($TerminalWitness -or $FollowPhase) {
        $snapshot = Join-Path $case 'TestNativeStrength.bin'
        if (Test-Path -LiteralPath $snapshot -PathType Leaf) {
            $passport['Strength'] = Read-NativeStrengthSnapshot $snapshot
            $readbackError = $null
        } elseif (!$readbackError) {
            if (!(Test-CompletedCalculation $case)) { throw 'Нет файла сводки Results и завершённого журнала расчёта.' }
            $readbackError = 'StrengthSummaryUnavailable'
        }
        if ($ReadCapacityFields -and !$readbackError) {
            try {
                $fieldAnchor = $book.Names.Item('rngNDMCoupledFields').RefersToRange.Cells.Item(1,1)
                $capacityElements = [System.Collections.Generic.List[string]]::new()
                $directElements = [System.Collections.Generic.List[string]]::new()
                if ($null -ne $fieldAnchor.Offset(1,0).Value2) {
                    $lastFieldRow = $fieldAnchor.End(-4121).Row # xlDown до конца непрерывного столбца RunID.
                    $values = $fieldAnchor.Resize($lastFieldRow - $fieldAnchor.Row + 1, 10).Value2
                    for ($fieldRow = 2; $fieldRow -le $values.GetUpperBound(0); $fieldRow++) {
                        $state = $values.GetValue($fieldRow,4)
                        $element = $values.GetValue($fieldRow,5)
                        if ($state -eq 'CapacityState') { $capacityElements.Add($element) }
                        if ($state -eq 'StrengthState') { $directElements.Add($element) }
                    }
                }
                $passport['CapacityFieldElements'] = $capacityElements.ToArray()
                $passport['StrengthFieldElements'] = $directElements.ToArray()
            } catch {
                if (!(Test-CompletedRpcResult $_ $case)) { throw }
                $readbackError = '0x80010100'
            }
        }
        $measure = if ($TerminalWitness) { 'TestMaterialWitness.csv' }
            elseif ($ProbeSeeds) { 'TestWindowSeedComparison.csv' }
            elseif (($KeepStockPostTargetOrder -or $ColdYieldEntrance) -and !(Test-Path -LiteralPath (Join-Path $case 'TestWindowPhase.csv'))) { $null }
            elseif ($ColdWindowHandoff -and !(Test-Path -LiteralPath (Join-Path $case 'TestWindowPhase.csv'))) { 'TestAdvanceTime.csv' }
            elseif ($ProbeDirections -or $ProbeYieldTurn) { 'TestPhaseDirections.csv' } else { 'TestWindowPhase.csv' }
        if ($measure) { Get-Content -LiteralPath (Join-Path $case $measure) }
    } else {
        $rows = Get-Content -LiteralPath (Join-Path $case 'TestHollowCompressionProbe.csv')
        if (@($rows).Count -ne 3 -and (!($PSBoundParameters.ContainsKey('PhaseFraction')) -or @($rows).Count -ne 2)) {
            throw 'В отчёте отсутствует одна из локальных проб.'
        }
        $rows
        $corrections = Join-Path $case 'TestGroupBranchPasses.csv'
        if (Test-Path -LiteralPath $corrections) { Get-Content -LiteralPath $corrections }
    }
    if ($readbackError) { $passport['ExcelReadbackError'] = $readbackError }
    $passport | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $case 'NativeRun.json') -Encoding UTF8
} finally {
    try {
        if ($book) {
            try { $book.Close($false) } catch { if (!(Test-CompletedRpcResult $_ $case)) { throw } }
        }
    } finally {
        try {
            if ($own) {
                try { $excel.Quit() } catch { if (!(Test-CompletedRpcResult $_ $case)) { throw } }
            }
        } finally {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
        }
    }
}
if ((Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash -ne $hash) { throw 'Исходная книга изменилась.' }
