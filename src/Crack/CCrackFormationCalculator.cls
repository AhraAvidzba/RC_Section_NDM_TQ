VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCrackFormationCalculator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Определение нагрузки образования нормальной трещины
' ==========================================================================
' Готовит модель материалов и критерий растяжения бетона, принимает состояния
' до и после образования трещины. Порядок изменения нагрузки задаёт
' CLimitSearchCoordinator; общий поиск и решение равновесия выполняют численные классы.
' Расчёт ширины раскрытия использует готовый CCrackFormationResult и выполняется отдельно.

Private Const CRACK_EQUILIBRIUM_TOLERANCE As Double = 1# ' Допуск равновесия по N как доля допуска, заданного пользователем для решателя.
Private Const CRACK_DIRECTION_TOLERANCE As Double = 0.001 ' Допуск сохранения направления моментного вектора в прямом поиске lambda_crc.
Private Const CRACK_STRAIN_RATIO_TOLERANCE As Double = 0.000000001 ' Точность достижения предельной деформации для подтверждения НДС внутри физических границ диаграммы.
Private Const CRACK_LAMBDA_BRACKET_LIMIT As Double = 1024# ' Верхняя граница служебного поиска lambda_crc, если прямой Newton не сошелся.
Private Const CRACK_ZERO_PATH_LAMBDA As Double = 0.000001 ' Окрестность начала пути для проверки постоянной части; не точность поиска.
Private Const NEAR_ZERO_STRAIN As Double = 0.000000000001 ' Численный ноль для деформаций и кривизн.
Private Const NEAR_ZERO_FORCE As Double = 0.000001 ' Численный ноль для отличия центрального растяжения от нулевой нагрузки.
Private Const CRACK_PATH_AUTO As String = "Auto" ' Общий поиск выбирает порядок изменения ненулевых компонентов нагрузки.
Private Const CRACK_PATH_N As String = "LambdaN" ' Масштабируются N и связанные с ней моменты от эксцентриситета; заданные моменты постоянны.
Private Const STRATEGY_AUTO As String = "Auto" ' Сначала UltimateStrain, при численной неудаче LoadMultiplier.
Private Const STRATEGY_ULTIMATE_STRAIN As String = "UltimateStrain" ' Прямой поиск плоскости по eps_bt,ult без одномерной скобки.
Private Const STRATEGY_LOAD_MULTIPLIER As String = "LoadMultiplier" ' Одномерный поиск lambda через серию обычных solve.

Private mConverged As Boolean ' True, если расчет трещины завершился без ошибки входных данных или несходимости.
Private mStopReason As String ' Краткая причина завершения: трещина найдена, не образована или равновесие не получено.
Private mDiagnosticLog As String ' Диагностика пути, критерия и состояний трещинообразования.
Private mDiagnosticLines() As String, mDiagnosticCount As Long, mDiagnosticCapacity As Long ' Строки журнала, число записанных строк и вместимость массива.
Private mDiagnosticDirty As Boolean ' Журнал собирается при чтении, без копирования всего текста каждой пробы.
Private mDiagnosticsEnabled As Boolean ' Отключает подробный журнал, когда txt-отчет выполнения не нужен.
Private mSolverCallCount As Long ' Сколько внутренних CSectionSolver/CStateSolutionRunner-вызовов выполнил расчет трещин.
Private mSearchExecuted As Boolean ' Признак фактического запуска численного поиска для текущего сочетания; аналитическая формула Ncrc в него не входит.
Private mFormationInternalStatus As EResultInternalStatus ' Машинный статус этапа образования нормальной трещины.
Private mFormationResultCode As EResultCode ' Машинный код причины результата образования нормальной трещины.
Private mCrackFormed As Boolean ' True, если по выбранной ветке расчета трещина считается образованной.
Private mCrackFormationPath As String ' Заданный LoadPath и его рабочая проекция на время расчёта.
Private mResolvedCrackFormationPath As String ' Фактический путь, который дал принятую точку образования трещины.
Private mCrackFormationSolutionStrategy As String ' Auto, UltimateStrain или LoadMultiplier для поиска стадии образования трещины.
Private mFailureSettingKeys As String ' Ключи ошибочных настроек для адресного пояснения готового результата.
Private mFormationSolutionMethod As String ' Фактически выполненный метод; Ncrc для аналитической центральной ветки.
Private mConcreteRbtSer As Double ' Rbt,ser для центральной ветки Ncrc и модели образования трещины, МПа.
Private mConcreteEb As Double ' Eb для Ared в центральной ветке Ncrc, МПа.
Private mConcreteEbt0 As Double ' eps_bt0 для формулы (8.54) СП 63 при однозначно растянутой эпюре.
Private mConcreteEbt2 As Double ' eps_bt2: предельная растягивающая деформация при двузначной эпюре.
Private mSteelEs As Double ' Es для приведенной площади центральной ветки Ncrc, МПа.
Private mCrackInitiationSpec As CMaterialModelSpec ' Спецификация модели образования трещины для обязательной предварительной проверки.
Private mCrackedStateSpec As CMaterialModelSpec ' Спецификация модели раскрытой трещины текущего LC.
Private mPreCrackState As CSectionStateResult ' Необязательное состояние до выключения растянутого бетона.
Private mPreCrackSolver As CSectionSolver ' НДС до образования трещины, используемое как начальное приближение состояния сразу после неё.
Private mPostCrackState As CSectionStateResult ' Необязательное состояние после выключения растянутого бетона для sigma_s,crc.
Private mPostCrackSolver As CSectionSolver ' НДС после образования трещины для получения sigma_s,crc без повторного решения.
Private mStateProvider As CStateProvider ' Общее получение конечных расчётных состояний; промежуточные пробы поиска здесь не сохраняются.
Private mFormationLoadDefined As Boolean ' True, если сохранены внутренние усилия именно на уровне образования трещины.
Private mFormationLoadN As Double ' Продольная сила служебного состояния образования трещины, Н.
Private mFormationLoadMx As Double ' Внутренний Mx служебного состояния образования трещины, Н*мм.
Private mFormationLoadMy As Double ' Внутренний My служебного состояния образования трещины, Н*мм.
Private mFormationPathFallbackPsi1 As Boolean ' True, если выбранная lambda-траектория уже треснула в постоянной части и sigma_s,crc не имеет честной точки.
Private mSolverMethod As String ' Newton или Secant для внутренних прямых расчетов состояния сечения.
Private mSolverLoadSteps As Long ' Число ступеней приложения нагрузки во внутреннем CSectionSolver.
Private mSolverMaxIterations As Long ' Максимум итераций на ступень для внутренних solve.
Private mSolverToleranceN As Double ' Допуск равновесия по N, Н.
Private mSolverToleranceMx As Double ' Допуск равновесия по Mx, Н*мм.
Private mSolverToleranceMy As Double ' Допуск равновесия по My, Н*мм.
Private mLambdaTolerance As Double ' Допуск интервала общего LoadMultiplier-поиска образования трещины.
Private mSolverSecantMaxRestarts As Long ' Число перезапусков секущей матрицы.
Private mLambdaCrc As Double ' Множитель нагрузки на пороге трещины: eps_bt,ult для общей ветки или Ncrc/N для центрального растяжения.
Private mNcrc As Double ' Усилие образования трещины для ветки истинного центрального растяжения, Н.
Private mFormationNcrc As Double ' Продольная сила в общей N+M ветке на найденной стадии образования трещины, Н.
Private mMcrc As Double ' Модуль изгибающего момента на стадии образования трещины, Н*мм.
Private mAred As Double ' Площадь приведенного сечения для Ncrc при центральном растяжении, мм2.
Private mCentralTensionBranch As Boolean ' True, если сработала отдельная ветка центрального растяжения.
Private mInputLoadState As CSectionLoadState ' Единый нормализованный LC с пользовательской точкой приложения.
Private mActiveSearchLoadPath As CLoadPathDescriptor ' Выбранное изменение нагрузки для текущей попытки поиска предела.
Private mRequestedLoadPath As String ' Плоская проекция запрошенного LoadPath до перебора путей Auto.
Private mCurrentLoadBelowFormationCriterion As Boolean ' На этом пути lambda=1 имеет допустимое равновесие без достижения критерия трещины.
Private mSearchReferenceX As Double ' Центр, относительно которого проверяется осевая составляющая выбранного пути, мм.
Private mSearchReferenceY As Double ' Центр, относительно которого проверяется осевая составляющая выбранного пути, мм.
Private mNumericalPathMath As CLoadPathMath ' Общая подготовка пути и точный кэш численной системы.

' ------------------------------
' Начальные настройки
' ------------------------------
' Задаёт начальные способ изменения нагрузки, стратегию поиска и численные
' параметры решения. Характеристики материалов перед расчётом берутся
' из фактически переданной модели материалов.
Private Sub Class_Initialize()
    mCrackFormationPath = CRACK_PATH_AUTO
    mCrackFormationSolutionStrategy = STRATEGY_AUTO
    mConcreteRbtSer = 1.8
    mConcreteEb = 32500#
    mSteelEs = 200000#
    mSolverMethod = "Newton"
    mSolverLoadSteps = 1
    mSolverMaxIterations = 40
    mSolverToleranceN = 1#
    mSolverToleranceMx = 1000#
    mSolverToleranceMy = 1000#
    mLambdaTolerance = 0.01
    mSolverSecantMaxRestarts = 2
    mDiagnosticsEnabled = True
End Sub

' ------------------------------
' Чтение настроек Config
' ------------------------------
' Читает настройки образования трещины и служебных решений НДС. Пользовательские
' единицы переводятся во внутренние мм, Н, Н*мм и МПа. Стратегия поиска
' обязательна, а LoadPath передаётся из строки сочетания. Пустая обязательная
' численная настройка Solver вызывает ошибку ввода.
Public Sub ApplySettings(ByVal settings As CSystemSettingsReader, Optional ByVal units As CUnitSystem = Nothing)
    If settings Is Nothing Then Exit Sub

    mCrackFormationSolutionStrategy = settings.GetRequiredString("SLS.Crack.InitiationSolutionStrategy")
    mCrackFormationSolutionStrategy = NormalizeCrackFormationSolutionStrategy(mCrackFormationSolutionStrategy, settings)

    mSolverMaxIterations = settings.GetLong("Solver.MaxIterations", mSolverMaxIterations, False)
    mSolverLoadSteps = settings.GetLong("Solver.LoadSteps", mSolverLoadSteps, False)
    mSolverToleranceN = settings.GetDouble("Solver.ToleranceN", mSolverToleranceN, False)
    mSolverToleranceMx = settings.GetDouble("Solver.ToleranceMx", mSolverToleranceMx, False)
    mSolverToleranceMy = settings.GetDouble("Solver.ToleranceMy", mSolverToleranceMy, False)
    mLambdaTolerance = settings.GetRequiredDouble("SLS.Crack.ToleranceLambda")
    ValidateSearchSettings settings
    If settings.HasKey("Solver.Method") Then mSolverMethod = settings.GetRawString("Solver.Method", mSolverMethod)
    mSolverSecantMaxRestarts = settings.GetLong("Solver.SecantMaxRestarts", mSolverSecantMaxRestarts, False)

    If Not units Is Nothing Then
        mSolverToleranceN = Sgn(mSolverToleranceN) * Abs(units.InputForceToInternal(mSolverToleranceN)) ' Отрицательный допуск остается ошибкой настройки и после перевода единиц.
        mSolverToleranceMx = Sgn(mSolverToleranceMx) * Abs(units.InputMomentMxToInternal(mSolverToleranceMx))
        mSolverToleranceMy = Sgn(mSolverToleranceMy) * Abs(units.InputMomentMyToInternal(mSolverToleranceMy))
    End If
End Sub

' Сбрасывает весь итог предыдущего LC, сохраняя только настройки.
Private Sub ClearResult()
    mConverged = False
    mStopReason = vbNullString
    mDiagnosticLog = vbNullString
    Erase mDiagnosticLines
    mDiagnosticCount = 0: mDiagnosticCapacity = 0: mDiagnosticDirty = False
    mSolverCallCount = 0
    mSearchExecuted = False
    mFormationInternalStatus = rsUnset
    mFormationResultCode = rcNone
    mCrackFormed = False
    mLambdaCrc = 0#
    mNcrc = 0#
    mFormationNcrc = 0#
    mMcrc = 0#
    mAred = 0#
    Set mPreCrackState = Nothing
    Set mPreCrackSolver = Nothing
    Set mPostCrackState = Nothing
    Set mPostCrackSolver = Nothing
    Set mCrackInitiationSpec = Nothing
    Set mCrackedStateSpec = Nothing
    mCentralTensionBranch = False
    mFormationLoadDefined = False
    mFormationLoadN = 0#
    mFormationLoadMx = 0#
    mFormationLoadMy = 0#
    mFormationPathFallbackPsi1 = False
    mResolvedCrackFormationPath = vbNullString
    mFormationSolutionMethod = vbNullString
    Set mInputLoadState = Nothing
    Set mActiveSearchLoadPath = Nothing
    mRequestedLoadPath = vbNullString
    mCurrentLoadBelowFormationCriterion = False
    mSearchReferenceX = 0#
    mSearchReferenceY = 0#
End Sub

' Выполняет самостоятельную проверку образования трещины. Выбирает физическую
' постановку, получает состояния до и после трещины общим способом решения НДС
' и возвращает готовый результат для расчёта ширины и вывода.
Public Function CheckFormation(ByVal section As CSectionModel, _
        ByVal materialProvider As CMaterialModelProvider, _
        ByVal crackedStateSpec As CMaterialModelSpec, ByVal crackInitiationSpec As CMaterialModelSpec, _
        ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double, _
        ByVal loadStateForClassification As CSectionLoadState, _
        ByVal centralReferenceX As Double, ByVal centralReferenceY As Double) As CCrackFormationResult
    Dim requestedPath As String
    requestedPath = mCrackFormationPath
    mCrackFormationPath = NormalizeCrackFormationPath(requestedPath, loadStateForClassification)
    On Error GoTo RestoreRequestedPath
    CheckFormationCore section, materialProvider, crackedStateSpec, crackInitiationSpec, _
        targetN, targetMx, targetMy, loadStateForClassification, centralReferenceX, centralReferenceY
    mCrackFormationPath = requestedPath
    Dim result As CCrackFormationResult
    Set result = New CCrackFormationResult
    result.InitializeFromCalculator Me, ResultMeta
    Set CheckFormation = result
    Exit Function
RestoreRequestedPath:
    mCrackFormationPath = requestedPath ' Проекция зависит от нагрузки следующего вызова, исходный выбор сохраняется и при сбое.
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

' Возвращает фактический код завершения проверки образования трещины, не определяя его по
' тексту.
Public Property Get ResultMeta() As CResultMeta
    Dim meta As CResultMeta
    Set meta = New CResultMeta
    If mFormationInternalStatus = rsUnset Then
        meta.SetResult rsInternalError, rcInternalError, rkCrackFormation, "Результат образования трещины не заполнен.", _
            vbNullString, True, False
    Else
        meta.SetResult mFormationInternalStatus, mFormationResultCode, rkCrackFormation, mStopReason, _
            vbNullString, True, (mSearchExecuted Or mSolverCallCount > 0 Or mFormationInternalStatus = rsSuccess Or _
                mFormationInternalStatus = rsSuccessWithWarning)
    End If
    meta.SourceKeys = mFailureSettingKeys
    Set ResultMeta = meta
End Property

' Проверяет, подтверждена ли найденная нагрузка физически допустимым НДС.
' Неудачное PreCrackState сохраняется для диагностики, но не подтверждает
' предельную точку. Аналитическая Ncrc без НДС допустима только
' при успешном результате соответствующей проверки.
Public Property Get HasLimitPoint() As Boolean
    If Not mFormationLoadDefined Or mFormationPathFallbackPsi1 Then Exit Property
    If Not mPreCrackState Is Nothing Then
        HasLimitPoint = mPreCrackState.Converged And mPreCrackState.WithinPhysicalRange And _
            Not mPreCrackState.ExtensionUsed
    Else
        HasLimitPoint = (mFormationInternalStatus = rsSuccess Or mFormationInternalStatus = rsSuccessWithWarning)
    End If
End Property

' Передает исходный полный вектор найденной точки, до переноса моментов.
Public Sub PointLoads(ByRef nValue As Double, ByRef mxValue As Double, ByRef myValue As Double)
    FormationLoads nValue, mxValue, myValue
End Sub

' Сохраняет факт наличия трещины при невозможности выделить отдельную пороговую нагрузку.
' Несуществующее состояние после трещины для уточнения psi_s не подставляется.
Public Property Get FallbackPsi1() As Boolean
    FallbackPsi1 = mFormationPathFallbackPsi1
End Property

' Выполняет проверку образования трещины и сохраняет её рабочие данные.
Private Sub CheckFormationCore(ByVal section As CSectionModel, _
        ByVal materialProvider As CMaterialModelProvider, ByVal crackedStateSpec As CMaterialModelSpec, _
        ByVal crackInitiationSpec As CMaterialModelSpec, _
        ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double, _
        ByVal loadStateForClassification As CSectionLoadState, _
        ByVal centralReferenceX As Double, ByVal centralReferenceY As Double)
    ClearResult
    ValidateFormationInputs section, materialProvider, loadStateForClassification, crackedStateSpec, crackInitiationSpec
    Set mInputLoadState = loadStateForClassification
    Set mCrackedStateSpec = crackedStateSpec.Clone
    If crackInitiationSpec.IsComplete Then Set mCrackInitiationSpec = crackInitiationSpec.Clone
    ApplyMaterialProviderProperties materialProvider
    NormalizeSettings
    mRequestedLoadPath = mCrackFormationPath
    mSearchReferenceX = centralReferenceX
    mSearchReferenceY = centralReferenceY

    ' При нулевой проекции в режиме Auto поиск порога не запускается.
    ' Явный плоский путь без масштабируемого усилия проверяется общими правилами.
    If mRequestedLoadPath = CRACK_PATH_AUTO And loadStateForClassification.N = 0# And _
            loadStateForClassification.LoadPointMx = 0# And loadStateForClassification.LoadPointMy = 0# Then
        mResolvedCrackFormationPath = "None"
        If loadStateForClassification.HasSpatialComponents Then
            FinishNoCrack "В проверке по N, Mx и My все три усилия равны нулю. Нормальная трещина по этой постановке не образуется."
        Else
            mConverged = True
            SetFormationResult rsNotApplicable, rcNotApplicable, _
                "Нагрузки сочетания равны нулю; поиск точки образования трещины не требуется."
        End If
        Exit Sub
    End If

    Dim paths As Variant, coordinator As CLimitSearchCoordinator
    Set coordinator = New CLimitSearchCoordinator
    paths = coordinator.LoadPathKeys(mCrackFormationPath, loadStateForClassification)
    If UBound(paths) = LBound(paths) And IsCentralTensionPath(CStr(paths(LBound(paths))), loadStateForClassification, _
            centralReferenceX, centralReferenceY) Then
        mCrackFormationPath = CStr(paths(LBound(paths)))
        CheckCentralTensionFormation section, materialProvider, targetN, targetMx, targetMy, loadStateForClassification
    Else
        CheckGeneralFormation section, materialProvider, targetN, targetMx, targetMy, _
            loadStateForClassification, centralReferenceX, centralReferenceY
    End If
End Sub

' Проверяет только настройки образования трещины и физические параметры
' его модели; коэффициенты и предел ширины принадлежат Width.
Private Sub NormalizeSettings()
    mCrackFormationSolutionStrategy = NormalizeCrackFormationSolutionStrategy(mCrackFormationSolutionStrategy)
    ValidateSearchSettings
    If mConcreteRbtSer <= 0# Then Err.Raise vbObjectError + 3711, "CCrackFormationCalculator", "Concrete.Rbt.SLS должен быть положительным для расчета трещин."
    If mConcreteEb <= 0# Then Err.Raise vbObjectError + 3712, "CCrackFormationCalculator", "Concrete.Eb должен быть положительным для расчета трещин."
    If mSteelEs <= 0# Then Err.Raise vbObjectError + 3713, "CCrackFormationCalculator", "Steel.Es должен быть положительным для расчета трещин."
    If mConcreteEbt0 <= 0# Then Err.Raise vbObjectError + 3714, "CCrackFormationCalculator", "Concrete.Ebt0 должен быть положительным для проверки образования трещины."
    If mConcreteEbt2 <= 0# Then Err.Raise vbObjectError + 3715, "CCrackFormationCalculator", "Concrete.Ebt2 должен быть положительным для проверки образования трещины."
    If mConcreteEbt0 > mConcreteEbt2 Then Err.Raise vbObjectError + 3716, "CCrackFormationCalculator", "Concrete.Ebt0 не должен быть больше Concrete.Ebt2 для формулы (8.54)."
End Sub

' Численная точность скобки не меняет критерий и конечную физическую приемку.
Public Sub ValidateSearchSettings(Optional ByVal settings As CSystemSettingsReader = Nothing)
    If IsFiniteDouble(mLambdaTolerance) Then
        If mLambdaTolerance > 0# Then Exit Sub
    End If
    Dim message As String
    message = "SLS.Crack.ToleranceLambda: допуск поиска множителя нагрузки должен быть положительным."
    If Not settings Is Nothing Then message = settings.InputErrorMessage("SLS.Crack.ToleranceLambda", _
        "Допуск поиска множителя нагрузки должен быть положительным.", "Введите число больше нуля.")
    Err.Raise vbObjectError + 3740, "CCrackFormationCalculator", message
End Sub

' Проверяет геометрию, подготовку материалов и модель образования трещины
' перед предварительной проверкой. Полное текущее НДС с трещинами
' на этом этапе ещё не требуется.
Private Sub ValidateFormationInputs(ByVal section As CSectionModel, ByVal materialProvider As CMaterialModelProvider, _
        ByVal loadStateForClassification As CSectionLoadState, ByVal crackedStateSpec As CMaterialModelSpec, _
        ByVal crackInitiationSpec As CMaterialModelSpec)
    If section Is Nothing Then Err.Raise vbObjectError + 3726, "CCrackFormationCalculator", "Модель расчетного сечения не передана."
    If section.ConcreteCount <= 0 Then Err.Raise vbObjectError + 3727, "CCrackFormationCalculator", "В модели расчетного сечения нет бетонных элементов."
    If section.RebarCount <= 0 Then Err.Raise vbObjectError + 3728, "CCrackFormationCalculator", "В модели расчетного сечения нет арматурных элементов."
    If materialProvider Is Nothing Then Err.Raise vbObjectError + 3729, "CCrackFormationCalculator", "Поставщик материалов не передан."
    If loadStateForClassification Is Nothing Then Err.Raise vbObjectError + 3730, "CCrackFormationCalculator", "CSectionLoadState не передан."
    If crackedStateSpec Is Nothing Then _
        Err.Raise vbObjectError + 3731, "CCrackFormationCalculator", "Не передана модель материалов для НДС с трещинами (MaterialModel.CrackedState)."
    If Not crackedStateSpec.IsComplete Then _
        Err.Raise vbObjectError + 3731, "CCrackFormationCalculator", "Не передана модель материалов для НДС с трещинами (MaterialModel.CrackedState)."
    If crackInitiationSpec Is Nothing Then _
        Err.Raise vbObjectError + 3732, "CCrackFormationCalculator", "Для Calculation.Crack.Width нужна MaterialModel.CrackInitiation."
    If Not crackInitiationSpec.IsComplete Then _
        Err.Raise vbObjectError + 3732, "CCrackFormationCalculator", "Для Calculation.Crack.Width нужна MaterialModel.CrackInitiation."
End Sub

' Проверяет центральное растяжение по Ncrc. Состояния до и после трещины
' сохраняет в том же формате, что и при общем поиске нагрузки образования трещины.
Private Sub CheckCentralTensionFormation(ByVal section As CSectionModel, _
        ByVal materialProvider As CMaterialModelProvider, ByVal targetN As Double, _
        ByVal targetMx As Double, ByVal targetMy As Double, _
        ByVal loadStateForClassification As CSectionLoadState)
    mCentralTensionBranch = True
    mFormationSolutionMethod = "Ncrc"

    If Not IsTensionLoad(loadStateForClassification) Then
        FinishNoCrack "Центральная ветка: продольная сила не является растягивающей."
        Exit Sub
    End If

    mNcrc = CentralTensionCrackForce(section)
    mFormationNcrc = mNcrc
    mMcrc = 0#
    If mNcrc <= 0# Or targetN <= 0# Then
        SetFormationInvalidInput "InputError: для центрального растяжения не удалось определить Ncrc."
        Exit Sub
    End If

    Dim activePath As String
    activePath = mCrackFormationPath

    mLambdaCrc = mNcrc / targetN
    If mLambdaCrc <= 0# Then
        SetFormationNumericalFailure "NumericalFailure: найденное lambda_crc по Ncrc неположительно."
        Exit Sub
    End If

    If mLambdaCrc > 1# Then
        StoreFormationLoad targetN * mLambdaCrc, targetMx * mLambdaCrc, targetMy * mLambdaCrc
        mResolvedCrackFormationPath = activePath
        FinishFormationNotReached "Трещина не образована: расчетная сила образования трещины больше заданной растягивающей силы."
        Exit Sub
    End If

    StoreFormationLoad targetN * mLambdaCrc, targetMx * mLambdaCrc, targetMy * mLambdaCrc
    mResolvedCrackFormationPath = activePath
    If Not BuildPreCrackState(section, materialProvider, targetN, targetMx, targetMy) Then Exit Sub
    mCrackFormed = HasLimitPoint ' Подтверждённая пороговая нагрузка означает образование трещины даже при неудаче состояния после неё. Его отказ сохраняется для диагностики и выбора psi_s и не отменяет уже найденный порог.
    If Not EnsurePostCrackState(section, materialProvider, Nothing, targetN, targetMx, targetMy) Then Exit Sub

    mConverged = True
    mCrackFormed = True
    SetFormationSuccess "Предварительная проверка Ncrc: трещина образуется при текущей нагрузке."
    AppendDiagnostic "formation=Ncrc; lambda_crc=" & FormatNumberInvariant(mLambdaCrc)
End Sub

' Проверяет общую изгибную/внецентренную ветку по предельной растягивающей
' деформации бетона. Состояние PostCrackState решается сразу, чтобы затем не
' пересчитывать его при уточнении psi_s.
Private Sub CheckGeneralFormation(ByVal section As CSectionModel, _
        ByVal materialProvider As CMaterialModelProvider, _
        ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double, _
        ByVal loadStateForClassification As CSectionLoadState, _
        ByVal centralReferenceX As Double, ByVal centralReferenceY As Double)
    If mCrackInitiationSpec Is Nothing Then
        SetFormationInvalidInput "InputError: для Calculation.Crack.Width требуется MaterialModel.CrackInitiation."
        Exit Sub
    End If
    Dim momentMxAtReference As Double
    Dim momentMyAtReference As Double
    momentMxAtReference = loadStateForClassification.MxAboutPoint(centralReferenceY)
    momentMyAtReference = loadStateForClassification.MyAboutPoint(centralReferenceX)

    If Not FindGeneralFormationLambda(section, materialProvider, targetN, targetMx, targetMy, _
            momentMxAtReference, momentMyAtReference, centralReferenceX, centralReferenceY) Then Exit Sub

    If mFormationLoadDefined Then
        mFormationNcrc = FormationNValue()
        mMcrc = CrackMomentFromFormationLoad(centralReferenceX, centralReferenceY)
    End If

    If mLambdaCrc > 1# Then
        FinishFormationNotReached "Трещина не образована: пороговая точка трещинообразования находится за текущей нагрузкой."
        Exit Sub
    End If

    If mFormationPathFallbackPsi1 Then Exit Sub

    mCrackFormed = HasLimitPoint
    If Not EnsurePostCrackState(section, materialProvider, Nothing, targetN, targetMx, targetMy) Then Exit Sub

    mConverged = True
    mCrackFormed = True
    SetFormationSuccess "Предварительная проверка Mcrc: трещина образуется при текущей нагрузке."
End Sub

' Передаёт поиск нагрузки образования трещины общим алгоритмам LimitSearch.
' Здесь сохраняются критерий бетона, диагностика и состояния до и после трещины;
' порядок изменения нагрузки и численный поиск выполняются общими классами.
Private Function FindGeneralFormationLambda(ByVal section As CSectionModel, _
        ByVal materialProvider As CMaterialModelProvider, _
        ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double, _
        ByVal momentMxAtReference As Double, ByVal momentMyAtReference As Double, _
        ByVal referenceX As Double, ByVal referenceY As Double) As Boolean
    Dim concreteMaterial As CMaterialDiagram
    Dim steelMaterial As CMaterialDiagram
    Set concreteMaterial = materialProvider.ConcreteMaterialForEquilibriumFromSpec(mCrackInitiationSpec)
    Set steelMaterial = materialProvider.SteelMaterialForEquilibriumFromSpec(mCrackInitiationSpec)

    Dim request As CLimitSearchRequest
    Set request = New CLimitSearchRequest
    InitializeCrackFormationSearchRequest request, Me, section, concreteMaterial, steelMaterial, _
        mCrackFormationSolutionStrategy, mCrackFormationPath, targetN, targetMx, targetMy, _
        momentMxAtReference, momentMyAtReference, referenceX, referenceY
    request.ConfigureLoadPathSelection mCrackFormationPath, mInputLoadState

    Dim searchResult As CLimitSearchResult
    Set searchResult = ExecuteFormationSearch(request)
    If searchResult Is Nothing Then Exit Function

    Select Case searchResult.Meta.ResultCode
        Case rcCriterionNotReached
            FindGeneralFormationLambda = mFormationLoadDefined
        Case rcCrackNotFormed
            Exit Function
        Case rcCheckPassed
            If mFormationPathFallbackPsi1 Or mFormationLoadDefined Then
                FindGeneralFormationLambda = True
            Else
                SetFormationNumericalFailure _
                    "NumericalFailure: поиск сообщил об образовании трещины, но не передал усилия точки трещинообразования."
            End If
        Case Else
            FindGeneralFormationLambda = searchResult.Succeeded
    End Select
End Function

' Готовит одну попытку поиска образования трещины для общего LimitSearch.
' Диагностика сохраняется общей для всего Auto-перебора, а расчетные поля
' конкретной попытки очищаются.
Public Sub LimitSearchBeginCrackFormationAttempt(ByVal pathKey As String, _
        Optional ByVal loadPath As CLoadPathDescriptor = Nothing)
    ClearFormationAttemptState
    mCrackFormationPath = pathKey
    Set mActiveSearchLoadPath = loadPath
End Sub

' Сохраняет фактически выбранный путь и причины переходов Auto.
' При последующей проверке наличия трещины эта история остаётся в ResultComment.
Public Sub LimitSearchFinishLoadPath(ByVal pathKey As String, ByVal history As String, ByVal hadPreviousAttempts As Boolean)
    mResolvedCrackFormationPath = pathKey
    If hadPreviousAttempts And mFormationInternalStatus = rsSuccess Then mFormationInternalStatus = rsSuccessWithWarning
    If Len(Trim$(history)) = 0 Then Exit Sub
    mStopReason = Trim$(history) & " Итоговый путь " & CrackFormationPathDisplayNameForKey(pathKey) & ": " & mStopReason
End Sub

' Сообщает координатору, что текущий результат окончательный и переключаться
' с UltimateStrain на LoadMultiplier уже не нужно.
Public Function LimitSearchStoppedTerminally() As Boolean
    LimitSearchStoppedTerminally = FormationSearchStoppedTerminally()
End Function

' Возвращает отображаемое имя текущего пути lambda для диагностического отчета.
Public Function LimitSearchCrackFormationPathDisplayName() As String
    LimitSearchCrackFormationPathDisplayName = CrackFormationPathDisplayName()
End Function

' Возвращает отображаемое имя указанного пути lambda для Auto-диагностики.
Public Function LimitSearchCrackFormationPathDisplayNameForKey(ByVal pathKey As String) As String
    LimitSearchCrackFormationPathDisplayNameForKey = CrackFormationPathDisplayNameForKey(pathKey)
End Function

' Добавляет сообщение общего поиска предела в диагностику образования трещины.
Public Sub LimitSearchAppendDiagnostic(ByVal text As String)
    AppendDiagnostic text
End Sub

' Очищает рабочую причину остановки перед попыткой другого численного метода на том же пути.
Public Sub LimitSearchClearStopReason()
    mStopReason = vbNullString
    mFormationInternalStatus = rsUnset
    mFormationResultCode = rcNone
    mFailureSettingKeys = vbNullString
End Sub

' Возвращает сохранённую причину только при отсутствии машинного исхода дополнительной попытки.
' Пустой/локализованный комментарий уже зафиксированного исхода не отменяет его.
Public Sub LimitSearchSetStopReasonIfEmpty(ByVal text As String)
    If mFormationInternalStatus = rsUnset Then SetFormationNumericalFailure text
End Sub

' Запускает поиск образования трещины по предельной деформации UltimateStrain.
' Этот метод используется общим поиском; самостоятельная инженерная проверка
' вызывается через CheckFormation.
Public Function LimitSearchRunCrackFormationUltimate(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double, _
        ByVal momentMxAtReference As Double, ByVal momentMyAtReference As Double, _
        ByVal referenceX As Double, ByVal referenceY As Double) As Boolean
    mFormationSolutionMethod = STRATEGY_ULTIMATE_STRAIN
    LimitSearchRunCrackFormationUltimate = CalculateLambdaCrcByUltimateStrain(section, _
        concreteMaterial, steelMaterial, targetN, targetMx, targetMy, _
        momentMxAtReference, momentMyAtReference, referenceX, referenceY)
End Function

' Создаёт общую зависимость усилий для LoadMultiplier с учётом расчётной точки.
' Поисковый класс использует её без собственной формулы переноса моментов для трещин.
Public Function LimitSearchCrackFormationLoadPath(ByVal targetN As Double, _
        ByVal targetMomentMx As Double, ByVal targetMomentMy As Double, _
        ByVal referenceX As Double, ByVal referenceY As Double) As CLoadPathVector
    Set LimitSearchCrackFormationLoadPath = FormationLoadPath(targetN, targetMomentMx, targetMomentMy, referenceX, referenceY)
End Function

' Оценивает физический смысл начальной точки LoadMultiplier после решения НДС.
' Постоянная трещина и отсутствие активной нагрузки являются исходами задачи,
' а не правилами общего расширения lambda-скобки.
Public Function LimitSearchAcceptFormationInitialPoint(ByVal targetN As Double, _
        ByVal momentMxAtReference As Double, ByVal momentMyAtReference As Double, _
        ByVal residual As Double) As Boolean
    If residual >= 0# Then
        MarkFormationPathFallback "Постоянная часть пути " & CrackFormationPathDisplayName() & _
            " уже образует нормальную трещину. Отдельная точка ее образования на этом пути не определяется."
        Exit Function
    End If
    If Not LimitSearchCrackFormationHasScaledLoad(targetN, momentMxAtReference, momentMyAtReference) Then
        SetFormationInvalidInput "Для пути " & CrackFormationPathDisplayName() & _
            " хотя бы одно отмеченное усилие сочетания должно быть ненулевым."
        Exit Function
    End If
    If IsNonTensileForcePath(targetN) Then
        FinishNoCrack "Путь " & CrackFormationPathDisplayName() & _
            " увеличивает только центральное сжатие, а постоянные моменты не образуют нормальную трещину. Критерий трещинообразования на этом пути не достигается."
        Exit Function
    End If
    LimitSearchAcceptFormationInitialPoint = True
End Function

' Проверяет, есть ли ненулевая масштабируемая часть выбранной нагрузки.
' Если её нет, численное построение интервала нагрузок не запускается;
' физический итог определяет сама проверка образования трещины.
Public Function LimitSearchCrackFormationHasScaledLoad(ByVal targetN As Double, _
        ByVal targetMomentMx As Double, ByVal targetMomentMy As Double) As Boolean
    If Not mActiveSearchLoadPath Is Nothing Then
        LimitSearchCrackFormationHasScaledLoad = mActiveSearchLoadPath.HasScaledLoad
        Exit Function
    End If
    Dim path As CLoadPathVector
    Set path = FormationLoadPath(targetN, targetMomentMx, targetMomentMy, mSearchReferenceX, mSearchReferenceY)
    LimitSearchCrackFormationHasScaledLoad = (path.NBase <> 0# Or path.MxBase <> 0# Or path.MyBase <> 0#)
End Function

' Решает одну пробную нагрузку lambda для определения образования трещины.
' Возвращаемая функция отрицательна до eps_bt,ult и неотрицательна
' при достижении порога; такой же знак принят в общем поиске несущей способности.
Public Function LimitSearchEvaluateCrackFormationLoadMultiplier(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal loadPath As CLoadPathVector, ByVal startSolver As CSectionSolver, _
        ByVal lambdaValue As Double, ByRef functionValue As Double, _
        ByRef probeState As String, ByRef solver As CSectionSolver) As Boolean
    mFormationSolutionMethod = STRATEGY_LOAD_MULTIPLIER
    mSearchExecuted = True
    Dim probeN As Double
    Dim probeMx As Double
    Dim probeMy As Double
    loadPath.Target lambdaValue, probeN, probeMx, probeMy

    If IsZeroLoadProbe(probeN, probeMx, probeMy) Then
        functionValue = -1#
        probeState = "Acceptable"
        Set solver = Nothing
        LimitSearchEvaluateCrackFormationLoadMultiplier = True
        Exit Function
    End If

    If ProbeLoadScalingFormation(section, concreteMaterial, steelMaterial, loadPath, _
            startSolver, lambdaValue, solver, functionValue, probeState) Then
        If functionValue < 0# Then probeState = "Acceptable"
        LimitSearchEvaluateCrackFormationLoadMultiplier = True
    Else
        probeState = "NumericalFailure"
    End If
End Function

' Отличает нулевую начальную нагрузку от обычной пробы равновесия. Моменты
' сравниваются с фактическими размерными допусками решателя.
Private Function IsZeroLoadProbe(ByVal nValue As Double, ByVal mxValue As Double, _
        ByVal myValue As Double) As Boolean
    IsZeroLoadProbe = (Abs(nValue) <= NEAR_ZERO_FORCE And _
        Abs(mxValue) <= MaxDouble(mSolverToleranceMx, CRACK_DIRECTION_TOLERANCE) And _
        Abs(myValue) <= MaxDouble(mSolverToleranceMy, CRACK_DIRECTION_TOLERANCE))
End Function

' Финализирует найденную LoadMultiplier-точку образования трещины.
' В CCrackFormationCalculator остается только смысл результата: сохранение Ncrc/Mcrc
' и состояния PreCrackState; сам одномерный поиск уже завершен выше.
Public Function LimitSearchFinalizeCrackFormationLoadMultiplier(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal loadPath As CLoadPathVector, ByVal lambdaValue As Double, _
        ByVal solver As CSectionSolver, ByVal iterations As Long) As Boolean
    If solver Is Nothing Then
        SetFormationResult rsInternalError, rcInternalError, "Точка образования трещины не вернула состояние НДС."
        Exit Function
    End If
    If Not solver.Converged Then
        SetFormationNumericalFailure "NumericalFailure: точка образования трещины не имеет сходящегося НДС."
        Exit Function
    End If

    ' Верхняя сторона скобки доказывает достижение критерия, но не является
    ' автоматически физической предельной точкой. Уточняем плоскость и lambda
    ' общим Newton по тому же пути; сдвиг нагрузки без равновесия запрещен.
    Dim residual As Double, limitState As String
    If Not FirstFormationLimitResidual(section, solver, concreteMaterial, steelMaterial, residual, limitState) Then Exit Function
    Dim stateRunner As CStateSolutionRunner
    Set stateRunner = New CStateSolutionRunner
    If Abs(residual) > CRACK_STRAIN_RATIO_TOLERANCE Or _
            Not stateRunner.StateWithinPhysicalRange(section, solver, concreteMaterial, steelMaterial) Then
        Dim problem As CCrackLimitSearchProblem
        Set problem = New CCrackLimitSearchProblem
        problem.Initialize Me
        Dim search As CUltimateStrainSearch
        Set search = New CUltimateStrainSearch
        LimitSearchFinalizeCrackFormationLoadMultiplier = search.RunNewton(problem, section, _
            concreteMaterial, steelMaterial, loadPath, solver, _
            "Не удалось уточнить физическую точку образования трещины после поиска скобки.")
        Exit Function
    End If

    If limitState = "OtherPhysicalLimit" Then
        LimitSearchFinalizeCrackFormationLoadMultiplier = FinishAtOtherPhysicalLimit(section, _
            concreteMaterial, steelMaterial, loadPath, lambdaValue, solver)
        Exit Function
    End If

    mLambdaCrc = lambdaValue
    StoreFormationLoadFromPath loadPath, mLambdaCrc
    Set mPreCrackSolver = solver
    Set mPreCrackState = New CSectionStateResult
    mPreCrackState.InitializeFromSolver sstPreCrackState, cpMcrc, _
        mCrackInitiationSpec, solver, _
        stateRunner.StateUsesExtension(section, solver, concreteMaterial, steelMaterial), _
        stateRunner.StateWithinPhysicalRange(section, solver, concreteMaterial, steelMaterial)
    If Not AcceptFormationState(mPreCrackState, "До образования трещины") Then Exit Function
    If mLambdaCrc > 1# Then
        FinishFormationNotReached "Трещина не образована: найденная точка трещинообразования находится за текущей нагрузкой."
        LimitSearchFinalizeCrackFormationLoadMultiplier = True
        Exit Function
    End If
    AppendDiagnostic "lambda_crc=" & FormatNumberInvariant(mLambdaCrc) & _
        "; iterations=" & CStr(iterations) & "; method=LoadMultiplier"
    AppendDiagnostic "LoadMultiplier успешно нашел точку образования трещины."
    SetFormationSuccess "Точка образования трещины найдена методом LoadMultiplier."
    LimitSearchFinalizeCrackFormationLoadMultiplier = True
End Function

' Отмечает наличие трещины уже в постоянной части нагрузки.
' На этом пути отдельное состояние в момент образования для sigma_s,crc не определяется.
Public Sub LimitSearchMarkFormationPathFallback(ByVal reason As String)
    MarkFormationPathFallback reason
End Sub

' Сохраняет результат «трещина не образована» для выбранного изменения нагрузки.
Public Sub LimitSearchFinishNoCrack(ByVal reason As String)
    FinishNoCrack reason
End Sub

' Записывает причину численной остановки LoadMultiplier-поиска трещины.
Public Sub LimitSearchSetCrackFormationStopReason(ByVal reason As String)
    SetFormationNumericalFailure reason
End Sub

' Сохраняет достижение технической верхней границы поиска без доказанного предела.
' Auto может попробовать следующий путь. При явном LoadPath остаётся
' SEARCH_BOUND_REACHED: это не доказательство отсутствия трещины
' и не самостоятельный признак численной несходимости.
Public Sub LimitSearchSetCrackFormationSearchBoundReached(ByVal reason As String)
    mConverged = False
    mCrackFormed = False
    SetFormationResult rsCheckFailed, rcSearchBoundReached, reason
    AppendDiagnostic reason
End Sub

' Возвращает допуск бисекции для точки образования трещины.
Public Property Get LimitSearchCrackLambdaTolerance() As Double
    LimitSearchCrackLambdaTolerance = mLambdaTolerance
End Property

' Возвращает верхнюю границу расширения скобки трещинообразования.
Public Property Get LimitSearchCrackBracketLimit() As Double
    LimitSearchCrackBracketLimit = CRACK_LAMBDA_BRACKET_LIMIT
End Property

' Возвращает максимум итераций для LoadMultiplier-ветки трещинообразования.
Public Property Get LimitSearchCrackMaxIterations() As Long
    LimitSearchCrackMaxIterations = mSolverMaxIterations
End Property

' Строит стартовую плоскость для общего UltimateStrain-поиска трещинообразования.
Public Sub LimitSearchInitializeUltimateGuess(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal loadPath As CLoadPathVector, ByVal startSolver As CSectionSolver, _
        ByRef eps0 As Double, ByRef kx As Double, ByRef ky As Double)
    mSearchExecuted = True ' Общий Newton уже проверил свои настройки; подготовка старта является частью реально начатой попытки, даже если ее арифметика завершится отказом.
    Dim guessN As Double
    Dim guessMx As Double
    Dim guessMy As Double
    loadPath.Target 1#, guessN, guessMx, guessMy
    InitializeCrcLoadPathGuess section, concreteMaterial, steelMaterial, startSolver, _
        guessN, guessMx, guessMy, eps0, kx, ky
End Sub

' Возвращает невязки UltimateStrain для критерия образования трещины.
Public Function LimitSearchEvaluateUltimateResidual(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal loadPath As CLoadPathVector, ByVal eps0 As Double, _
        ByVal kx As Double, ByVal ky As Double, ByRef solver As CSectionSolver, _
        ByRef rPath1 As Double, ByRef rPath2 As Double, ByRef rLimit As Double, _
        ByRef lambdaValue As Double, ByRef state As String, Optional ByVal centeredPlane As Boolean = False, Optional ByVal reuseTrialSolver As Boolean = False) As Boolean
    LimitSearchEvaluateUltimateResidual = EvaluateCrcLoadPathResidual(section, _
        concreteMaterial, steelMaterial, loadPath, eps0, kx, ky, solver, _
        rPath1, rPath2, rLimit, lambdaValue, state, centeredPlane, reuseTrialSolver)
End Function

' Проверяет, что общий UltimateStrain дошел до точки eps_bt,ult.
Public Function LimitSearchUltimateResidualReached(ByVal rPath1 As Double, _
        ByVal rPath2 As Double, ByVal rLimit As Double) As Boolean
    LimitSearchUltimateResidualReached = (Abs(rPath1) <= CRACK_EQUILIBRIUM_TOLERANCE And _
        Abs(rPath2) <= CRACK_EQUILIBRIUM_TOLERANCE And _
        Abs(rLimit) <= CRACK_STRAIN_RATIO_TOLERANCE)
End Function

' Вычисляет общую меру невязок для подбора шага при поиске образования трещины.
' Невязки нагрузки и деформационного критерия делятся на соответствующие допуски,
' чтобы уменьшение ошибки критерия не скрывалось временной невязкой усилий.
' Условия окончательного подтверждения НДС не меняются.
Public Function LimitSearchUltimateResidualNorm(ByVal rPath1 As Double, _
        ByVal rPath2 As Double, ByVal rLimit As Double) As Double
    If mNumericalPathMath Is Nothing Then Set mNumericalPathMath = New CLoadPathMath
    LimitSearchUltimateResidualNorm = mNumericalPathMath.ResidualNorm(rPath1, rPath2, rLimit, _
        CRACK_EQUILIBRIUM_TOLERANCE / CRACK_STRAIN_RATIO_TOLERANCE)
End Function

' Сохраняет найденное состояние образования трещины после общего UltimateStrain.
Public Function LimitSearchFinalizeUltimateResult(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal loadPath As CLoadPathVector, _
        ByVal lambdaValue As Double, ByVal solver As CSectionSolver, _
        ByVal state As String, ByVal iterations As Long) As Boolean
    If solver Is Nothing Then
        SetFormationResult rsInternalError, rcInternalError, "Не получена предельная плоскость образования трещины."
        Exit Function
    End If
    solver.ToleranceN = mSolverToleranceN
    solver.ToleranceMx = mSolverToleranceMx
    solver.ToleranceMy = mSolverToleranceMy
    If Not solver.ConfirmEquilibrium(loadPath.TargetN(lambdaValue), _
            loadPath.TargetMx(lambdaValue), loadPath.TargetMy(lambdaValue)) Then
        SetFormationNumericalFailure "Предельная плоскость образования трещины не удовлетворяет равновесию."
        Exit Function
    End If
    If lambdaValue < 0# Then
        SetFormationNumericalFailure "NumericalFailure: найденное состояние образования трещины имеет отрицательный lambda_crc."
        Exit Function
    End If
    If state = "OtherPhysicalLimit" Then
        LimitSearchFinalizeUltimateResult = FinishAtOtherPhysicalLimit(section, _
            concreteMaterial, steelMaterial, loadPath, lambdaValue, solver)
        Exit Function
    End If
    If TryMarkConstantPartFormationFallback(section, concreteMaterial, steelMaterial, _
            loadPath, lambdaValue) Then
        LimitSearchFinalizeUltimateResult = True
        Exit Function
    End If

    mLambdaCrc = lambdaValue
    StoreFormationLoadFromPath loadPath, mLambdaCrc
    Set mPreCrackSolver = solver
    Set mPreCrackState = New CSectionStateResult
    Dim stateRunner As CStateSolutionRunner
    Set stateRunner = New CStateSolutionRunner
    mPreCrackState.InitializeFromSolver sstPreCrackState, cpMcrc, _
        mCrackInitiationSpec, solver, _
        stateRunner.StateUsesExtension(section, solver, concreteMaterial, steelMaterial), _
        stateRunner.StateWithinPhysicalRange(section, solver, concreteMaterial, steelMaterial)
    If Not AcceptFormationState(mPreCrackState, "До образования трещины") Then Exit Function
    If mLambdaCrc > 1# Then
        FinishFormationNotReached "Трещина не образована: найденная точка трещинообразования находится за текущей нагрузкой."
        LimitSearchFinalizeUltimateResult = True
        Exit Function
    End If
    AppendDiagnostic "lambda_crc=" & FormatNumberInvariant(mLambdaCrc) & _
        "; iterations=" & CStr(iterations) & "; method=UltimateStrain"
    AppendDiagnostic "UltimateStrain успешно нашел точку образования трещины."
    SetFormationSuccess "Точка образования трещины найдена методом UltimateStrain."
    LimitSearchFinalizeUltimateResult = True
End Function

' Переводит UltimateStrain-поиск трещины в численную остановку.
Public Sub LimitSearchSetUltimateNumericalFailure(ByVal reason As String)
    SetFormationNumericalFailure reason
End Sub

' Переносит код причины общего поиска в статус проверки образования трещины.
' Отсутствие обязательного объекта и ошибка настройки останавливают расчёт
' с собственной причиной, не подменяясь NumFail.
Public Sub LimitSearchSetFailure(ByVal failureCode As ESolverFailureCode, ByVal reason As String)
    Dim meta As CResultMeta
    Set meta = New CResultMeta
    meta.SetSolverFailure failureCode, rkCrackFormation, reason, True
    mConverged = False
    mCrackFormed = False
    SetFormationResult meta.InternalStatus, meta.ResultCode, meta.ResultComment
End Sub

' Настройки общего UltimateStrain-цикла для трещинообразования.
Public Property Get LimitSearchUltimateMaxIterations() As Long
    LimitSearchUltimateMaxIterations = mSolverMaxIterations
End Property

' Ищет lambda_crc по предельной растягивающей деформации бетона общим
' UltimateStrain Newton на траектории Offset + lambda*Base. Сначала проверяет
' постоянную часть пути, затем пробует общий старт и, при численной неудаче,
' старт от полного НДС CrackInitiation без изменения физического критерия.
Private Function CalculateLambdaCrcByUltimateStrain(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double, _
        ByVal momentMxAtReference As Double, ByVal momentMyAtReference As Double, _
        ByVal referenceX As Double, ByVal referenceY As Double) As Boolean
    Dim validation As CSectionSolver
    Set validation = New CSectionSolver ' Общие настройки равновесия проверяются и перед прямым поиском по деформациям, без пробного решения НДС.
    validation.SolverMethod = mSolverMethod: validation.MaxIterations = mSolverMaxIterations
    validation.LoadSteps = mSolverLoadSteps: validation.SecantMaxRestarts = mSolverSecantMaxRestarts
    validation.ToleranceN = mSolverToleranceN: validation.ToleranceMx = mSolverToleranceMx
    validation.ToleranceMy = mSolverToleranceMy
    If Not validation.ValidateProblem(section, concreteMaterial, steelMaterial) Then
        CaptureFormationSolverFailure validation
        Exit Function
    End If
    AppendDiagnostic "UltimateStrain: начинаем прямой поиск точки образования трещины по eps_bt,ult; путь " & _
        CrackFormationPathDisplayName() & "."

    If TryMarkConstantPartFormationFallback(section, concreteMaterial, steelMaterial, _
            FormationLoadPath(targetN, momentMxAtReference, momentMyAtReference, referenceX, referenceY), 0#) Then
        CalculateLambdaCrcByUltimateStrain = True
        Exit Function
    End If
    If FormationSearchStoppedTerminally() Then Exit Function

    If TryUltimateStrainFormation(section, concreteMaterial, steelMaterial, Nothing, _
            targetN, momentMxAtReference, momentMyAtReference, referenceX, referenceY) Then
        CalculateLambdaCrcByUltimateStrain = True
        Exit Function
    End If
    If FormationSearchStoppedTerminally() Then Exit Function

    Dim firstStopReason As String
    firstStopReason = mStopReason
    AppendDiagnostic "UltimateStrain: быстрый старт не дал устойчивую точку образования трещины: " & firstStopReason
    AppendDiagnostic "UltimateStrain: пробуем дополнительный старт от полного НДС CrackInitiation."
    mStopReason = vbNullString
    mFormationInternalStatus = rsUnset
    mFormationResultCode = rcNone
    Dim formationStart As CSectionSolver
    mSearchExecuted = True
    Set formationStart = SolveState(section, concreteMaterial, steelMaterial, Nothing, targetN, targetMx, targetMy) ' Более дорогой старт от НДС полной нагрузки нужен только после неудачи быстрого начального приближения.
    If formationStart Is Nothing Then
        SetFormationResult rsInternalError, rcInternalError, "Не получен рабочий решатель стартового состояния трещинообразования."
        Exit Function
    End If
    If Not formationStart.Converged Then
        If mFormationInternalStatus = rsUnset Then SetFormationNumericalFailure firstStopReason
        Exit Function
    End If

    If TryUltimateStrainFormation(section, concreteMaterial, steelMaterial, formationStart, _
            targetN, momentMxAtReference, momentMyAtReference, referenceX, referenceY) Then
        AppendDiagnostic "UltimateStrain: дополнительный старт от полного НДС успешно нашел точку образования трещины."
        CalculateLambdaCrcByUltimateStrain = True
    ElseIf mFormationInternalStatus = rsUnset Then
        AppendDiagnostic "UltimateStrain: дополнительный старт от полного НДС также не дал точку образования трещины."
        SetFormationNumericalFailure firstStopReason
    End If
End Function

' Выполняет одну попытку UltimateStrain на выбранном пути нагрузки.
Private Function TryUltimateStrainFormation(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal startSolver As CSectionSolver, ByVal targetN As Double, _
        ByVal momentMxAtReference As Double, ByVal momentMyAtReference As Double, _
        ByVal referenceX As Double, ByVal referenceY As Double) As Boolean
    Dim loadPath As CLoadPathVector
    Set loadPath = FormationLoadPath(targetN, momentMxAtReference, momentMyAtReference, referenceX, referenceY)

    Dim search As CUltimateStrainSearch
    Set search = New CUltimateStrainSearch
    Dim problem As CCrackLimitSearchProblem
    Set problem = New CCrackLimitSearchProblem
    problem.Initialize Me
    TryUltimateStrainFormation = search.RunCrackFormationNewton(problem, section, _
        concreteMaterial, steelMaterial, loadPath, startSolver)
End Function

' Проверяет, нужно ли прекратить текущую попытку: подтверждено отсутствие трещины,
' получен физический отказ или найдена ошибка входа, настройки либо программы.
' UltimateStrain при этом не повторяется через LoadMultiplier; переход
' Auto к другому изменению нагрузки определяет общий координатор.
Private Function FormationSearchStoppedTerminally() As Boolean
    FormationSearchStoppedTerminally = (mConverged And Not mCrackFormed) Or _
        mFormationPathFallbackPsi1 Or _
        (mFormationInternalStatus = rsCheckFailed) Or _
        (mFormationInternalStatus = rsInvalidInput) Or _
        (mFormationInternalStatus = rsInvalidConfiguration) Or _
        (mFormationInternalStatus = rsInternalError)
End Function

' Готовит начальное поле деформаций для прямого поиска предела.
' Сначала использует явно переданное НДС соседней нагрузки. Без него
' пробует CStateGuessBuilder, затем геометрическую оценку.
Private Sub InitializeCrcLoadPathGuess(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal startSolver As CSectionSolver, ByVal targetN As Double, _
        ByVal targetMx As Double, ByVal targetMy As Double, _
        ByRef eps0 As Double, ByRef kx As Double, ByRef ky As Double)
    If Not startSolver Is Nothing Then
        eps0 = startSolver.Epsilon0
        kx = startSolver.KappaX
        ky = startSolver.KappaY
        Exit Sub
    End If
    Dim guessBuilder As CStateGuessBuilder
    Set guessBuilder = New CStateGuessBuilder
    If guessBuilder.BuildForDirectState(section, concreteMaterial, steelMaterial, _
            targetN, targetMx, targetMy, eps0, kx, ky) Then
        Dim guessSolver As CSectionSolver, residual As Double, limitState As String
        Set guessSolver = New CSectionSolver
        guessSolver.EvaluatePhysicalStrainPlane section, concreteMaterial, steelMaterial, eps0, kx, ky
        If FirstFormationLimitResidual(section, guessSolver, concreteMaterial, steelMaterial, residual, limitState) Then
            If residual > 0# Then guessBuilder.ScaleToPhysicalLimit section, residual + 1#, eps0, kx, ky ' Уменьшаем лишь масштаб начального поля до первого предела; принятую точку затем проверяет общий поиск.
        End If
        Exit Sub
    End If

    InitializeCrcStrainGuess section, startSolver, targetN, targetMx, targetMy, _
        mConcreteEbt2, eps0, kx, ky
End Sub

' Отдельно проверяет равновесие постоянной нагрузки при lambda около нуля.
' Если трещина уже есть, отдельное состояние для sigma_s,crc на этом пути
' не определяется; Auto может попробовать другой путь.
Private Function TryMarkConstantPartFormationFallback(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal loadPath As CLoadPathVector, ByVal lambdaValue As Double) As Boolean
    If lambdaValue > CRACK_ZERO_PATH_LAMBDA Then Exit Function
    If loadPath Is Nothing Then Exit Function

    Dim probeN As Double
    Dim probeMx As Double
    Dim probeMy As Double
    loadPath.Target 0#, probeN, probeMx, probeMy
    If IsZeroLoadProbe(probeN, probeMx, probeMy) Then
        If IsNonTensileForcePath(loadPath.NBase) Then
            FinishNoCrack "Путь " & CrackFormationPathDisplayName() & _
                " увеличивает только центральное сжатие и не создает растяжения для образования нормальной трещины."
            TryMarkConstantPartFormationFallback = True
        End If
        Exit Function
    End If

    Dim probeSolver As CSectionSolver
    mSearchExecuted = True
    Set probeSolver = SolveState(section, concreteMaterial, steelMaterial, Nothing, _
        probeN, probeMx, probeMy)
    If probeSolver Is Nothing Then Exit Function
    If Not probeSolver.Converged Then Exit Function

    Dim residual As Double
    If Not SolverFormationResidual(section, probeSolver, residual) Then Exit Function
    If FormationProbeBlockedByPhysicalLimit(section, probeSolver, concreteMaterial, steelMaterial, residual) Then Exit Function
    If residual >= 0# Then
        MarkFormationPathFallback "Постоянная часть пути " & CrackFormationPathDisplayName() & _
            " уже образует нормальную трещину. Отдельная точка ее образования на этом пути не определяется."
        TryMarkConstantPartFormationFallback = True
    ElseIf IsNonTensileForcePath(loadPath.NBase) Then
        FinishNoCrack "Путь " & CrackFormationPathDisplayName() & _
            " увеличивает только центральное сжатие, а постоянные моменты не образуют нормальную трещину. Критерий трещинообразования на этом пути не достигается."
        TryMarkConstantPartFormationFallback = True
    ElseIf loadPath.NBase = 0# And loadPath.MxBase = 0# And loadPath.MyBase = 0# Then
        SetFormationInvalidInput "Для пути " & CrackFormationPathDisplayName() & _
            " хотя бы одно отмеченное усилие сочетания должно быть ненулевым."
        TryMarkConstantPartFormationFallback = True
    End If
End Function

' Оценивает невязки для прямого UltimateStrain-поиска lambda_crc
' на общей линии нагрузки Offset + lambda*Base.
Private Function EvaluateCrcLoadPathResidual(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal loadPath As CLoadPathVector, ByVal eps0 As Double, ByVal kx As Double, ByVal ky As Double, _
        ByRef solver As CSectionSolver, ByRef rPath1 As Double, ByRef rPath2 As Double, _
        ByRef rLimit As Double, ByRef lambdaValue As Double, ByRef state As String, _
        Optional ByVal centeredPlane As Boolean = False, Optional ByVal reuseTrialSolver As Boolean = False) As Boolean
    On Error GoTo Failed
    If FormationSearchStoppedTerminally() Then Exit Function

    If Not reuseTrialSolver Or solver Is Nothing Then Set solver = New CSectionSolver
    mSolverCallCount = mSolverCallCount + 1
    If centeredPlane Then
        solver.EvaluatePhysicalCenterPlane section, concreteMaterial, steelMaterial, eps0, kx, ky
    Else
        solver.EvaluatePhysicalStrainPlane section, concreteMaterial, steelMaterial, eps0, kx, ky
    End If
    If solver.FailureCode <> sfcNone Then
        CaptureFormationSolverFailure solver
        Exit Function
    End If

    If mNumericalPathMath Is Nothing Then Set mNumericalPathMath = New CLoadPathMath
    mNumericalPathMath.PrepareNumericalPath section, loadPath, mSolverToleranceN, mSolverToleranceMx, mSolverToleranceMy
    mNumericalPathMath.BuildNumericalResiduals solver, lambdaValue, rPath1, rPath2

    Dim minConcreteStrain As Double
    Dim maxConcreteStrain As Double
    ConcreteStrainBounds solver, section, minConcreteStrain, maxConcreteStrain

    Dim epsBtUlt As Double
    epsBtUlt = ConcreteTensionUltimateStrain(minConcreteStrain, maxConcreteStrain)
    If epsBtUlt <= 0# Then
        SetFormationInvalidInput "InputError: не удалось определить eps_bt,ult для состояния образования трещины."
        Exit Function
    End If
    If Not FirstFormationLimitResidual(section, solver, concreteMaterial, steelMaterial, rLimit, state) Then Exit Function

    AppendDiagnostic "lambda_crc_path_iter=" & FormatNumberInvariant(lambdaValue) & _
        "; rPath1=" & FormatNumberInvariant(rPath1) & _
        "; rPath2=" & FormatNumberInvariant(rPath2) & _
        "; rLimit=" & FormatNumberInvariant(rLimit) & _
        "; eps_bt_ult=" & FormatNumberInvariant(epsBtUlt) & _
        "; Nint=" & FormatNumberInvariant(solver.Nint) & _
        "; Mxint=" & FormatNumberInvariant(solver.Mxint) & _
        "; Myint=" & FormatNumberInvariant(solver.Myint) & _
        "; eps0=" & FormatNumberInvariant(solver.Epsilon0) & _
        "; kx=" & FormatNumberInvariant(kx) & "; ky=" & FormatNumberInvariant(ky)
    EvaluateCrcLoadPathResidual = True
    Exit Function

Failed:
    Dim errorNumber As Long, description As String, failureCode As ESolverFailureCode
    errorNumber = Err.Number: description = Err.Description
    If FormationSearchStoppedTerminally() Then Exit Function
    AppendDiagnostic "formationResidualRuntimeError=" & CStr(errorNumber) & "; description=" & description
    If errorNumber = 6 Then failureCode = sfcNumericalFailure Else failureCode = sfcInternalError
    Select Case errorNumber
        Case 6
            description = "промежуточные числа вышли за допустимый диапазон при оценке плоскости деформаций."
        Case 91
            description = "не переданы обязательные данные траектории нагрузки."
    End Select
    LimitSearchSetFailure failureCode, _
        "Не удалось оценить плоскость деформаций при поиске образования трещины: " & description
End Function

' Получает НДС для найденного порога через CStateProvider или CStateSolutionRunner.
' Если подходящее состояние уже сохранено, возвращает его без нового решения равновесия.
Private Function BuildPreCrackState(ByVal section As CSectionModel, ByVal materialProvider As CMaterialModelProvider, _
        ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double) As Boolean
    If mPreCrackState Is Nothing Then
        Dim beforeSolver As CSectionSolver
        Dim formationN As Double
        Dim formationMx As Double
        Dim formationMy As Double
        FormationLoads formationN, formationMx, formationMy

        If Not mStateProvider Is Nothing Then
            Dim request As CStateRequest
            Set request = New CStateRequest
            request.Initialize sstPreCrackState, cpMcrc, mCrackInitiationSpec, _
                formationN, formationMx, formationMy, _
                materialProvider.DiagramExtensionEnabled, materialProvider.DiagramExtensionEnabled
            Set mPreCrackState = mStateProvider.GetOrSolve(request)
            If Not mStateProvider.LastRunner Is Nothing Then
                mSolverCallCount = mSolverCallCount + mStateProvider.LastRunner.SolverCallCount
                Set beforeSolver = mStateProvider.LastRunner.ResultSolver
            ElseIf Not mPreCrackState Is Nothing Then
                Set beforeSolver = mStateProvider.SolverSnapshot(mPreCrackState)
            End If
        Else
            Dim preConcreteMaterial As CMaterialDiagram
            Dim preSteelMaterial As CMaterialDiagram
            Set preConcreteMaterial = materialProvider.ConcreteMaterialForEquilibriumFromSpec(mCrackInitiationSpec)
            Set preSteelMaterial = materialProvider.SteelMaterialForEquilibriumFromSpec(mCrackInitiationSpec)
            Set beforeSolver = SolveState(section, preConcreteMaterial, preSteelMaterial, Nothing, _
                formationN, formationMx, formationMy, True)
            Set mPreCrackState = New CSectionStateResult
            Dim stateRunner As CStateSolutionRunner
            Set stateRunner = New CStateSolutionRunner
            mPreCrackState.InitializeFromSolver sstPreCrackState, cpMcrc, _
                mCrackInitiationSpec, beforeSolver, _
                stateRunner.StateUsesExtension(section, beforeSolver, preConcreteMaterial, preSteelMaterial), _
                stateRunner.StateWithinPhysicalRange(section, beforeSolver, preConcreteMaterial, preSteelMaterial)
        End If

        If Not AcceptFormationState(mPreCrackState, "До образования трещины") Then Exit Function
        If beforeSolver Is Nothing Then
            SetFormationResult rsInternalError, rcInternalError, "Состояние до образования трещины найдено, но его снимок недоступен для дальнейшего расчета."
            Exit Function
        End If
        Set mPreCrackSolver = beforeSolver
    End If
    If Not AcceptFormationState(mPreCrackState, "До образования трещины") Then Exit Function
    BuildPreCrackState = True
End Function

' Возвращает состояние после трещины для найденного lambda_crc.
' Предварительная проверка готовит его один раз, а расчёт ширины
' читает сохранённые напряжения без нового решения НДС.
Private Function EnsurePostCrackState(ByVal section As CSectionModel, ByVal materialProvider As CMaterialModelProvider, _
        ByVal startSolver As CSectionSolver, ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double) As Boolean
    If Not mPostCrackState Is Nothing Then
        EnsurePostCrackState = AcceptFormationState(mPostCrackState, "После образования трещины")
        Exit Function
    End If

    Dim effectiveStartSolver As CSectionSolver
    Set effectiveStartSolver = startSolver
    If effectiveStartSolver Is Nothing Then Set effectiveStartSolver = mPreCrackSolver

    Dim formationN As Double
    Dim formationMx As Double
    Dim formationMy As Double
    FormationLoads formationN, formationMx, formationMy
    If Not mStateProvider Is Nothing Then
        Dim request As CStateRequest
        Set request = New CStateRequest
        request.Initialize sstPostCrackState, cpCrackedNDS, mCrackedStateSpec, _
            formationN, formationMx, formationMy, _
            materialProvider.DiagramExtensionEnabled, materialProvider.DiagramExtensionEnabled
        Set mPostCrackState = mStateProvider.GetOrSolve(request, effectiveStartSolver)
        If Not mStateProvider.LastRunner Is Nothing Then
            mSolverCallCount = mSolverCallCount + mStateProvider.LastRunner.SolverCallCount
            Set mPostCrackSolver = mStateProvider.LastRunner.ResultSolver
        ElseIf Not mPostCrackState Is Nothing Then
            Set mPostCrackSolver = mStateProvider.SolverSnapshot(mPostCrackState)
        End If
    Else
        Dim postConcreteMaterial As CMaterialDiagram
        Dim postSteelMaterial As CMaterialDiagram
        Set postConcreteMaterial = materialProvider.ConcreteMaterialForEquilibriumFromSpec(mCrackedStateSpec)
        Set postSteelMaterial = materialProvider.SteelMaterialForEquilibriumFromSpec(mCrackedStateSpec)
        Set mPostCrackSolver = SolveState(section, postConcreteMaterial, postSteelMaterial, effectiveStartSolver, _
            formationN, formationMx, formationMy, True)
        Set mPostCrackState = New CSectionStateResult
        Dim stateRunner As CStateSolutionRunner
        Set stateRunner = New CStateSolutionRunner
        mPostCrackState.InitializeFromSolver sstPostCrackState, cpCrackedNDS, _
            mCrackedStateSpec, mPostCrackSolver, _
            stateRunner.StateUsesExtension(section, mPostCrackSolver, postConcreteMaterial, postSteelMaterial), _
            stateRunner.StateWithinPhysicalRange(section, mPostCrackSolver, postConcreteMaterial, postSteelMaterial)
    End If

    If Not AcceptFormationState(mPostCrackState, "После образования трещины") Then Exit Function

    EnsurePostCrackState = True
End Function

' Сохраняет фактическую причину неудачи состояния. Ошибка ввода, настройки,
' программы или физический отказ не подменяются численной несходимостью.
Private Function AcceptFormationState(ByVal state As CSectionStateResult, ByVal stageName As String) As Boolean
    If state Is Nothing Then
        mConverged = False
        If Not HasLimitPoint Then mCrackFormed = False
        SetFormationResult rsInternalError, rcInternalError, stageName & ": результат НДС отсутствует."
        Exit Function
    End If
    If Not state.Converged Or Not state.WithinPhysicalRange Then
        Dim meta As CResultMeta
        Set meta = state.ResultMeta
        mConverged = False
        If Not HasLimitPoint Then mCrackFormed = False
        SetFormationResult meta.InternalStatus, meta.ResultCode, stageName & ": " & meta.ResultComment, meta.SourceKeys
        Exit Function
    End If
    AcceptFormationState = True
End Function

' Сохраняет внутренние усилия, соответствующие уже найденной стадии
' трещинообразования. Дальше PreCrackState/PostCrackState решаются именно по ним,
' чтобы повторные вызовы не пересчитывали lambda и не масштабировали не ту
' часть нагрузки.
Private Sub StoreFormationLoad(ByVal nValue As Double, ByVal mxValue As Double, ByVal myValue As Double)
    mFormationLoadN = nValue
    mFormationLoadMx = mxValue
    mFormationLoadMy = myValue
    mFormationLoadDefined = True
End Sub

' Сохраняет внутренние усилия найденного НДС как точку выбранной зависимости нагрузки от lambda.
Private Sub StoreFormationLoadFromPath(ByVal loadPath As CLoadPathVector, ByVal lambdaValue As Double)
    Dim nValue As Double
    Dim mxValue As Double
    Dim myValue As Double
    loadPath.Target lambdaValue, nValue, mxValue, myValue
    StoreFormationLoad nValue, mxValue, myValue
End Sub

' Возвращает сохраненные усилия трещинообразования. Они должны быть
' определены в той же ветке, которая нашла lambda_crc.
Private Sub FormationLoads(ByRef nValue As Double, ByRef mxValue As Double, ByRef myValue As Double)
    If Not mFormationLoadDefined Then _
        Err.Raise vbObjectError + 3733, "CCrackFormationCalculator", "Внутренние усилия состояния образования трещины не сохранены."
    nValue = mFormationLoadN
    mxValue = mFormationLoadMx
    myValue = mFormationLoadMy
End Sub

' Возвращает зависимость усилий от lambda для текущего поиска. При программном
' запросе без строки сочетания учитывает переданную расчётную точку
' и использует те же правила постоянной и масштабируемой частей нагрузки.
Private Function FormationLoadPath(ByVal targetN As Double, _
        ByVal targetMomentMx As Double, ByVal targetMomentMy As Double, _
        ByVal referenceX As Double, ByVal referenceY As Double) As CLoadPathVector
    If Not mActiveSearchLoadPath Is Nothing Then
        Set FormationLoadPath = mActiveSearchLoadPath.Vector
        Exit Function
    End If
    Dim load As CSectionLoadState, descriptor As CLoadPathDescriptor
    Set load = New CSectionLoadState
    load.Initialize targetN, targetMomentMx, targetMomentMy, referenceX, referenceY
    Set descriptor = New CLoadPathDescriptor
    Dim pathKey As String, coordinator As CLimitSearchCoordinator, paths As Variant
    pathKey = mCrackFormationPath
    If pathKey = CRACK_PATH_AUTO Then
        Set coordinator = New CLimitSearchCoordinator
        paths = coordinator.LoadPathKeys(pathKey, load)
        pathKey = CStr(paths(LBound(paths)))
    End If
    descriptor.InitializeFromLoadState pathKey, load
    Set FormationLoadPath = descriptor.Vector
End Function

' Возвращает пользовательское имя пути для диагностики.
Private Function CrackFormationPathDisplayName() As String
    CrackFormationPathDisplayName = CrackFormationPathDisplayNameForKey(mCrackFormationPath)
End Function

' Возвращает имя фактически использованного пути. Для Auto это уже не Auto,
' а конкретный lambda-путь, на котором была принята стадия образования.
Private Function CrackFormationPathDisplayNameForKey(ByVal pathKey As String) As String
    Dim descriptor As CLoadPathDescriptor
    Set descriptor = New CLoadPathDescriptor
    CrackFormationPathDisplayNameForKey = descriptor.DisplayNameForKey(pathKey)
End Function

' Берет Rbt,ser, Eb, eps_bt0, eps_bt2 и Es из выбранных спецификаций
' поставщика материалов. Критерий трещинообразования использует те же
' параметры, по которым построены активные диаграммы его НДС.
Private Sub ApplyMaterialProviderProperties(ByVal materialProvider As CMaterialModelProvider)
    If Not mCrackInitiationSpec Is Nothing Then
        mConcreteRbtSer = materialProvider.ConcreteTensionResistanceFromSpec(mCrackInitiationSpec)
        mConcreteEb = materialProvider.ConcreteElasticModulusFromSpec(mCrackInitiationSpec)
        mConcreteEbt0 = materialProvider.ConcreteTensionEbt0FromSpec(mCrackInitiationSpec)
        mConcreteEbt2 = materialProvider.ConcreteTensionLimitFromSpec(mCrackInitiationSpec)
    Else
        mConcreteRbtSer = materialProvider.ConcreteTensionResistanceFromSpec(mCrackedStateSpec)
        mConcreteEb = materialProvider.ConcreteElasticModulusFromSpec(mCrackedStateSpec)
        mConcreteEbt0 = 0#
        mConcreteEbt2 = 0#
    End If
    mSteelEs = materialProvider.SteelElasticModulusFromSpec(mCrackedStateSpec)
End Sub

' Решает НДС одной нагрузки lambda общим CStateSolutionRunner.
' Использует пригодное сохранённое НДС как старт; при неудаче пробует самостоятельное
' начальное приближение. Возвращает невязку критерия трещины только после подтверждения
' равновесия.
Private Function ProbeLoadScalingFormation(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal loadPath As CLoadPathVector, ByVal startSolver As CSectionSolver, _
        ByVal lambdaValue As Double, ByRef solver As CSectionSolver, ByRef residual As Double, _
        ByRef limitState As String) As Boolean
    Dim probeN As Double
    Dim probeMx As Double
    Dim probeMy As Double
    loadPath.Target lambdaValue, probeN, probeMx, probeMy
    Dim effectiveStart As CSectionSolver
    Set effectiveStart = EffectiveLoadScalingWarmStart(startSolver) ' Нулевая плоскость не подавляет собственный старт решателя; ненулевое НДС соседней нагрузки помогает уточнять предел.
    If effectiveStart Is Nothing Then
        Set effectiveStart = LoadScalingProbeGuess(section, concreteMaterial, steelMaterial, _
            probeN, probeMx, probeMy)
    End If
    Set solver = SolveState(section, concreteMaterial, steelMaterial, effectiveStart, _
        probeN, probeMx, probeMy, True)
    If FormationSearchStoppedTerminally() Then Exit Function
    If Not solver Is Nothing Then
        If solver.Converged Then
            If Not FirstFormationLimitResidual(section, solver, concreteMaterial, steelMaterial, residual, limitState) Then Exit Function
            If lambdaValue = 1# And residual < 0# Then
                Dim runner As CStateSolutionRunner
                Set runner = New CStateSolutionRunner
                mCurrentLoadBelowFormationCriterion = runner.StateWithinPhysicalRange(section, solver, concreteMaterial, steelMaterial)
            End If
            AppendLoadScalingProbeDiagnostic lambdaValue, residual, True
            ProbeLoadScalingFormation = True
            Exit Function
        End If
    End If

    CaptureFormationSolverFailure solver ' Общий запуск НДС уже проверил самостоятельное начальное приближение и разрешённые старты с продолжением диаграмм. Повторять ту же нагрузку с теми же начальными полями здесь не требуется.
    AppendLoadScalingProbeDiagnostic lambdaValue, 0#, False
End Function

' Ищет ближайший деформационный предел на той же траектории: образование
' трещины, сжатие бетона либо предел арматуры. Это оценка реально вычисленной
' плоскости, не силовой прогноз. Другой предел не выдается за точку трещины.
Private Function FirstFormationLimitResidual(ByVal section As CSectionModel, _
        ByVal solver As CSectionSolver, ByVal concreteMaterial As CMaterialDiagram, _
        ByVal steelMaterial As CMaterialDiagram, ByRef residual As Double, ByRef limitState As String) As Boolean
    If solver Is Nothing Then Exit Function
    Dim minimum As Double, maximum As Double, tensionLimit As Double
    ConcreteStrainBounds solver, section, minimum, maximum
    tensionLimit = ConcreteTensionUltimateStrain(minimum, maximum)
    If tensionLimit <= 0# Then Exit Function
    Dim limits As CSectionStrainLimits
    Set limits = New CSectionStrainLimits
    limits.Configure concreteMaterial.PhysicalCompressionStrain, tensionLimit, _
        Abs(steelMaterial.PhysicalCompressionStrain), steelMaterial.PhysicalTensionStrain
    limits.Evaluate section, solver
    residual = limits.Utilization - 1#
    If limits.LimitState = "ConcreteTensionStrainLimit" Then
        limitState = "CrackFormationLimit"
    Else
        limitState = "OtherPhysicalLimit"
        If maximum / tensionLimit - 1# >= -CRACK_STRAIN_RATIO_TOLERANCE And _
                residual <= CRACK_STRAIN_RATIO_TOLERANCE Then limitState = "CrackFormationLimit"
    End If
    FirstFormationLimitResidual = True
End Function

' Принимает другой предел только после равновесия и физической проверки.
' Отсутствие трещины при lambda=1 подтверждается отдельным текущим НДС;
' предельная плоскость не сохраняется как PreCrackState или lambda_crc.
Private Function FinishAtOtherPhysicalLimit(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal loadPath As CLoadPathVector, ByVal lambdaValue As Double, ByVal solver As CSectionSolver) As Boolean
    Dim residual As Double, state As String, formationResidual As Double
    If Not FirstFormationLimitResidual(section, solver, concreteMaterial, steelMaterial, residual, state) Then Exit Function
    If state <> "OtherPhysicalLimit" Or Abs(residual) > CRACK_STRAIN_RATIO_TOLERANCE Then Exit Function
    If Not SolverFormationResidual(section, solver, formationResidual) Then Exit Function
    If formationResidual >= -CRACK_STRAIN_RATIO_TOLERANCE Then Exit Function
    Dim runner As CStateSolutionRunner
    Set runner = New CStateSolutionRunner
    If Not runner.StateWithinPhysicalRange(section, solver, concreteMaterial, steelMaterial) Then Exit Function

    AppendDiagnostic "formationOtherPhysicalLimit: lambda=" & FormatNumberInvariant(lambdaValue) & _
        "; formationResidual=" & FormatNumberInvariant(formationResidual)
    mFormationLoadDefined = False
    mLambdaCrc = 0#
    mCrackFormed = False
    If lambdaValue < 1# Then
        mConverged = False
        SetFormationResult rsCheckFailed, rcPhysicalLimitExceeded, _
            "При увеличении нагрузки другой физический предел бетона или арматуры достигнут " & _
            "до образования нормальной трещины и раньше заданной нагрузки, при lambda = " & FormatNumberInvariant(lambdaValue) & "."
        FinishAtOtherPhysicalLimit = True
        Exit Function
    End If
    If Not mCurrentLoadBelowFormationCriterion Then
        Dim current As CSectionSolver
        Set current = SolveState(section, concreteMaterial, steelMaterial, solver, _
            loadPath.TargetN(1#), loadPath.TargetMx(1#), loadPath.TargetMy(1#), True)
        If Not current Is Nothing Then
            If SolverFormationResidual(section, current, formationResidual) Then
                mCurrentLoadBelowFormationCriterion = formationResidual < 0# And _
                    runner.StateWithinPhysicalRange(section, current, concreteMaterial, steelMaterial)
            End If
        End If
    End If
    If Not mCurrentLoadBelowFormationCriterion Then
        If Not FormationSearchStoppedTerminally() Then SetFormationNumericalFailure _
            "Найден другой физический предел до образования трещины, но равновесие при заданной нагрузке не подтверждено."
        Exit Function
    End If
    mConverged = True
    SetFormationResult rsSuccessWithWarning, rcCrackNotFormed, _
        "При заданной нагрузке нормальная трещина не образуется: равновесие подтверждено в физических пределах. " & _
        "При увеличении нагрузки по пути " & CrackFormationPathDisplayName() & _
        " другой физический предел достигнут раньше образования трещины, при lambda = " & FormatNumberInvariant(lambdaValue) & _
        "; отдельная точка трещинообразования на этом пути не определяется."
    FinishAtOtherPhysicalLimit = True
End Function

' Записывает одну проверку нагрузки методом LoadMultiplier, в том числе
' после неудачи UltimateStrain. В отчёте указывает метод, поскольку
' здесь критерий проверяется обычным НДС по модели образования трещины.
Private Sub AppendLoadScalingProbeDiagnostic(ByVal lambdaValue As Double, _
        ByVal residual As Double, ByVal converged As Boolean)
    If converged Then
        AppendDiagnostic "lambda_crc_load_probe=" & FormatNumberInvariant(lambdaValue) & _
            "; residual=" & FormatNumberInvariant(residual) & _
            "; result=converged"
    Else
        AppendDiagnostic "lambda_crc_load_probe=" & FormatNumberInvariant(lambdaValue) & _
            "; result=failed"
    End If
End Sub

' Выбирает сохранённое НДС как начальное приближение только при ненулевом поле деформаций.
' Это исключает неудачный старт lambda*NMxy из полностью нулевого состояния при lambda = 0.
Private Function EffectiveLoadScalingWarmStart(ByVal startSolver As CSectionSolver) As CSectionSolver
    If startSolver Is Nothing Then Exit Function
    If Not startSolver.Converged Then Exit Function
    If Abs(startSolver.Epsilon0) <= NEAR_ZERO_STRAIN And _
            Abs(startSolver.KappaX) <= NEAR_ZERO_STRAIN And _
            Abs(startSolver.KappaY) <= NEAR_ZERO_STRAIN Then Exit Function
    Set EffectiveLoadScalingWarmStart = startSolver
End Function

' Задаёт начальные деформации для поиска равновесия при пробной нагрузке.
' Общий CStateGuessBuilder подбирает ненулевое начальное приближение.
' При увеличении N или всех усилий это позволяет начать расчёт заново,
' если на соседнем конце интервала равновесие не было найдено.
Private Function LoadScalingProbeGuess(ByVal section As CSectionModel, _
        ByVal concreteMaterial As CMaterialDiagram, ByVal steelMaterial As CMaterialDiagram, _
        ByVal probeN As Double, ByVal probeMx As Double, ByVal probeMy As Double) As CSectionSolver
    Dim momentTolerance As Double
    momentTolerance = MaxDouble(mSolverToleranceMx, mSolverToleranceMy)
    ' Большая компонента заведомо выходит из окрестности нулевого момента.
    ' В обычном диапазоне сохраняем исходный порядок вычисления нормы;
    ' масштабирование нужно только там, где сами квадраты непредставимы.
    If Abs(probeMx) <= momentTolerance And Abs(probeMy) <= momentTolerance Then
        Dim momentScale As Double
        momentScale = MaxDouble(Abs(probeMx), Abs(probeMy))
        If momentScale <= 1E+150 Then
            If Sqr(probeMx * probeMx + probeMy * probeMy) <= momentTolerance Then Exit Function
        Else
            If Sqr((probeMx / momentScale) ^ 2 + (probeMy / momentScale) ^ 2) <= _
                    momentTolerance / momentScale Then Exit Function
        End If
    End If

    Dim guessBuilder As CStateGuessBuilder
    Set guessBuilder = New CStateGuessBuilder

    Dim eps0 As Double
    Dim kx As Double
    Dim ky As Double
    If Not guessBuilder.BuildForDirectState(section, concreteMaterial, steelMaterial, _
            probeN, probeMx, probeMy, eps0, kx, ky) Then Exit Function

    Dim initialSolver As CSectionSolver
    Set initialSolver = New CSectionSolver
    initialSolver.SetInitialState eps0, kx, ky
    Set LoadScalingProbeGuess = initialSolver
End Function

' Возвращает безразмерную невязку образования трещины для уже решенного НДС:
' отрицательная - eps_bt,ult еще не достигнута, положительная - порог пройден.
Private Function SolverFormationResidual(ByVal section As CSectionModel, _
        ByVal solver As CSectionSolver, ByRef residual As Double) As Boolean
    If solver Is Nothing Then Exit Function
    If Not solver.Converged Then Exit Function

    Dim minConcreteStrain As Double
    Dim maxConcreteStrain As Double
    ConcreteStrainBounds solver, section, minConcreteStrain, maxConcreteStrain

    Dim epsBtUlt As Double
    epsBtUlt = ConcreteTensionUltimateStrain(minConcreteStrain, maxConcreteStrain)
    If epsBtUlt <= 0# Then Exit Function
    residual = maxConcreteStrain / epsBtUlt - 1#
    SolverFormationResidual = True
End Function

' Строит начальное НДС для определения образования трещины. Если текущее состояние
' содержит растяжение бетона, масштабирует его поле до eps_bt2.
' Иначе использует геометрическую оценку по направлению моментов Mx/My.
Private Sub InitializeCrcStrainGuess(ByVal section As CSectionModel, ByVal startSolver As CSectionSolver, _
        ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double, _
        ByVal epsBt2Guess As Double, ByRef eps0 As Double, ByRef kx As Double, ByRef ky As Double)
    If Not startSolver Is Nothing Then
        Dim maxTension As Double
        maxTension = MaxConcreteStrain(startSolver, section)
        If maxTension > NEAR_ZERO_STRAIN Then
            Dim strainScale As Double
            strainScale = epsBt2Guess / maxTension
            eps0 = startSolver.Epsilon0 * strainScale
            kx = startSolver.KappaX * strainScale
            ky = startSolver.KappaY * strainScale
            Exit Sub
        End If
    End If

    Dim area As Double
    Dim maxAbsX As Double
    Dim maxAbsY As Double
    Dim i As Long
    For i = 1 To section.ConcreteCount
        area = area + section.ConcreteArea(i)
        If Abs(section.ConcreteX(i)) > maxAbsX Then maxAbsX = Abs(section.ConcreteX(i))
        If Abs(section.ConcreteY(i)) > maxAbsY Then maxAbsY = Abs(section.ConcreteY(i))
    Next i
    For i = 1 To section.RebarCount
        area = area + section.RebarArea(i)
        If Abs(section.RebarX(i)) > maxAbsX Then maxAbsX = Abs(section.RebarX(i))
        If Abs(section.RebarY(i)) > maxAbsY Then maxAbsY = Abs(section.RebarY(i))
    Next i

    If area > 0# And mConcreteEb > 0# Then eps0 = targetN / (area * mConcreteEb)
    Dim momentNorm As Double
    momentNorm = Sqr(targetMx * targetMx + targetMy * targetMy)
    If momentNorm > 0# Then
        If maxAbsY > 0# Then kx = Sgn(targetMx) * epsBt2Guess / maxAbsY * Abs(targetMx) / momentNorm
        If maxAbsX > 0# Then ky = Sgn(targetMy) * epsBt2Guess / maxAbsX * Abs(targetMy) / momentNorm
    Else
        eps0 = epsBt2Guess
    End If
    If Abs(kx) <= NEAR_ZERO_STRAIN And Abs(ky) <= NEAR_ZERO_STRAIN And maxAbsY > 0# Then kx = epsBt2Guess / maxAbsY
End Sub

' Записывает машинный результат этапа образования трещины. StopReason остается
' только пользовательским комментарием и больше не используется для классификации.
Private Sub SetFormationResult(ByVal internalStatus As EResultInternalStatus, _
        ByVal resultCode As EResultCode, ByVal reason As String, Optional ByVal sourceKeys As String = vbNullString)
    mFormationInternalStatus = internalStatus
    mFormationResultCode = resultCode
    mStopReason = UserStopReason(reason)
    mFailureSettingKeys = sourceKeys
End Sub

' Помечает успешное нахождение точки образования нормальной трещины.
Private Sub SetFormationSuccess(ByVal reason As String)
    If mFormationInternalStatus = rsSuccessWithWarning Then
        SetFormationResult rsSuccessWithWarning, rcCheckPassed, mStopReason & " " & reason
    Else
        SetFormationResult rsSuccess, rcCheckPassed, reason
    End If
End Sub

' Сохраняет ошибку пользовательских данных или отсутствующих обязательных данных проверки
' трещин.
Private Sub SetFormationInvalidInput(ByVal reason As String)
    mConverged = False
    mCrackFormed = False
    SetFormationResult rsInvalidInput, rcInvalidInput, reason
End Sub

' Помечает именно численную неудачу поиска состояния/предела.
Private Sub SetFormationNumericalFailure(ByVal reason As String)
    If mFormationInternalStatus = rsCheckFailed Or mFormationInternalStatus = rsInvalidInput Or _
            mFormationInternalStatus = rsInvalidConfiguration Or mFormationInternalStatus = rsInternalError Then Exit Sub ' Численная неудача новой пробы не подменяет подтверждённый физический отказ или ошибку данных на этом пути.
    If mFormationInternalStatus = rsNumericalFailure And mFormationResultCode = rcSingularTangent Then
        AppendDiagnostic reason
        Exit Sub
    End If
    mConverged = False
    mCrackFormed = False
    SetFormationResult rsNumericalFailure, rcNumericalFailure, reason
End Sub

' Проба за другим физическим пределом не является допустимой стороной скобки.
' Если на этом же пути lambda=1 уже имеет допустимое равновесие ниже критерия,
' отказ большей нагрузки не отменяет отсутствие трещины в текущем сочетании.
' Без такого доказательства сохраняется физический отказ поиска, а не NumFail.
Private Function FormationProbeBlockedByPhysicalLimit(ByVal section As CSectionModel, _
        ByVal solver As CSectionSolver, ByVal concreteMaterial As CMaterialDiagram, _
        ByVal steelMaterial As CMaterialDiagram, ByVal residual As Double, _
        Optional ByVal lambdaValue As Double = -1#) As Boolean
    If solver Is Nothing Then Exit Function
    If Not solver.Converged Then Exit Function
    If residual >= 0# Then Exit Function
    Dim runner As CStateSolutionRunner
    Set runner = New CStateSolutionRunner
    If runner.StateWithinPhysicalRange(section, solver, concreteMaterial, steelMaterial) Then
        If lambdaValue = 1# Then mCurrentLoadBelowFormationCriterion = True
        Exit Function
    End If
    AppendDiagnostic "formationPhysicalProbe: lambda=" & FormatNumberInvariant(lambdaValue) & _
        "; concreteMin=" & FormatNumberInvariant(solver.MinConcreteStrain) & _
        "; concreteMax=" & FormatNumberInvariant(solver.MaxConcreteStrain) & _
        "; concretePhysicalMin=" & FormatNumberInvariant(concreteMaterial.PhysicalCompressionStrain) & _
        "; concretePhysicalMax=" & FormatNumberInvariant(concreteMaterial.PhysicalTensionStrain) & _
        "; steelMin=" & FormatNumberInvariant(solver.MinSteelStrain) & _
        "; steelMax=" & FormatNumberInvariant(solver.MaxSteelStrain) & _
        "; steelPhysicalMin=" & FormatNumberInvariant(steelMaterial.PhysicalCompressionStrain) & _
        "; steelPhysicalMax=" & FormatNumberInvariant(steelMaterial.PhysicalTensionStrain)
    mCrackFormed = False
    If lambdaValue > 1# And mCurrentLoadBelowFormationCriterion Then
        mConverged = True
        SetFormationResult rsSuccessWithWarning, rcCrackNotFormed, _
            "При заданной нагрузке нормальная трещина не образуется: равновесие найдено в физических пределах, " & _
            "предельная растягивающая деформация бетона не достигнута. При увеличении нагрузки по пути " & _
            CrackFormationPathDisplayName() & " другой физический предел достигнут раньше образования трещины; " & _
            "точка трещинообразования на этом пути не определена."
    Else
        mConverged = False
        SetFormationResult rsCheckFailed, rcPhysicalLimitExceeded, _
            "При поиске образования трещины физический предел бетона или арматуры достигнут раньше порога трещинообразования."
    End If
    FormationProbeBlockedByPhysicalLimit = True
End Function

' Готовит короткий пользовательский комментарий из внутренней причины.
' Машинная классификация уже сохранена в InternalStatus/ResultCode, поэтому
' технические префиксы NumericalFailure/InputError на лист выводить не нужно.
Private Function UserStopReason(ByVal reason As String) As String
    UserStopReason = Trim$(reason)
    If Len(UserStopReason) = 0 Then Exit Function

    UserStopReason = Replace$(UserStopReason, "NumericalFailure:", vbNullString, 1, 1, vbTextCompare)
    UserStopReason = Replace$(UserStopReason, "InputError:", vbNullString, 1, 1, vbTextCompare)
    UserStopReason = Replace$(UserStopReason, "lambda_crc", "lambda трещинообразования", 1, -1, vbTextCompare)
    UserStopReason = Replace$(UserStopReason, "eps_bt,ult", "предельная растягивающая деформация бетона", 1, -1, vbTextCompare)
    UserStopReason = Trim$(UserStopReason)
    Do While InStr(1, UserStopReason, "..", vbBinaryCompare) > 0
        UserStopReason = Replace$(UserStopReason, "..", ".")
    Loop
End Function

' Сохраняет подтвержденную недостижимость критерия трещинообразования
' на выбранной траектории. Это корректный физический исход как для Auto,
' так и для явно заданного пути, а не отказ текущего сочетания или NumFail.
' Найденный порог за текущей нагрузкой обрабатывается отдельно.
Private Sub FinishNoCrack(ByVal reason As String)
    mConverged = True
    mCrackFormed = False
    mStopReason = reason
    SetFormationResult rsSuccess, rcCriterionNotReached, reason
    AppendDiagnostic reason
End Sub

' Завершает именно этап проверки образования трещины как корректный результат
' "порог найден, но текущая нагрузка его еще не достигла". В отличие от общего
' FinishNoCrack здесь сохраняется успех нахождения порога. Критерий достигнут
' на выбранном пути, но текущий LC до него еще не дошел; это не доказанная
' недостижимость критерия. PostCrackState для текущей ширины не требуется.
Private Sub FinishFormationNotReached(ByVal reason As String)
    mConverged = True
    mCrackFormed = False
    SetFormationResult rsSuccess, rcCheckPassed, reason
    AppendDiagnostic reason
End Sub

' Сохраняет физический отказ постоянной части выбранной траектории.
' Положительной точки образования на ней нет; Auto может попробовать другой
' путь, а фиксированный путь возвращает BaseFail без фиктивных Pre/Post.
Private Sub MarkFormationPathFallback(ByVal reason As String)
    mLambdaCrc = 0#
    mFormationPathFallbackPsi1 = True
    mConverged = False
    mCrackFormed = False
    SetFormationResult rsCheckFailed, rcInitialStateBeyondLimit, reason
    AppendDiagnostic reason
End Sub

' Проверяет осевой путь, не увеличивающий растягивающее действие.
' Эксцентрическая N сюда не попадает: ее масштабируемый момент может вызвать
' трещину, поэтому такой путь обязан пройти обычный поиск равновесия.
Private Function IsNonTensileForcePath(ByVal targetN As Double) As Boolean
    If targetN >= 0# Then Exit Function
    If mActiveSearchLoadPath Is Nothing Then
        IsNonTensileForcePath = (mCrackFormationPath = CRACK_PATH_N)
    Else
        If Not mActiveSearchLoadPath.ScalesN Then Exit Function
        IsNonTensileForcePath = _
            Abs(mActiveSearchLoadPath.MxBase - targetN * mSearchReferenceY) <= MaxDouble(mSolverToleranceMx, 1#) And _
            Abs(mActiveSearchLoadPath.MyBase - targetN * mSearchReferenceX) <= MaxDouble(mSolverToleranceMy, 1#)
    End If
End Function

' Решает состояния до и после трещины общим CStateSolutionRunner
' с теми же правилами начального приближения, настройками и диагностикой,
' что применяются для прочности и текущего НДС с трещинами.
Private Function SolveState(ByVal section As CSectionModel, ByVal concreteMaterial As CMaterialDiagram, _
        ByVal steelMaterial As CMaterialDiagram, ByVal startSolver As CSectionSolver, _
        ByVal targetN As Double, ByVal targetMx As Double, ByVal targetMy As Double, _
        Optional ByVal allowRetryStarts As Boolean = False) As CSectionSolver
    Dim runner As CStateSolutionRunner
    Set runner = New CStateSolutionRunner
    ConfigureStateRunner runner
    If startSolver Is Nothing Then
        runner.Solve section, concreteMaterial, steelMaterial, targetN, targetMx, targetMy, allowRetryStarts
    Else
        runner.SolveWithInitialSolver section, concreteMaterial, steelMaterial, _
            targetN, targetMx, targetMy, startSolver, allowRetryStarts
    End If
    mSolverCallCount = mSolverCallCount + runner.SolverCallCount
    If Len(runner.DiagnosticLog) > 0 Then AppendDiagnostic runner.DiagnosticLog
    Set SolveState = runner.ResultSolver
    If runner.ResultSolver Is Nothing Then
        CaptureFormationSolverFailure Nothing
    Else
        Select Case runner.ResultSolver.FailureCode
            Case sfcInvalidInput, sfcInvalidConfiguration, sfcInternalError
                CaptureFormationSolverFailure runner.ResultSolver
        End Select
    End If
End Function

' Сохраняет код причины неудачной пробы НДС. После исчерпания стартов
' различает вырожденную касательную матрицу и другие причины. Ошибки,
' при которых продолжение недопустимо, записывает сразу без замены общим сообщением поиска.
Private Sub CaptureFormationSolverFailure(ByVal solver As CSectionSolver)
    mConverged = False
    mCrackFormed = False
    If solver Is Nothing Then
        SetFormationResult rsInternalError, rcSolverDidNotReturnState, "Поиск трещинообразования не получил результат решателя НДС."
        Exit Sub
    End If
    Dim meta As CResultMeta
    Set meta = New CResultMeta
    meta.SetSolverFailure solver.FailureCode, rkCrackFormation, solver.StopReason, (solver.Iterations > 0), solver.FailureSettingKeys
    SetFormationResult meta.InternalStatus, meta.ResultCode, meta.ResultComment, meta.SourceKeys
End Sub

' Передаёт настройки решения НДС для трещин общему CStateSolutionRunner.
Private Sub ConfigureStateRunner(ByVal runner As CStateSolutionRunner)
    runner.LoadSteps = mSolverLoadSteps
    runner.MaxIterations = mSolverMaxIterations
    runner.ToleranceN = mSolverToleranceN
    runner.ToleranceMx = mSolverToleranceMx
    runner.ToleranceMy = mSolverToleranceMy
    runner.SolverMethod = mSolverMethod
    runner.SecantMaxRestarts = mSolverSecantMaxRestarts
    runner.DiagnosticsEnabled = mDiagnosticsEnabled
End Sub

' Проверяет центральное растяжение по моментам относительно центра приведённого сечения.
' Эксцентриситет нагрузки и фильтр малых моментов учитывает CSectionLoadState.
' Выбор этой проверки зависит от заданных усилий и расчётной точки,
' а не от кривизн начального приближения или найденного НДС.
Private Function IsCentralTensionPath(ByVal pathKey As String, ByVal loads As CSectionLoadState, _
        ByVal centralReferenceX As Double, ByVal centralReferenceY As Double) As Boolean
    If Not loads.IsCentralTensionAbout(centralReferenceX, centralReferenceY, NEAR_ZERO_FORCE, _
            MaxDouble(mSolverToleranceMx, 1#), MaxDouble(mSolverToleranceMy, 1#)) Then Exit Function
    Dim descriptor As New CLoadPathDescriptor, path As CLoadPathVector
    descriptor.InitializeFromLoadState pathKey, loads
    If Not descriptor.ScalesN Then Exit Function
    Set path = descriptor.SpatialVectorAboutPoint(loads, centralReferenceX, centralReferenceY)
    IsCentralTensionPath = Abs(path.MxOffset) <= MaxDouble(mSolverToleranceMx, 1#) And _
        Abs(path.MyOffset) <= MaxDouble(mSolverToleranceMy, 1#) And _
        Abs(path.MxBase) <= MaxDouble(mSolverToleranceMx, 1#) And Abs(path.MyBase) <= MaxDouble(mSolverToleranceMy, 1#)
End Function

' Возвращает N в найденной общей N+M точке трещинообразования. Для пути
' lambda*Mxy это просто текущая N, а для lambda*N/lambda*NMxy - масштабированная
' продольная сила на пороге.
Private Function FormationNValue() As Double
    If Not mFormationLoadDefined Then Exit Function
    FormationNValue = mFormationLoadN
End Function

' Возвращает модуль моментного вектора в найденной общей N+M точке
' трещинообразования относительно расчетного центра трещин.
Private Function CrackMomentFromFormationLoad(ByVal referenceX As Double, ByVal referenceY As Double) As Double
    If Not mFormationLoadDefined Then Exit Function

    Dim mxRef As Double
    Dim myRef As Double
    mxRef = mFormationLoadMx - mFormationLoadN * referenceY
    myRef = mFormationLoadMy - mFormationLoadN * referenceX
    CrackMomentFromFormationLoad = Sqr(mxRef * mxRef + myRef * myRef)
End Function

' Возвращает усилие образования трещины при истинном центральном растяжении.
' Ared считаем через общий калькулятор приведенного сечения, чтобы ветка
' трещин использовала ту же модель Ab + (Es/Eb - 1)As, что устойчивость,
' свойства Results и остальные проверки, работающие с приведенной геометрией.
Private Function CentralTensionCrackForce(ByVal section As CSectionModel) As Double
    If mConcreteEb <= 0# Or mSteelEs <= 0# Then Exit Function

    Dim props As CSectionPropertiesCalculator
    Set props = New CSectionPropertiesCalculator
    props.CalculateTransformedByModuli section, mConcreteEb, mSteelEs
    mAred = props.Area
    CentralTensionCrackForce = mAred * mConcreteRbtSer
End Function

' Максимальная растягивающая деформация бетонных КЭ по сохраненной плоскости.
Private Function MaxConcreteStrain(ByVal solver As CSectionSolver, ByVal section As CSectionModel) As Double
    Dim minimum As Double, maximum As Double
    If solver.TryGetConcreteStrainBounds(section, minimum, maximum) Then
        MaxConcreteStrain = MaxDouble(0#, maximum)
        Exit Function
    End If
    Dim i As Long
    For i = 1 To section.ConcreteCount
        MaxConcreteStrain = MaxDouble(MaxConcreteStrain, ConcreteStrain(solver, section, i))
    Next i
End Function

' Деформация бетонного КЭ.
Private Function ConcreteStrain(ByVal solver As CSectionSolver, ByVal section As CSectionModel, ByVal index As Long) As Double
    ConcreteStrain = solver.StrainAt(section.ConcreteX(index), section.ConcreteY(index))
End Function

' Определяет минимальную и максимальную деформацию бетонных КЭ для пробной
' плоскости образования трещины. Эти две величины нужны, чтобы отличить
' двузначную эпюру от однозначно растянутой и выбрать нормативный eps_bt,ult
' по СП 63 п. 8.1.30.
Private Sub ConcreteStrainBounds(ByVal solver As CSectionSolver, ByVal section As CSectionModel, _
        ByRef minStrain As Double, ByRef maxStrain As Double)
    If solver.TryGetConcreteStrainBounds(section, minStrain, maxStrain) Then Exit Sub
    Dim i As Long
    For i = 1 To section.ConcreteCount
        Dim strain As Double
        strain = ConcreteStrain(solver, section, i)
        If i = 1 Then
            minStrain = strain
            maxStrain = strain
        Else
            If strain < minStrain Then minStrain = strain
            If strain > maxStrain Then maxStrain = strain
        End If
    Next i
End Sub

' Возвращает eps_bt,ult для критерия образования трещины по СП 63 п. 8.1.30.
' При двузначной эпюре используется eps_bt2. При однозначном растяжении с
' ненулевой кривизной применяется формула (8.54):
' eps_bt,ult = eps_bt2 - (eps_bt2 - eps_bt0) * eps1 / eps2.
' Истинное центральное растяжение сюда не попадает: для него выше работает
' отдельная ветка Ncrc по п. 8.2.13.
Private Function ConcreteTensionUltimateStrain(ByVal minStrain As Double, ByVal maxStrain As Double) As Double
    If mConcreteEbt2 <= 0# Then Exit Function

    If maxStrain <= NEAR_ZERO_STRAIN Then
        ConcreteTensionUltimateStrain = mConcreteEbt2
        Exit Function
    End If

    If minStrain <= NEAR_ZERO_STRAIN Then
        ConcreteTensionUltimateStrain = mConcreteEbt2
        Exit Function
    End If

    Dim ratio As Double
    ratio = minStrain / maxStrain
    If ratio < 0# Then ratio = 0#
    If ratio > 1# Then ratio = 1#
    ConcreteTensionUltimateStrain = mConcreteEbt2 - (mConcreteEbt2 - mConcreteEbt0) * ratio
End Function

' Определяет знак продольной силы через общий объект нагрузки.
' Центральное растяжение и phi3 используют те же правила точки приложения
' и малых моментов, что прочность, несущая способность и устойчивость.
Private Function IsTensionLoad(ByVal loadStateForClassification As CSectionLoadState) As Boolean
    IsTensionLoad = loadStateForClassification.IsTension(NEAR_ZERO_FORCE)
End Function

' Читает LoadPath сочетания теми же правилами, что несущая способность.
' Пустое значение означает Auto; отдельного пути трещин в Config нет.
Private Function NormalizeCrackFormationPath(ByVal rawPath As String, ByVal loadState As CSectionLoadState) As String
    Dim descriptor As CLoadPathDescriptor
    Set descriptor = New CLoadPathDescriptor
    NormalizeCrackFormationPath = descriptor.NormalCrackKey(rawPath, loadState)
    If Len(NormalizeCrackFormationPath) = 0 Then Err.Raise vbObjectError + 3734, "CCrackFormationCalculator", _
        "В таблице сочетаний исправьте LoadPath. " & descriptor.LoadPathChoices
End Function

' Проверяет выбор стратегии образования трещины: Auto, UltimateStrain или LoadMultiplier.
' Все вызовы принимают одни и те же допустимые написания; при чтении из Config
' ошибка дополняется адресом, не меняя способ поиска.
Public Function NormalizeCrackFormationSolutionStrategy(ByVal rawStrategy As String, _
        Optional ByVal settings As CSystemSettingsReader = Nothing) As String
    Select Case LCase$(Trim$(rawStrategy))
        Case vbNullString, "auto"
            NormalizeCrackFormationSolutionStrategy = STRATEGY_AUTO
        Case "ultimatestrain", "strain", "direct"
            NormalizeCrackFormationSolutionStrategy = STRATEGY_ULTIMATE_STRAIN
        Case "loadmultiplier", "multiplier", "lambda"
            NormalizeCrackFormationSolutionStrategy = STRATEGY_LOAD_MULTIPLIER
        Case Else
            Dim message As String
            message = "На листе Config в строке SLS.Crack.InitiationSolutionStrategy выберите Auto, UltimateStrain или LoadMultiplier."
            If Not settings Is Nothing Then message = settings.InputErrorMessage("SLS.Crack.InitiationSolutionStrategy", _
                "Неизвестная стратегия: """ & rawStrategy & """.", "Выберите Auto, UltimateStrain или LoadMultiplier.")
            Err.Raise vbObjectError + 3735, "CCrackFormationCalculator", message
    End Select
End Function

' Сбрасывает только данные одной попытки поиска точки образования трещины. Диагностический
' журнал и выбранные материальные модели сохраняются, чтобы Auto мог показать
' всю цепочку переключения путей.
Private Sub ClearFormationAttemptState()
    mConverged = False
    mCurrentLoadBelowFormationCriterion = False
    mStopReason = vbNullString
    mCrackFormed = False
    mFormationInternalStatus = rsUnset
    mFormationResultCode = rcNone
    mLambdaCrc = 0#
    mNcrc = 0#
    mFormationNcrc = 0#
    mMcrc = 0#
    Set mPreCrackState = Nothing
    Set mPreCrackSolver = Nothing
    Set mPostCrackState = Nothing
    Set mPostCrackSolver = Nothing
    mFormationLoadDefined = False
    mFormationLoadN = 0#
    mFormationLoadMx = 0#
    mFormationLoadMy = 0#
    mFormationPathFallbackPsi1 = False
    mResolvedCrackFormationPath = vbNullString
    mFormationSolutionMethod = vbNullString
End Sub

' Добавляет строку в диагностический журнал.
Private Sub AppendDiagnostic(ByVal text As String)
    If Not mDiagnosticsEnabled Then Exit Sub
    If mDiagnosticCount = mDiagnosticCapacity Then
        If mDiagnosticCapacity = 0 Then
            mDiagnosticCapacity = 256
        Else
            mDiagnosticCapacity = mDiagnosticCapacity * 2
        End If
        ReDim Preserve mDiagnosticLines(0 To mDiagnosticCapacity - 1)
    End If
    mDiagnosticLines(mDiagnosticCount) = text & vbCrLf
    mDiagnosticCount = mDiagnosticCount + 1
    mDiagnosticDirty = True
End Sub

' Форматирует числа диагностического журнала через точку.
Private Function FormatNumberInvariant(ByVal value As Double) As String
    FormatNumberInvariant = Replace$(Format$(value, "0.############"), ",", ".")
End Function

' Утилитарный максимум без WorksheetFunction в расчетном ядре трещин.
Private Function MaxDouble(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxDouble = a Else MaxDouble = b
End Function

' --------------------------------------------------------------------------
' Свойства результатов
' --------------------------------------------------------------------------
' Сохраняет причину завершения и подтверждённое НДС в общем результате поиска.
' Факт численного поиска указывается отдельно: аналитическая Ncrc может
' дать состояния до и после трещины без подбора lambda. После создания
' результат не обращается к временным полям расчёта образования трещины.
Public Function BuildSearchSnapshot(ByVal requestedStrategy As String) As CLimitSearchResult
    Dim meta As CResultMeta
    Set meta = ResultMeta
    Dim nValue As Double, mxValue As Double, myValue As Double
    If HasLimitPoint Then PointLoads nValue, mxValue, myValue
    Dim result As CLimitSearchResult
    Set result = New CLimitSearchResult
    result.Initialize meta, requestedStrategy, mFormationSolutionMethod, HasLimitPoint, _
        mLambdaCrc, nValue, mxValue, myValue, mPreCrackState, vbNullString, DiagnosticLog, _
        vbNullString, mSearchExecuted
    Set BuildSearchSnapshot = result
End Function

' Возвращает сохранённые после Calculate значения для записи и тестов
' без повторного расчёта или обращения к решателю.

Public Property Get Converged() As Boolean
    Converged = mConverged
End Property

' Возвращает краткую причину завершения: трещина найдена, не образована или равновесие не
' получено.
Public Property Get StopReason() As String
    StopReason = mStopReason
End Property

' Машинный статус этапа образования нормальной трещины.
Public Property Get CrackFormationInternalStatus() As EResultInternalStatus
    CrackFormationInternalStatus = mFormationInternalStatus
End Property

' Отличает выбранную Auto-стратегию от фактически выполненного метода поиска.
Public Property Get FormationSolutionMethod() As String
    FormationSolutionMethod = mFormationSolutionMethod
End Property

' Машинный код причины результата образования нормальной трещины.
Public Property Get CrackFormationResultCode() As EResultCode
    CrackFormationResultCode = mFormationResultCode
End Property

' True, если по выбранной ветке расчета трещина считается образованной.
Public Property Get CrackFormed() As Boolean
    CrackFormed = mCrackFormed
End Property

' Журнал собирается при чтении, без копирования всего текста каждой пробы.
Public Property Get DiagnosticLog() As String
    If mDiagnosticDirty Then
        mDiagnosticLog = Join(mDiagnosticLines, vbNullString)
        mDiagnosticDirty = False
    End If
    DiagnosticLog = mDiagnosticLog
End Property

' Возвращает число внутренних запусков и оценок НДС этой проверки трещин.
' Используется в общей диагностике, включая служебные решения при поиске Ncrc/Mcrc.
Public Property Get SolverCallCount() As Long
    SolverCallCount = mSolverCallCount
End Property

' Возвращает плоскую проекцию запрошенного пути после расчёта.
' До расчёта возвращает заданный путь.
Public Property Get CrackFormationPath() As String
    If Len(mRequestedLoadPath) > 0 Then
        CrackFormationPath = CrackFormationPathDisplayNameForKey(mRequestedLoadPath)
    Else
        CrackFormationPath = CrackFormationPathDisplayName()
    End If
End Property

' Возвращает обозначение фактически выбранного load path для таблицы трещин.
' Пустая строка означает, что путь еще не принят; это не имя численного метода.
Public Property Get CrackFormationMethod() As String
    If Len(mResolvedCrackFormationPath) > 0 Then
        CrackFormationMethod = CrackFormationPathDisplayNameForKey(mResolvedCrackFormationPath)
    Else
        CrackFormationMethod = vbNullString
    End If
End Property

' Auto, UltimateStrain или LoadMultiplier для поиска стадии образования трещины.
Public Property Get CrackFormationSolutionStrategy() As String
    CrackFormationSolutionStrategy = mCrackFormationSolutionStrategy
End Property

' Множитель нагрузки на пороге трещины: eps_bt,ult для общей ветки или Ncrc/N для центрального
' растяжения.
Public Property Get LambdaCrc() As Double
    LambdaCrc = mLambdaCrc
End Property

' Усилие образования трещины для ветки истинного центрального растяжения, Н.
Public Property Get Ncrc() As Double
    Ncrc = mNcrc
End Property

' Продольная сила в общей N+M ветке на найденной стадии образования трещины, Н.
Public Property Get FormationNcrc() As Double
    FormationNcrc = mFormationNcrc
End Property

' Модуль изгибающего момента на стадии образования трещины, Н*мм.
Public Property Get Mcrc() As Double
    Mcrc = mMcrc
End Property

' Площадь приведенного сечения для Ncrc при центральном растяжении, мм2.
Public Property Get Ared() As Double
    Ared = mAred
End Property

' Rbt,ser для центральной ветки Ncrc и модели образования трещины, МПа.
Public Property Get RbtSer() As Double
    RbtSer = mConcreteRbtSer
End Property

' True, если сработала отдельная ветка центрального растяжения.
Public Property Get CentralTensionBranch() As Boolean
    CentralTensionBranch = mCentralTensionBranch
End Property

' Возвращает состояние на пороге образования трещины с работающим растянутым бетоном.
Public Property Get PreCrackState() As CSectionStateResult
    Set PreCrackState = mPreCrackState
End Property

' Возвращает состояние на том же уровне нагрузки сразу после выключения растянутого бетона.
Public Property Get PostCrackState() As CSectionStateResult
    Set PostCrackState = mPostCrackState
End Property

' Подключает общий CStateProvider для конечных расчётных состояний.
' Без него класс может работать самостоятельно через собственный CStateSolutionRunner.
Public Property Set StateProvider(ByVal value As CStateProvider)
    Set mStateProvider = value
End Property

' Запоминает LoadPath сочетания. Его плоская проекция зависит от нагрузки расчёта.
Public Property Let CrackFormationPath(ByVal value As String)
    mCrackFormationPath = value
    mRequestedLoadPath = vbNullString
End Property

' Auto, UltimateStrain или LoadMultiplier для поиска стадии образования трещины.
Public Property Let CrackFormationSolutionStrategy(ByVal value As String)
    mCrackFormationSolutionStrategy = value
End Property

' Допуск интервала общего LoadMultiplier-поиска образования трещины.
Public Property Get LambdaTolerance() As Double
    LambdaTolerance = mLambdaTolerance
End Property

' Допуск интервала общего LoadMultiplier-поиска образования трещины.
Public Property Let LambdaTolerance(ByVal value As Double)
    mLambdaTolerance = value
End Property

' Newton или Secant для внутренних прямых расчетов состояния сечения.
Public Property Let SolverMethod(ByVal value As String)
    mSolverMethod = value
End Property

' Число ступеней приложения нагрузки во внутреннем CSectionSolver.
Public Property Let SolverLoadSteps(ByVal value As Long)
    mSolverLoadSteps = value
End Property

' Максимум итераций на ступень для внутренних solve.
Public Property Let SolverMaxIterations(ByVal value As Long)
    mSolverMaxIterations = value
End Property

' Допуск равновесия по N, Н.
Public Property Let SolverToleranceN(ByVal value As Double)
    mSolverToleranceN = value
End Property

' Допуск равновесия по Mx, Н*мм.
Public Property Let SolverToleranceMx(ByVal value As Double)
    mSolverToleranceMx = value
End Property

' Допуск равновесия по My, Н*мм.
Public Property Let SolverToleranceMy(ByVal value As Double)
    mSolverToleranceMy = value
End Property

' Число перезапусков секущей матрицы.
Public Property Let SolverSecantMaxRestarts(ByVal value As Long)
    mSolverSecantMaxRestarts = value
End Property

' Отключает подробный журнал, когда txt-отчет выполнения не нужен.
Public Property Let DiagnosticsEnabled(ByVal value As Boolean)
    mDiagnosticsEnabled = value
End Property

' Передаёт выбор и последовательную проверку способов изменения нагрузки общему поиску.
Private Function ExecuteFormationSearch(ByVal request As CLimitSearchRequest) As CLimitSearchResult
    Dim coordinator As CLimitSearchCoordinator
    Set coordinator = New CLimitSearchCoordinator
    If request Is Nothing Then Err.Raise vbObjectError + 4231, "CCrackFormationCalculator", "Не переданы исходные данные для поиска предельного состояния."
    Set ExecuteFormationSearch = coordinator.ExecuteCrackFormation(request)
End Function
