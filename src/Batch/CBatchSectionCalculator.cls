VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBatchSectionCalculator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Пакетный расчёт сочетаний нагрузок
' ==========================================================================
' Выполняет для каждого сочетания проверки, включённые его расчётным профилем:
' НДС, несущую способность, устойчивость и трещины. Сохраняет исходные нагрузки
' и результаты для записи на лист Results без повторного решения равновесия.
' Получает готовую модель CSectionModel, материалы и усилия N + Mx + My
' во внутренних единицах; чтение ячеек Excel и построение геометрии выполняются отдельно.

Private Const INITIAL_COMBINATION_CAPACITY As Long = 20 ' Начальный размер внутренних массивов; при расширении rngLoadCombinations хранилище растет.
Private Const COMBINATION_CAPACITY_STEP As Long = 20 ' Число дополнительных мест при расширении массивов, чтобы не копировать их для каждой новой строки сочетаний.
Private Const CAPACITY_PATH_NONE As String = "None" ' Обозначение отсутствия запущенного расчёта несущей способности для сочетания.
Private Const DEFAULT_ZERO_MOMENT_PER_DEPTH As Double = 4903.325 ' 0.5 tf*m/m во внутренних Н*мм/мм.

' Исходные данные одной строки сочетаний хранятся отдельно от результатов.
' Это позволяет сохранить нагрузки пользователя независимо от расчётных усилий.
Private Type TCombinationInput
    combinationID As String ' Номер сочетания из входной таблицы.
    SourceDataOffset As Long ' Смещение строки сочетания от начала входной таблицы.
    sourceReference As String ' Фактический адрес исходной строки, переданный ридером без зависимости расчёта от Excel.
    profileReference As String ' Адрес ячейки ProfileId для отсутствующего профиля.
    loadPathReference As String ' Адрес ячейки выбора пути для диагностики несущей способности.
    n As Double ' Продольная сила во внутренних единицах, Н.
    mx As Double ' Момент Mx во внутренних единицах, Н*мм.
    my As Double ' Момент My во внутренних единицах, Н*мм.
    torque As Double ' Крутящий момент в пользовательской точке, Н*мм.
    qx As Double ' Поперечная сила вдоль X, Н.
    qy As Double ' Поперечная сила вдоль Y, Н.
    profileID As String ' Имя профиля, задающего нужные проверки и материалы.
    loadPath As String ' Способ изменения составляющих нагрузки при поиске предела.
    comment As String ' Пользовательское пояснение сочетания.
    inputValid As Boolean ' Признак корректных исходных данных сочетания.
    inputError As String ' Причина ошибки исходных данных сочетания.
End Type

Private mSection As CSectionModel ' Одна расчётная модель сечения для всех сочетаний нагрузок.
Private mMaterialProvider As CMaterialModelProvider ' Подготовка диаграмм материалов для прочности, образования трещины и НДС с трещинами.
Private mCoupledAnalysis As CCoupledSectionAnalysis ' Общая численная подготовка для сочетаний с T или Q.
Private mCoupledInputError As String ' Адресная ошибка калибровки относится только к связанным сочетаниям.
Private mCoupledSettingsSnapshot As CSystemSettingsReader ' Готовый снимок Config; ядро не обращается к Excel.
Private mCoupledNumericsReady As Boolean, mCoupledCapacityPolicyReady As Boolean
Private mCoupledNumericsError As String, mCoupledCapacityPolicyError As String
Private mCoupledCapacityRelativeTolerance As Double

Private mProfiles As CCalculationProfileCatalog ' Каталог расчетных профилей PR1/PR2/... из Config.
Private mStatusPolicy As CResultStatusPolicy ' Единый словарь пользовательских статусов и правил их агрегирования.
Private mCount As Long ' Сколько сочетаний реально добавлено в пакет.

Private mInputs() As TCombinationInput ' Исходные данные LC, прочитанные из фактических строк rngLoadCombinations.
Private mWorkingLoads() As CSectionLoadState ' Рабочие усилия текущего запуска; исходная строка не изменяется.
Private mWorkingPaths() As String ' Проверенный выбор изменения нагрузки для запуска расчёта; исходный текст пользователя хранится отдельно.
Private mResults() As CCombinationResult ' Результаты каждого сочетания для записи сводки и Results; массив растёт с числом сочетаний.
Private mLoadReferenceX As Double ' X точки приложения нагрузки относительно расчетной модели, мм.
Private mLoadReferenceY As Double ' Y точки приложения нагрузки относительно расчетной модели, мм.
Private mLoadReferenceOffsetX As Double ' Смещение точки нагрузки от центра тяжести бетонного сечения по X, мм.
Private mLoadReferenceOffsetY As Double ' Смещение точки нагрузки от центра тяжести бетонного сечения по Y, мм.
Private mMomentZeroFilter As CMomentZeroFilter ' Общий инженерный фильтр практически нулевых моментов.
Private mZeroMomentPerDepth As Double ' Порог момента на единицу бетонного габарита, Н*мм/мм.
Private mConcreteDepthForMx As Double ' Бетонный габарит по Y для проверки Mx, мм.
Private mConcreteDepthForMy As Double ' Бетонный габарит по X для проверки My, мм.
Private mGoverningCombinationIndex As Long ' Номер сочетания, определяющего результат проверки прочности.
Private mCrackGoverningCombinationIndex As Long ' Номер сочетания с минимальным запасом по раскрытию трещин.
Private mWorstCombinationIndex As Long ' Номер сочетания Worst по критерию, выбранному пользователем для общей сводки.
Private mWorstCombinationCriterion As String ' Критерий выбора определяющего сочетания: деформации, несущая способность, трещины или устойчивость.
Private mSolverCallCount As Long ' Число вызовов CSectionSolver.Solve во всём пакетном расчёте.
Private mSolverIterationCount As Long ' Общее число фактически выполненных итераций решения НДС.
Private mUltimateStrainStartCount As Long ' Число попыток поиска предела с разными начальными полями деформаций.
Private mUltimateStrainIterationCount As Long ' Общее число итераций UltimateStrain для прочности и образования трещины.
Private mElapsedSeconds As Double ' Полное время пакетного расчета, сек.
Private mDiagnosticLog As String ' Краткий журнал выполнения отдельных сочетаний нагрузок.
Private mTransformedReferenceValid(1 To 2) As Boolean ' Сохранённые центры приведённого сечения для I и II ГПС в пределах одного запуска.
Private mTransformedReferenceX(1 To 2) As Double ' X центра приведенного сечения, мм.
Private mTransformedReferenceY(1 To 2) As Double ' Y центра приведенного сечения, мм.
Private mCrackGeometryQuery As CSectionGeometryQuery ' Общая бетонная область текущего Execute; готовится при первом обращении отдельно от расчётных НДС.
Private mCrackDomainBuildCount As Long ' Количество построений общей области; сам объект геометрических запросов освобождается до выхода из Execute.
Private mRunTransformedProperties(1 To 2) As CSectionPropertiesCalculator ' Приведённые характеристики для двух наборов модулей материалов текущего запуска.
Private mRunConcreteProperties As CSectionPropertiesCalculator ' Общие массивы геометрии для расчёта усилий; готовятся при первом обращении отдельно от области трещин.
Private mMechanicalPreparationBuildCount As Long ' Число фактических подготовок геометрических характеристик за запуск.
Private mExecuting As Boolean ' Временные общие данные подготовки, используемые только внутри Execute и освобождаемые перед выдачей результата.

Private mCrackAllowable As Double ' Допустимая ширина раскрытия трещины a_crc,ult, мм.
Private mCrackStandardCode As String ' Общий выбор SP63/SP35, независимый от Stability.Code.
Private mCrackSP35GroupGap As Double, mCrackSP35RowTolerance As Double ' Допуск объединения стержней в группу и допуск разделения рядов, мм.
Private mCrackSP35NeighborRatioLimit As Double ' Порог t/L для бокового ограничения ближайшим соседом.
Private mCrackSP35DiameterMode As String, mCrackSP35RadiusMode As String, mCrackSP35RebarProfile As String ' Выбор диаметра группы, радиуса взаимодействия и профиля арматуры для трещин СП 35.
Private mCrackPsiMode As String ' User, Auto или AlwaysCalc: как определять psi_s для нормальных трещин.
Private mCrackSigmaSCrcAveragingMode As String ' Как усреднять sigma_s,crc при уточнении psi_s по PostCrackState.
Private mCrackPhi1 As Double ' Пользовательский коэффициент phi1 для формулы раскрытия.
Private mCrackPhi2 As Double ' Пользовательский коэффициент phi2 для формулы раскрытия.
Private mCrackPhi3Mode As String ' User или Auto: как принимать phi3.
Private mCrackPhi3 As Double ' Пользовательский коэффициент phi3, если Phi3Mode = User.
Private mCrackPsiS As Double ' Пользовательский коэффициент psi_s, если PsiMode = User.
Private mCrackTensionZoneMode As String ' Effective или FullTension: какая бетонная зона входит в Abt.
Private mCrackCoverDistanceMode As String ' Как измерять a_s: до ближайшего контура или до дальней растянутой линии.
Private mCrackFormationSolutionStrategy As String ' Auto, UltimateStrain или LoadMultiplier для поиска уровня трещинообразования.
Private mSolverMethod As String ' Newton или Secant для прямого равновесия.
Private mSolverLoadSteps As Long ' Число ступеней приложения нагрузки в CSectionSolver.
Private mSolverMaxIterations As Long ' Максимальное число итераций решения НДС на одной ступени нагрузки.
Private mSolverToleranceN As Double ' Допуск равновесия по N, Н.
Private mSolverToleranceMx As Double ' Допуск равновесия по Mx, Н*мм.
Private mSolverToleranceMy As Double ' Допуск равновесия по My, Н*мм.
Private mSolverSecantMaxRestarts As Long ' Сколько раз Secant может перестроить приближенную матрицу.
Private mCapacityInitialLambda As Double ' Начальная величина множителя нагрузки lambda для поиска LoadMultiplier.
Private mCapacitySolutionStrategy As String ' Способ поиска предела: автоматически, изменением множителя нагрузки или по предельным деформациям.
Private mCapacitySearchMethod As String ' Численный метод уточнения предельной нагрузки в LoadMultiplier: Bisection, Brent или Secant.
Private mCapacityMaxLambda As Double ' Техническая верхняя граница lambda при поиске допустимой и предельной нагрузок.
Private mCapacityToleranceLambda As Double ' Точность lambda в одномерном поиске LoadMultiplier.
Private mCrackToleranceLambda As Double ' Точность lambda для поиска образования трещины.
Private mCapacityToleranceStrain As Double ' Точность попадания в предельную деформацию UltimateStrain.
Private mCapacityMaxRetries As Long ' Число повторных попыток решить НДС при том же lambda в случае несходимости.
Private mCapacityBaseLoadSteps As Long ' Число ступеней приложения нагрузки в первой попытке НДС при поиске несущей способности.
Private mCapacitySolverMaxIterations As Long ' Максимальное число итераций внутреннего решения НДС при поиске несущей способности.
Private mReport As CExecutionReport ' Необязательный человекочитаемый отчет выполнения; расчетная логика от него не зависит.
Private mReportUnits As CUnitSystem ' Единицы и знаки для вывода физических величин в отчёт выполнения.
Private mSettingsValid As Boolean ' False, если ApplySettings нашел ошибку Config и все LC должны получить InputErr.
Private mSettingsError As String ' Человекочитаемая причина ошибки чтения настроек Config.
Private mSettingLocations As Object ' Строковый снимок адресов настроек для пояснений результатов; живые ячейки в расчёте не используются.

Private mStabilityCode As String ' SP63 или SP35: выбранная нормативная ветвь фильтра устойчивости.
Private mStabilityElementLength As Double ' Геометрическая длина элемента l, мм.
Private mStabilityMu1 As Double ' Коэффициент расчетной длины для первой главной плоскости.
Private mStabilityMu2 As Double ' Коэффициент расчетной длины для второй главной плоскости.
Private mStabilitySystemType As String ' Determinate или Indeterminate: правило сложения основного и случайного эксцентриситета.
Private mStabilityZeroSign1 As Double ' Направление случайного эксцентриситета при M1=0: +1 или -1.
Private mStabilityZeroSign2 As Double ' Направление случайного эксцентриситета при M2=0: +1 или -1.
Private mStabilityPhiLMode As String ' Режим определения коэффициента длительности phi_l: Auto или PhiL2.
Private mStabilityAccidentalEccentricityMode As String ' Способ определения случайного эксцентриситета: по l, по mu*l или по заданному пользователем значению.
Private mStabilityAccidentalEccentricityPlanes As String ' OnlyMomentPlane или BothPlanes: в каких плоскостях учитывать случайный эксцентриситет.
Private mStabilityAccidentalEccentricityUser1 As Double ' Модуль пользовательского случайного эксцентриситета первой главной плоскости, мм.
Private mStabilityAccidentalEccentricityUser2 As Double ' Модуль пользовательского случайного эксцентриситета второй главной плоскости, мм.
Private mStabilitySP63Ks As Double ' Коэффициент ks для арматуры в D по СП 63.
Private mStabilitySP63DeltaEMin As Double ' Нижняя защита delta_e для численной устойчивости формулы.
Private mStabilitySP63DeltaEMax As Double ' Верхняя защита delta_e для численной устойчивости формулы.
Private mStabilitySP35PhiP As Double ' Коэффициент phi_p; для ненапрягаемой арматуры по умолчанию 1.
Private mStabilitySP35NOverNcrLimit As Double ' Ограничение N/Ncr для ветви СП 35.
Private mStabilitySP35Table721 As Variant ' Таблица 7.21 СП 35, прочитанная с Config.
Private mStabilitySP35TableInputError As String ' Причина неверной таблицы с актуальным адресом; применяется только в табличной ветви СП 35.
Private mStabilityLoadCount As Long ' Число строк постоянных/длительных нагрузок для устойчивости.
Private mStabilityLoadCombinationID() As String ' LC, к которому относится строка длительных нагрузок.
Private mStabilityLoadN() As Double ' N от постоянных или постоянных+длительных нагрузок, Н.
Private mStabilityLoadUserMx() As Double ' Пользовательский Mx длительной части в точке приложения нагрузки.
Private mStabilityLoadUserMy() As Double ' Пользовательский My длительной части в точке приложения нагрузки.
Private mStabilityLoadInputError() As String ' Ошибка прочтения длительной части только этого LC; пусто для корректной строки.

' Создаёт общие правила статусов, отчёт выполнения, фильтр малых моментов
' и начальные массивы сочетаний и длительных нагрузок. Начальные настройки
' нужны при программном использовании класса. При запуске из книги ApplySettings
' принимает Config; ошибочный явный ввод этими начальными настройками не заменяется.
Private Sub Class_Initialize()
    Set mStatusPolicy = New CResultStatusPolicy
    Set mReport = New CExecutionReport
    Set mMomentZeroFilter = New CMomentZeroFilter
    mSettingsValid = True
    mSettingsError = vbNullString
    mZeroMomentPerDepth = DEFAULT_ZERO_MOMENT_PER_DEPTH
    mMomentZeroFilter.Initialize mZeroMomentPerDepth
    EnsureCombinationCapacity INITIAL_COMBINATION_CAPACITY
    EnsureStabilityLoadCapacity INITIAL_COMBINATION_CAPACITY

    mCrackAllowable = 0.3
    mCrackStandardCode = "SP63"
    mCrackSP35GroupGap = 10#: mCrackSP35RowTolerance = 50#
    mCrackSP35NeighborRatioLimit = 0.2
    mCrackSP35DiameterMode = "Max": mCrackSP35RadiusMode = "6d": mCrackSP35RebarProfile = "Periodic"
    mCrackPsiMode = "AlwaysCalc"
    mCrackSigmaSCrcAveragingMode = "AllSelected"
    mCrackPhi1 = 1.4
    mCrackPhi2 = 0.5
    mCrackPhi3Mode = "Auto"
    mCrackPhi3 = 1#
    mCrackPsiS = 1#
    mCrackTensionZoneMode = "Effective"
    mCrackCoverDistanceMode = "GlobalExtreme"
    mCrackFormationSolutionStrategy = "Auto"
    mSolverMethod = "Newton"
    mSolverLoadSteps = 8
    mSolverMaxIterations = 80
    mSolverToleranceN = 5#
    mSolverToleranceMx = 5000#
    mSolverToleranceMy = 5000#
    mSolverSecantMaxRestarts = 2
    mCapacityInitialLambda = 1#
    mCapacitySolutionStrategy = "Auto"
    mCapacitySearchMethod = "Bisection"
    mCapacityMaxLambda = 1024#
    mCapacityToleranceLambda = 0.01
    mCrackToleranceLambda = 0.01
    mCapacityToleranceStrain = 0.00001
    mCapacityMaxRetries = 0
    mCapacityBaseLoadSteps = 1
    mCapacitySolverMaxIterations = 60
    mWorstCombinationCriterion = "StrengthCapacity"
    mStabilityCode = "SP35"
    mStabilityElementLength = 8000#
    mStabilityMu1 = 2#
    mStabilityMu2 = 2#
    mStabilitySystemType = "Determinate"
    mStabilityZeroSign1 = 1#
    mStabilityZeroSign2 = 1#
    mStabilityPhiLMode = "Auto"
    mStabilityAccidentalEccentricityMode = "AutoWithMuL"
    mStabilityAccidentalEccentricityPlanes = "OnlyMomentPlane"
    mStabilityAccidentalEccentricityUser1 = 10#
    mStabilityAccidentalEccentricityUser2 = 10#
    mStabilitySP63Ks = 0.7
    mStabilitySP63DeltaEMin = 0.15
    mStabilitySP63DeltaEMax = 1.5
    mStabilitySP35PhiP = 1#
    mStabilitySP35NOverNcrLimit = 0.7
End Sub

' Принимает готовую модель и материалы до выполнения расчёта сочетаний.
' Все сочетания используют одну CSectionModel без повторного построения геометрии.
Public Sub Initialize(ByVal section As CSectionModel, ByVal materialProvider As CMaterialModelProvider)
    If section Is Nothing Then Err.Raise vbObjectError + 3900, "CBatchSectionCalculator", "Модель сечения не передана."
    If section.concreteCount <= 0 Then Err.Raise vbObjectError + 3901, "CBatchSectionCalculator", "В модели сечения нет бетонных элементов."
    If materialProvider Is Nothing Then Err.Raise vbObjectError + 3902, "CBatchSectionCalculator", "Поставщик материалов не передан."
    Set mSection = section
    Set mMaterialProvider = materialProvider
    Set mCoupledAnalysis = Nothing: mCoupledInputError = vbNullString
    Set mCoupledSettingsSnapshot = Nothing
    mCoupledNumericsReady = False: mCoupledCapacityPolicyReady = False
    mCoupledNumericsError = vbNullString: mCoupledCapacityPolicyError = vbNullString
    mCoupledCapacityRelativeTolerance = 0#
    ClearTransformedReferenceCache
    mExecuting = False
    Set mCrackGeometryQuery = Nothing
    mCrackDomainBuildCount = 0
    mMechanicalPreparationBuildCount = 0
    ConfigureConcreteMomentDepths
End Sub

' Подключает связанный расчёт или поясняет отсутствующий ввод до решения.
' Сочетания с нулевыми T, Qx, Qy не пользуются этой подготовкой.
Friend Sub ConfigureCoupledAnalysis(ByVal analysis As CCoupledSectionAnalysis, Optional ByVal inputError As String = vbNullString, _
        Optional ByVal settingsSnapshot As CSystemSettingsReader = Nothing)
    Set mCoupledAnalysis = analysis: mCoupledInputError = inputError
    Set mCoupledSettingsSnapshot = settingsSnapshot
    mCoupledNumericsReady = False: mCoupledCapacityPolicyReady = False
    mCoupledNumericsError = vbNullString: mCoupledCapacityPolicyError = vbNullString
    mCoupledCapacityRelativeTolerance = 0#
End Sub

' Передаёт общий ввод связанного расчёта для снимков фактически принятых состояний.
Friend Property Get CoupledTransverseLayout() As CTransverseRebarLayout
    If Not mCoupledAnalysis Is Nothing Then Set CoupledTransverseLayout = mCoupledAnalysis.TransverseLayout
End Property

' Число различных классов для предварительной проверки строк диаграмм.
Friend Property Get CoupledSteelClassCount() As Long
    If Not mCoupledAnalysis Is Nothing Then CoupledSteelClassCount = mCoupledAnalysis.SteelClassCount
End Property

' Возвращает True, когда хотя бы одна пригодная входная строка требует
' параметров связанного расчёта и сведений о материалах сохранённой геометрии.
Friend Function HasAnySpatialLoads() As Boolean
    Dim i As Long
    For i = 1 To mCount
        If mInputs(i).inputValid And HasSpatialLoads(i) Then HasAnySpatialLoads = True: Exit Function
    Next i
End Function

' Подключает профили, прочитанные из rngCalculationProfiles.
' Для каждой строки сочетаний выбирает профиль по её ProfileId.
Public Property Set ProfileCatalog(ByVal profiles As CCalculationProfileCatalog)
    Set mProfiles = profiles
End Property

' Подключает внешний отчёт выполнения и добавляет в него события расчёта.
' Открытие и сохранение файла выполняет вызывающий Excel-макрос.
Public Property Set ExecutionReport(ByVal report As CExecutionReport)
    Set mReport = report
    If mReport Is Nothing Then Set mReport = New CExecutionReport
    Set mReport.UnitSystem = mReportUnits
End Property

' Принимает численные настройки решения НДС и трещин из уже прочитанных данных Config.
' Через CUnitSystem переводит допуски сил, моментов и длин во внутренние единицы.
Public Sub ApplySettings(ByVal settings As CSystemSettingsReader, Optional ByVal units As CUnitSystem = Nothing)
    On Error GoTo InvalidSettings
    If settings Is Nothing Then Exit Sub
    mSettingsValid = True
    mSettingsError = vbNullString
    Dim settingIndex As Long, settingKey As String
    Set mSettingLocations = CreateObject("Scripting.Dictionary")
    mSettingLocations.CompareMode = vbTextCompare
    For settingIndex = 1 To settings.KeyCount
        settingKey = settings.KeyAt(settingIndex)
        mSettingLocations(settingKey) = settings.inputLocation(settingKey)
    Next settingIndex
    Set mReportUnits = units
    Set mReport.UnitSystem = units
    Dim conversionKey As String ' Настройка текущего пересчета единиц для точной диагностики переполнения.
    mCrackStandardCode = settings.GetRequiredChoice("SLS.Crack.Code", Array("SP63", "SP35")) ' Параметры трещин обязательны: пустая ячейка или отсутствующий ключ должны дать ошибку, а не изменить методику подстановкой начального значения.
    mCrackAllowable = settings.GetRequiredDouble("SLS.Crack.Allowable")
    mCrackFormationSolutionStrategy = settings.GetRequiredString("SLS.Crack.InitiationSolutionStrategy")
    Dim formationOptions As CCrackFormationCalculator
    Set formationOptions = New CCrackFormationCalculator
    mCrackFormationSolutionStrategy = formationOptions.NormalizeCrackFormationSolutionStrategy(mCrackFormationSolutionStrategy, settings) ' Владелец поиска проверяет стратегию до НДС и добавляет фактический адрес ошибочной настройки.
    mCrackToleranceLambda = settings.GetRequiredDouble("SLS.Crack.ToleranceLambda")
    formationOptions.lambdaTolerance = mCrackToleranceLambda
    formationOptions.ValidateSearchSettings settings
    mWorstCombinationCriterion = settings.GetRequiredChoice("General.WorstCombinationCriterion", _
        Array("StrengthStrain", "StrengthCapacity", "Cracks", "Stability"))
    If mCrackStandardCode = "SP35" Then
        mCrackSP35GroupGap = settings.GetRequiredDouble("SLS.Crack.SP35.GroupGapTolerance")
        mCrackSP35RowTolerance = settings.GetRequiredDouble("SLS.Crack.SP35.RowTolerance")
        mCrackSP35NeighborRatioLimit = settings.GetRequiredDouble("SLS.Crack.SP35.NeighborRatioLimit")
        mCrackSP35DiameterMode = settings.GetRequiredChoice("SLS.Crack.SP35.RadiusDiameterMode", Array("Max", "Min", "Average"))
        mCrackSP35RadiusMode = settings.GetRequiredChoice("SLS.Crack.SP35.InteractionRadiusMode", Array("3d", "5d", "6d"))
        mCrackSP35RebarProfile = settings.GetRequiredChoice("SLS.Crack.SP35.RebarProfile", Array("Periodic", "Smooth"))
    Else
        mCrackPsiMode = settings.GetRequiredString("SLS.Crack.PsiMode")
        mCrackSigmaSCrcAveragingMode = settings.GetRequiredString("SLS.Crack.SigmaSCrcAveragingMode")
        mCrackTensionZoneMode = settings.GetRequiredString("SLS.Crack.TensionZoneMode")
        mCrackCoverDistanceMode = settings.GetRequiredString("SLS.Crack.CoverDistanceMode")
        mCrackPhi1 = settings.GetRequiredDouble("SLS.Crack.Phi1")
        mCrackPhi2 = settings.GetRequiredDouble("SLS.Crack.Phi2")
        mCrackPhi3Mode = settings.GetRequiredString("SLS.Crack.Phi3Mode")
        mCrackPhi3 = settings.GetRequiredDouble("SLS.Crack.Phi3")
        mCrackPsiS = settings.GetRequiredDouble("SLS.Crack.PsiS")
    End If
    mZeroMomentPerDepth = settings.GetRequiredDouble("Calculation.ZeroMomentPerDepth")
    If settings.HasKey("Solver.Method") Then
        mSolverMethod = settings.GetRawString("Solver.Method", vbNullString)
    Else
        mSolverMethod = "Newton"
    End If
    mSolverLoadSteps = settings.GetLong("Solver.LoadSteps", mSolverLoadSteps, False)
    mSolverMaxIterations = settings.GetLong("Solver.MaxIterations", mSolverMaxIterations, False)
    mSolverToleranceN = settings.GetDouble("Solver.ToleranceN", mSolverToleranceN, False)
    mSolverToleranceMx = settings.GetDouble("Solver.ToleranceMx", mSolverToleranceMx, False)
    mSolverToleranceMy = settings.GetDouble("Solver.ToleranceMy", mSolverToleranceMy, False)
    mSolverSecantMaxRestarts = settings.GetLong("Solver.SecantMaxRestarts", mSolverSecantMaxRestarts, False)
    mCapacityInitialLambda = settings.GetDouble("Capacity.InitialLambda", mCapacityInitialLambda, False)
    mCapacitySolutionStrategy = CapacityTextSetting(settings, "Capacity.SolutionStrategy")
    mCapacitySearchMethod = CapacityTextSetting(settings, "Capacity.SearchMethod")
    mCapacityMaxLambda = settings.GetDouble("Capacity.MaxLambda", mCapacityMaxLambda, False)
    mCapacityToleranceLambda = settings.GetDouble("Capacity.ToleranceLambda", mCapacityToleranceLambda, False)
    mCapacityToleranceStrain = settings.GetDouble("Capacity.ToleranceStrain", mCapacityToleranceStrain, False)
    mCapacityMaxRetries = settings.GetLong("Capacity.MaxRetries", mCapacityMaxRetries, False)
    mCapacityBaseLoadSteps = settings.GetLong("Capacity.BaseLoadSteps", mCapacityBaseLoadSteps, False)
    mCapacitySolverMaxIterations = settings.GetLong("Capacity.SolverMaxIterations", mCapacitySolverMaxIterations, False)
    mStabilityCode = StabilityTextSetting(settings, "Stability.Code")
    mStabilityElementLength = StabilityNumericSetting(settings, "Stability.ElementLength")
    mStabilityMu1 = StabilityNumericSetting(settings, "Stability.Mu1")
    mStabilityMu2 = StabilityNumericSetting(settings, "Stability.Mu2")
    mStabilitySystemType = settings.GetRequiredString("Stability.SystemType")
    mStabilityZeroSign1 = StabilityNumericSetting(settings, "Stability.ZeroMomentEccentricitySign1")
    mStabilityZeroSign2 = StabilityNumericSetting(settings, "Stability.ZeroMomentEccentricitySign2")
    mStabilityPhiLMode = StabilityTextSetting(settings, "Stability.PhiLMode")
    mStabilityAccidentalEccentricityMode = StabilityTextSetting(settings, "Stability.AccidentalEccentricityMode")
    mStabilityAccidentalEccentricityPlanes = StabilityTextSetting(settings, "Stability.AccidentalEccentricityPlanes")
    mStabilityAccidentalEccentricityUser1 = StabilityNumericSetting(settings, "Stability.AccidentalEccentricityUser1")
    mStabilityAccidentalEccentricityUser2 = StabilityNumericSetting(settings, "Stability.AccidentalEccentricityUser2")
    mStabilitySP63Ks = StabilityNumericSetting(settings, "Stability.SP63.Ks")
    mStabilitySP63DeltaEMin = StabilityNumericSetting(settings, "Stability.SP63.DeltaEMin")
    mStabilitySP63DeltaEMax = StabilityNumericSetting(settings, "Stability.SP63.DeltaEMax")
    mStabilitySP35PhiP = StabilityNumericSetting(settings, "Stability.SP35.PhiP")
    mStabilitySP35NOverNcrLimit = StabilityNumericSetting(settings, "Stability.SP35.NOverNcrLimit")
    If Not units Is Nothing Then
        conversionKey = "SLS.Crack.Allowable"
        mCrackAllowable = units.InputLengthToInternal(mCrackAllowable)
        If mCrackStandardCode = "SP35" Then
            conversionKey = "SLS.Crack.SP35.GroupGapTolerance"
            mCrackSP35GroupGap = units.InputLengthToInternal(mCrackSP35GroupGap)
            conversionKey = "SLS.Crack.SP35.RowTolerance"
            mCrackSP35RowTolerance = units.InputLengthToInternal(mCrackSP35RowTolerance)
        End If
        conversionKey = "Stability.ElementLength"
        mStabilityElementLength = units.InputLengthToInternal(mStabilityElementLength)
        conversionKey = "Stability.AccidentalEccentricityUser1"
        mStabilityAccidentalEccentricityUser1 = units.InputLengthToInternal(mStabilityAccidentalEccentricityUser1)
        conversionKey = "Stability.AccidentalEccentricityUser2"
        mStabilityAccidentalEccentricityUser2 = units.InputLengthToInternal(mStabilityAccidentalEccentricityUser2)
        conversionKey = "Solver.ToleranceN" ' Отрицательный допуск остается ошибкой настройки и после перевода единиц.
        mSolverToleranceN = Sgn(mSolverToleranceN) * Abs(units.InputForceToInternal(mSolverToleranceN))
        conversionKey = "Solver.ToleranceMx"
        mSolverToleranceMx = Sgn(mSolverToleranceMx) * Abs(units.InputMomentMxToInternal(mSolverToleranceMx))
        conversionKey = "Solver.ToleranceMy"
        mSolverToleranceMy = Sgn(mSolverToleranceMy) * Abs(units.InputMomentMyToInternal(mSolverToleranceMy))
        conversionKey = "Calculation.ZeroMomentPerDepth"
        mZeroMomentPerDepth = Sgn(mZeroMomentPerDepth) * units.InputMomentPerLengthToInternal(mZeroMomentPerDepth) ' Переводим момент на единицу длины в Н*мм/мм, сохраняя отрицательный знак для проверки ошибочного ввода.
        conversionKey = vbNullString
    End If
    Dim widthOptions As CCrackWidthCalculator
    Set widthOptions = New CCrackWidthCalculator
    ConfigureCrackCalculator widthOptions
    widthOptions.ValidateSettings settings ' Проверка параметров выполняется до НДС и до вывода об отсутствии трещины; диапазоны не дублируются здесь.
    Dim capacityOptions As CCapacityCalculator
    Set capacityOptions = New CCapacityCalculator
    ConfigureCapacityCalculator capacityOptions
    capacityOptions.ValidateSettings settings ' Владелец расчёта проверяет диапазоны; прочитанные настройки дают фактический адрес ошибки Config.
    ' Расчёт устойчивости проверяет собственные значения и варианты настроек до запуска.
    ' Адрес ошибки берём из прочитанного Config после перевода единиц.
    Dim stabilityOptions As CStabilityCalculator
    Set stabilityOptions = New CStabilityCalculator
    stabilityOptions.ValidateSettings mStabilityCode, mStabilityElementLength, mStabilityMu1, mStabilityMu2, _
        mStabilitySystemType, mStabilityZeroSign1, mStabilityZeroSign2, mStabilityPhiLMode, _
        mStabilityAccidentalEccentricityMode, mStabilityAccidentalEccentricityPlanes, _
        mStabilityAccidentalEccentricityUser1, mStabilityAccidentalEccentricityUser2, _
        mStabilitySP63Ks, mStabilitySP63DeltaEMin, mStabilitySP63DeltaEMax, _
        mStabilitySP35PhiP, mStabilitySP35NOverNcrLimit, settings
    ConfigureMomentZeroFilter
    NormalizeAllCombinationMoments
    Exit Sub

InvalidSettings:
    If Err.number = 18 Then Err.Raise Err.number, Err.source, Err.description ' Отмена завершает весь запуск.
    mSettingsValid = False
    If Err.number = 6 And Len(conversionKey) > 0 Then
        mSettingsError = settings.InputErrorMessage(conversionKey, _
            "Значение слишком велико для пересчета в выбранных INPUT-единицах.", _
            "Введите меньшее по модулю число и проверьте INPUT-единицы на листе Config.")
    ElseIf Err.number = vbObjectError + 6010 Then
        mSettingsError = settings.InputErrorMessage("Calculation.ZeroMomentPerDepth", _
            Err.description, "Введите ноль для отключения фильтра или положительное число в INPUT-единицах момент/длина.")
    Else
        mSettingsError = Err.description
    End If
    ReportStep "Настройки расчета содержат ошибку: " & mSettingsError
End Sub

' Проверяет обязательный выбор способа расчёта несущей способности до решения НДС.
' Ошибка содержит адрес Config и допустимые варианты. Пустое значение
' не подменяется Auto или начальными настройками численного метода.
Private Function CapacityTextSetting(ByVal settings As CSystemSettingsReader, ByVal key As String) As String
    Dim value As String, allowed As String
    value = settings.GetRequiredString(key)
    If key = "Capacity.SolutionStrategy" Then
        allowed = "Auto, UltimateStrain или LoadMultiplier"
        Select Case LCase$(Trim$(value))
            Case "auto": CapacityTextSetting = "Auto"
            Case "ultimatestrain": CapacityTextSetting = "UltimateStrain"
            Case "loadmultiplier": CapacityTextSetting = "LoadMultiplier"
        End Select
    Else
        allowed = "Bisection, Brent или Secant"
        Select Case LCase$(Trim$(value))
            Case "bisection": CapacityTextSetting = "Bisection"
            Case "brent": CapacityTextSetting = "Brent"
            Case "secant": CapacityTextSetting = "Secant"
        End Select
    End If
    If Len(CapacityTextSetting) = 0 Then Err.Raise vbObjectError + 4313, "CBatchSectionCalculator", _
        settings.InputErrorMessage(key, "Неизвестный вариант: """ & value & """.", "Выберите " & allowed & ".")
End Function

' Читает обязательное число для устойчивости. Если настройка отсутствует,
' пуста или содержит текст, сообщает об ошибке ввода без подстановки значения по умолчанию.
Private Function StabilityNumericSetting(ByVal settings As CSystemSettingsReader, _
        ByVal key As String) As Double
    StabilityNumericSetting = settings.GetRequiredDouble(key)
End Function

' Читает обязательный текстовый переключатель устойчивости без подмены пустого
' значения. Допустимые варианты проверяются внутри CStabilityCalculator.
Private Function StabilityTextSetting(ByVal settings As CSystemSettingsReader, _
        ByVal key As String) As String
    StabilityTextSetting = settings.GetRequiredString(key)
End Function

' Очищает сочетания и их результаты перед чтением новой таблицы нагрузок.
' Статусы предыдущего запуска не должны попасть в новую сводку.
Public Sub ClearCombinations()
    mCount = 0
    ClearStabilityDurationLoads
    mGoverningCombinationIndex = 0
    mCrackGoverningCombinationIndex = 0
    mWorstCombinationIndex = 0
    mElapsedSeconds = 0#
    mSolverCallCount = 0
    mSolverIterationCount = 0
    mUltimateStrainStartCount = 0
    mUltimateStrainIterationCount = 0
    mDiagnosticLog = vbNullString
    mLoadReferenceX = 0#
    mLoadReferenceY = 0#
    mLoadReferenceOffsetX = 0#
    mLoadReferenceOffsetY = 0#
End Sub

' Очищает таблицу постоянных/длительных нагрузок для расчета устойчивости.
Public Sub ClearStabilityDurationLoads()
    mStabilityLoadCount = 0
    Dim i As Long
    For i = 1 To StabilityLoadCapacity()
        mStabilityLoadCombinationID(i) = vbNullString
        mStabilityLoadN(i) = 0#
        mStabilityLoadUserMx(i) = 0#
        mStabilityLoadUserMy(i) = 0#
        mStabilityLoadInputError(i) = vbNullString
    Next i
End Sub

' Добавляет строку постоянных или постоянных+длительных нагрузок для LC.
' Какие именно длительные нагрузки вводит пользователь, зависит от выбранного
' нормативного блока и описано на листе "Справка"; ядро получает уже готовые
' значения во внутренних единицах.
Public Sub AddStabilityDurationLoad(ByVal combinationID As String, ByVal nValue As Double, _
        ByVal mxValue As Double, ByVal myValue As Double)
    EnsureStabilityLoadCapacity mStabilityLoadCount + 1
    mStabilityLoadCount = mStabilityLoadCount + 1
    mStabilityLoadCombinationID(mStabilityLoadCount) = Trim$(combinationID)
    mStabilityLoadN(mStabilityLoadCount) = nValue
    mStabilityLoadUserMx(mStabilityLoadCount) = mxValue
    mStabilityLoadUserMy(mStabilityLoadCount) = myValue
    mStabilityLoadInputError(mStabilityLoadCount) = vbNullString
End Sub

' Сохраняет ошибку чтения длительной нагрузки, не заменяя её нулём.
' Ошибка блокирует только устойчивость данного сочетания; остальные
' запрошенные проверки продолжаются с исходными усилиями.
Public Sub AddInvalidStabilityDurationLoad(ByVal combinationID As String, ByVal reason As String)
    If Len(Trim$(reason)) = 0 Then Err.Raise vbObjectError + 4113, _
        "CBatchSectionCalculator", "Не передана причина ошибки дополнительной нагрузки устойчивости."
    AddStabilityDurationLoad combinationID, 0#, 0#, 0#
    mStabilityLoadInputError(mStabilityLoadCount) = reason
End Sub

' Принимает таблицу 7.21 СП 35 из Config и возможную ошибку с адресом ячейки.
' Расчёт устойчивости определяет, нужна ли таблица в выбранном режиме
' и можно ли использовать её данные.
Public Sub SetSP35Table721(ByVal tableData As Variant, Optional ByVal inputError As String = vbNullString)
    mStabilitySP35Table721 = tableData
    mStabilitySP35TableInputError = inputError
End Sub

' Добавляет корректно прочитанное сочетание нагрузок.
' Усилия уже должны быть во внутренних единицах и в INTERNAL-системе знаков.
Public Sub AddCombination(ByVal combinationID As String, ByVal nValue As Double, ByVal mxValue As Double, _
        ByVal myValue As Double, ByVal profileID As String, ByVal comment As String, _
        Optional ByVal loadPathText As String = vbNullString, Optional ByVal SourceDataOffset As Long = 0, _
        Optional ByVal sourceReference As String = vbNullString, Optional ByVal profileReference As String = vbNullString, _
        Optional ByVal torque As Double = 0#, Optional ByVal qx As Double = 0#, Optional ByVal qy As Double = 0#, _
        Optional ByVal loadPathReference As String = vbNullString)
    AddCombinationInternal combinationID, nValue, mxValue, myValue, profileID, comment, True, vbNullString, loadPathText, SourceDataOffset, sourceReference
    mInputs(mCount).profileReference = profileReference
    mInputs(mCount).loadPathReference = loadPathReference
    mInputs(mCount).torque = torque: mInputs(mCount).qx = qx: mInputs(mCount).qy = qy
    If HasSpatialLoads(mCount) Then NormalizeCombinationMoments mCount
End Sub

' Сохраняет сочетание с ошибкой ввода для вывода причины в отчёте.
' НДС по нему не решается; в таблице ставится InputErr.
Public Sub AddInvalidCombination(ByVal combinationID As String, ByVal profileID As String, _
        ByVal comment As String, ByVal reason As String, Optional ByVal loadPathText As String = vbNullString, _
        Optional ByVal SourceDataOffset As Long = 0, Optional ByVal sourceReference As String = vbNullString)
    AddCombinationInternal combinationID, 0#, 0#, 0#, profileID, comment, False, reason, loadPathText, SourceDataOffset, sourceReference
End Sub

' Единая точка добавления строки сочетания. Через нее проходят и корректные
' LC, и строки с ошибкой ввода; это гарантирует одинаковую нумерацию,
' сохранение комментариев и нормализацию малых моментов только для валидных
' нагрузок.
Private Sub AddCombinationInternal(ByVal combinationID As String, ByVal nValue As Double, ByVal mxValue As Double, _
        ByVal myValue As Double, ByVal profileID As String, ByVal comment As String, _
        ByVal inputValid As Boolean, ByVal inputError As String, ByVal loadPathText As String, _
        ByVal SourceDataOffset As Long, ByVal sourceReference As String)
    EnsureCombinationCapacity mCount + 1
    mCount = mCount + 1
    If Len(Trim$(combinationID)) = 0 Then combinationID = "ROW" & CStr(mCount)
    mInputs(mCount).combinationID = combinationID
    mInputs(mCount).SourceDataOffset = SourceDataOffset
    mInputs(mCount).sourceReference = sourceReference
    mInputs(mCount).n = nValue
    mInputs(mCount).mx = mxValue
    mInputs(mCount).my = myValue
    mInputs(mCount).profileID = Trim$(profileID)
    mInputs(mCount).loadPath = Trim$(loadPathText)
    mInputs(mCount).comment = comment
    mInputs(mCount).inputValid = inputValid
    mInputs(mCount).inputError = inputError
    NormalizeCombinationMoments mCount
End Sub

' Расширяет хранилище LC без изменения уже прочитанных нагрузок и результатов.
Private Sub EnsureCombinationCapacity(ByVal requiredCount As Long)
    If requiredCount <= CombinationCapacity() Then Exit Sub

    Dim currentCapacity As Long
    Dim newCapacity As Long
    currentCapacity = CombinationCapacity()
    newCapacity = currentCapacity
    If newCapacity < INITIAL_COMBINATION_CAPACITY Then newCapacity = INITIAL_COMBINATION_CAPACITY
    Do While newCapacity < requiredCount
        newCapacity = newCapacity + COMBINATION_CAPACITY_STEP
    Loop

    If currentCapacity = 0 Then
        ReDim mInputs(1 To newCapacity)
        ReDim mWorkingLoads(1 To newCapacity)
        ReDim mWorkingPaths(1 To newCapacity)
        ReDim mResults(1 To newCapacity)
    Else
        ReDim Preserve mInputs(1 To newCapacity)
        ReDim Preserve mWorkingLoads(1 To newCapacity)
        ReDim Preserve mWorkingPaths(1 To newCapacity)
        ReDim Preserve mResults(1 To newCapacity)
    End If

    Dim i As Long
    For i = currentCapacity + 1 To newCapacity
        Set mResults(i) = New CCombinationResult
        mResults(i).Clear CAPACITY_PATH_NONE
    Next i
End Sub

' Возвращает текущую емкость массива LC; неинициализированный массив дает 0.
Private Function CombinationCapacity() As Long
    On Error GoTo EmptyStorage
    CombinationCapacity = UBound(mInputs)
    Exit Function
EmptyStorage:
End Function

' Расширяет таблицу длительных нагрузок устойчивости вместе с фактическим числом строк Config.
Private Sub EnsureStabilityLoadCapacity(ByVal requiredCount As Long)
    If requiredCount <= StabilityLoadCapacity() Then Exit Sub

    Dim currentCapacity As Long
    Dim newCapacity As Long
    currentCapacity = StabilityLoadCapacity()
    newCapacity = currentCapacity
    If newCapacity < INITIAL_COMBINATION_CAPACITY Then newCapacity = INITIAL_COMBINATION_CAPACITY
    Do While newCapacity < requiredCount
        newCapacity = newCapacity + COMBINATION_CAPACITY_STEP
    Loop

    If currentCapacity = 0 Then
        ReDim mStabilityLoadCombinationID(1 To newCapacity)
        ReDim mStabilityLoadN(1 To newCapacity)
        ReDim mStabilityLoadUserMx(1 To newCapacity)
        ReDim mStabilityLoadUserMy(1 To newCapacity)
        ReDim mStabilityLoadInputError(1 To newCapacity)
    Else
        ReDim Preserve mStabilityLoadCombinationID(1 To newCapacity)
        ReDim Preserve mStabilityLoadN(1 To newCapacity)
        ReDim Preserve mStabilityLoadUserMx(1 To newCapacity)
        ReDim Preserve mStabilityLoadUserMy(1 To newCapacity)
        ReDim Preserve mStabilityLoadInputError(1 To newCapacity)
    End If
End Sub

' Возвращает текущую емкость массива длительных нагрузок; неинициализированный массив дает 0.
Private Function StabilityLoadCapacity() As Long
    On Error GoTo EmptyStorage
    StabilityLoadCapacity = UBound(mStabilityLoadCombinationID)
    Exit Function
EmptyStorage:
End Function

' Переносит моменты из пользовательской точки приложения нагрузки
' к внутреннему началу координат CSectionModel для решения равновесия.
Public Sub ApplyLoadReference(ByVal referenceX As Double, ByVal referenceY As Double, _
        Optional ByVal baseX As Double = 0#, Optional ByVal baseY As Double = 0#)
    mLoadReferenceX = referenceX
    mLoadReferenceY = referenceY
    mLoadReferenceOffsetX = referenceX - baseX
    mLoadReferenceOffsetY = referenceY - baseY

    Dim i As Long
    For i = 1 To mCount
        If mInputs(i).inputValid Then NormalizeCombinationMoments i
    Next i

End Sub

' Обновляет бетонные габариты, по которым общий фильтр решает, считать ли
' Mx/My практически нулевыми. Для Mx нужен размер по Y, для My - по X.
Private Sub ConfigureConcreteMomentDepths()
    If mSection Is Nothing Then Exit Sub

    Dim props As CSectionPropertiesCalculator
    Set props = New CSectionPropertiesCalculator
    mConcreteDepthForMx = props.ProjectionDepth(mSection, 0#, 1#, False)
    mConcreteDepthForMy = props.ProjectionDepth(mSection, 1#, 0#, False)
End Sub

' Применяет пользовательский порог к общему фильтру. Отрицательное значение
' считается ошибкой настройки, потому что порог является модулем момента.
Private Sub ConfigureMomentZeroFilter()
    If mMomentZeroFilter Is Nothing Then Set mMomentZeroFilter = New CMomentZeroFilter
    mMomentZeroFilter.Initialize mZeroMomentPerDepth
End Sub

' Зануляет Mx, если он меньше инженерного порога для бетонного габарита по Y.
Private Function NormalizeMomentMx(ByVal momentValue As Double) As Double
    If mMomentZeroFilter Is Nothing Then
        NormalizeMomentMx = momentValue
    Else
        NormalizeMomentMx = mMomentZeroFilter.NormalizeMoment(momentValue, mConcreteDepthForMx)
    End If
End Function

' Зануляет My, если он меньше инженерного порога для бетонного габарита по X.
Private Function NormalizeMomentMy(ByVal momentValue As Double) As Double
    If mMomentZeroFilter Is Nothing Then
        NormalizeMomentMy = momentValue
    Else
        NormalizeMomentMy = mMomentZeroFilter.NormalizeMoment(momentValue, mConcreteDepthForMy)
    End If
End Function

' Заново строит рабочую нагрузку из неизменяемой строки LC. Фильтр и перенос
' применяются к исходным числам, а не к результатам предыдущего запуска.
Private Sub NormalizeCombinationMoments(ByVal index As Long)
    If index < 1 Or index > mCount Then Exit Sub
    Dim loadState As CSectionLoadState
    Set loadState = New CSectionLoadState
    If mSettingsValid And mInputs(index).inputValid And Not HasSpatialLoads(index) Then
        loadState.Initialize mInputs(index).n, mInputs(index).mx, mInputs(index).my, _
            mLoadReferenceX, mLoadReferenceY, mMomentZeroFilter, mConcreteDepthForMx, mConcreteDepthForMy
    Else
        loadState.Initialize mInputs(index).n, mInputs(index).mx, mInputs(index).my, mLoadReferenceX, mLoadReferenceY
    End If
    loadState.SetSpatialComponents mInputs(index).torque, mInputs(index).qx, mInputs(index).qy
    Set mWorkingLoads(index) = loadState
    mWorkingPaths(index) = mInputs(index).loadPath
End Sub

' Применяет текущую настройку фильтра к уже загруженным сочетаниям. Метод
' нужен, если ApplySettings вызывается после чтения строк LC.
Private Sub NormalizeAllCombinationMoments()
    Dim i As Long
    For i = 1 To mCount
        NormalizeCombinationMoments i
    Next i
End Sub

' Последовательно рассчитывает все сочетания и выбирает определяющее.
' Для каждого сочетания сначала применяется запрошенная устойчивость, затем
' несущая способность, НДС заданной нагрузки и проверки трещин.
' Состав проверок и материальные модели задаются расчётным профилем.
Public Sub Execute()
    On Error GoTo Failed

    ValidateReady
    mSection.BeginForceIntegrationRun mCount
    ClearTransformedReferenceCache ' Модель и материалы могли измениться между запусками. Ранее сохранённый расчётный центр в новом запуске использовать нельзя.
    ConfigureConcreteMomentDepths
    NormalizeAllCombinationMoments
    mExecuting = True
    mCrackDomainBuildCount = 0: mMechanicalPreparationBuildCount = 0
    Dim t0 As Double
    Dim stage As String
    Dim currentIndex As Long

    stage = "Initialize"
    t0 = Timer
    mGoverningCombinationIndex = 0
    mCrackGoverningCombinationIndex = 0
    mWorstCombinationIndex = 0
    mSolverCallCount = 0
    mSolverIterationCount = 0
    mUltimateStrainStartCount = 0
    mUltimateStrainIterationCount = 0
    mDiagnosticLog = vbNullString
    ResetSectionEquilibriumSolveCount
    ReportStep "Начат пакетный расчет. Количество сочетаний: " & CStr(mCount) & "."

    Dim i As Long
    For i = 1 To mCount ' Ошибка одного сочетания попадает в его статус и общую сводку, но не стирает результаты остальных строк.
        currentIndex = i
        stage = "ClearResultRow"
        ClearResultRow i
        stage = "RunCombination"
        RunCombination i
        If mInputs(i).inputValid Then
            stage = "SelectStrengthGoverning"
            If StrengthSafetyFactorForGoverning(i) > 0# Then
                If mGoverningCombinationIndex = 0 Then
                    mGoverningCombinationIndex = i
                ElseIf IsBetterGoverningCandidate(i, mGoverningCombinationIndex) Then
                    mGoverningCombinationIndex = i
                End If
            End If
            stage = "SelectCrackGoverning"
            If IsBetterCrackGoverningCandidate(i, mCrackGoverningCombinationIndex) Then
                mCrackGoverningCombinationIndex = i
            End If
        End If
    Next i
    stage = "SelectWorstCombination"
    SelectWorstCombination
    stage = "Finalize"
    mSolverCallCount = SectionEquilibriumSolveCount()
    mSolverIterationCount = SectionEquilibriumIterationCount()
    mUltimateStrainStartCount = modSolverWorkStats.UltimateStrainStartCount()
    mUltimateStrainIterationCount = modSolverWorkStats.UltimateStrainIterationCount()
    mElapsedSeconds = Timer - t0
    If mElapsedSeconds < 0# Then mElapsedSeconds = mElapsedSeconds + 86400#
    ReportStep "Пакетный расчет завершен. Время: " & FormatNumberInvariant(mElapsedSeconds) & " с."
    ReleaseRunPreparation
    Exit Sub

Failed:
    Dim failureNumber As Long, failureText As String
    failureNumber = Err.number: failureText = Err.description
    ReleaseRunPreparation
    Err.Raise failureNumber, "CBatchSectionCalculator.Execute", _
        stage & " LC=" & CStr(currentIndex) & ": " & failureText
End Sub

' Освобождает временную общую геометрию и при успехе, и при ошибке.
' Готовые результаты и хранилища НДС сочетаний сохраняются;
' для диагностики остаётся число выполненных подготовок.
Private Sub ReleaseRunPreparation()
    mExecuting = False
    If Not mCrackGeometryQuery Is Nothing Then mCrackDomainBuildCount = mCrackGeometryQuery.TestDomainBuildCount
    Set mCrackGeometryQuery = Nothing
    Dim i As Long
    For i = 1 To 2
        If Not mRunTransformedProperties(i) Is Nothing Then _
            mMechanicalPreparationBuildCount = mMechanicalPreparationBuildCount + mRunTransformedProperties(i).TestPreparationBuildCount
        Set mRunTransformedProperties(i) = Nothing
    Next i
    If Not mRunConcreteProperties Is Nothing Then _
        mMechanicalPreparationBuildCount = mMechanicalPreparationBuildCount + mRunConcreteProperties.TestPreparationBuildCount
    Set mRunConcreteProperties = Nothing
End Sub

' Рассчитывает одно сочетание нагрузок и собирает его итоговый статус.
' Несущая способность определяет запас, решение при заданной нагрузке — текущее НДС;
' проверки трещин используют собственные материальные модели выбранного профиля.
Private Sub RunCombination(ByVal index As Long)
    On Error GoTo Failed
    ReportSection "Сочетание " & CStr(index) & ": " & mInputs(index).combinationID
    ReportValue "Комментарий", mInputs(index).comment
    ReportValue "ID профиля", mInputs(index).profileID
    If Not mInputs(index).inputValid Then
        ReportStep "Решение НДС не запущено из-за ошибки исходных данных: " & mInputs(index).inputError
        MarkInvalid index, mInputs(index).inputError
        Exit Sub
    End If

    If Not mSettingsValid Then
        ReportStep "Решение НДС не запущено из-за ошибки настроек: " & mSettingsError
        MarkInvalid index, mSettingsError
        Exit Sub
    End If

    Dim pathDescriptor As CLoadPathDescriptor, normalizedPath As String
    Set pathDescriptor = New CLoadPathDescriptor
    normalizedPath = pathDescriptor.CombinationKey(mWorkingPaths(index))
    If Len(normalizedPath) = 0 Then
        MarkInvalid index, "В сочетании " & mInputs(index).combinationID & _
            " исправьте LoadPath. " & pathDescriptor.LoadPathChoices
        Exit Sub
    End If
    mWorkingPaths(index) = normalizedPath

    If Len(Trim$(mInputs(index).profileID)) = 0 Then
        ReportStep "Сочетание не рассчитано: ProfileId не задан."
        MarkInvalid index, "ProfileId должен быть назначен сочетанию."
        Exit Sub
    End If

    Dim profile As CCalculationProfile
    If Not mProfiles.HasProfile(mInputs(index).profileID) Then
        Dim missingProfile As String
        missingProfile = "Расчетный профиль " & mInputs(index).profileID & _
            " не найден. Выберите ProfileId из таблицы расчетных профилей на листе Config."
        If Len(mInputs(index).profileReference) > 0 Then missingProfile = InputDiagnosticText(missingProfile, _
            mInputs(index).profileReference, "Параметр ProfileId", mInputs(index).profileID)
        MarkInvalid index, missingProfile
        Exit Sub
    End If
    Set profile = mProfiles.ProfileById(mInputs(index).profileID)
    mResults(index).SetProfileId profile.profileID
    ReportValue "Профиль", profile.profileID & " / " & profile.DisplayName
    ReportValue "N", mReport.FormatForce(mWorkingLoads(index).n)
    ReportValue "Mx расчетный", mReport.FormatMx(mWorkingLoads(index).InternalMx)
    ReportValue "My расчетный", mReport.FormatMy(mWorkingLoads(index).InternalMy)

    Dim profileError As String
    If Not profile.ValidateForCalculation(profileError) Then
        ReportStep "Сочетание не рассчитано: " & profileError
        MarkInvalid index, profileError
        Exit Sub
    End If

    Dim capacitySkipped As Boolean
    If profile.StrengthCapacityEnabled And pathDescriptor.IsSpatialOnlyKey(normalizedPath) Then _
        capacitySkipped = SkipUnscaledSpatialCapacity(index, pathDescriptor)
    If HasSpatialLoads(index) Then
        RunCoupledCombination index, profile, capacitySkipped
        GoTo FinalizeCombination
    End If

    ReportSection "Продольный изгиб и устойчивость"
    If profile.StabilityEnabled Then
        ReportStep "Запускается фильтр продольного изгиба/устойчивости по профилю."
        RunStabilityFilter index, profile.StabilityValueSet
    Else
        ReportStep "Устойчивость не запрошена профилем."
        mResults(index).ClearStabilityResult
        mResults(index).SetStabilityMeta NotRequestedMeta(rkStability)
    End If

    ReportSection "Расчет по модели прочности"
    If profile.StrengthCapacityEnabled Then
        ReportStep "Запускается проверка несущей способности по профилю."
        If Not capacitySkipped Then RunCapacity index, profile.strengthSpec
    Else
        ReportStep "Проверка несущей способности не запрошена профилем."
        StoreNotCalculatedCapacity index
    End If

    If profile.StrengthDirectStateEnabled Then
        ReportStep "Запускается прямое НДС по модели прочности профиля."
        RunProfileState index, sstStrengthState, cpStrength, profile.strengthSpec
    End If

    ReportSection "Расчет нормальных и продольных трещин"
    If profile.CrackWidthEnabled Then
        RunCrackWidth index, profile
    Else
        ReportStep "Расчет трещин не запрошен профилем."
    End If

FinalizeCombination:
    AppendDiagnostic index
    ReportCombinationSummary index
    Exit Sub

Failed:
    Dim failureNumber As Long, failureText As String, failureSource As String, failureMeta As CResultMeta
    failureNumber = Err.number: failureText = Err.description: failureSource = Err.source
    If failureNumber = 18 Then Err.Raise failureNumber, failureSource, failureText ' Execute освобождает подготовку всего пакета.
    ReportStep "Ошибка при расчете сочетания: " & failureText
    Set failureMeta = New CResultMeta
    failureMeta.SetResult rsInternalError, rcInternalError, rkGeneric, _
        "Расчет сочетания остановлен из-за ошибки выполнения: " & failureText, _
        failureSource & "; error=" & CStr(failureNumber)
    mResults(index).SetWorkflowMeta failureMeta
    AppendDiagnostic index
End Sub

' Передаёт все шесть усилий в одну модель и отмечает доступность каждой
' запрошенной проверки в штатных результатах профиля.
Private Sub RunCoupledCombination(ByVal index As Long, ByVal profile As CCalculationProfile, ByVal capacitySkipped As Boolean)
    Dim combined As CCombinationResult: Set combined = mResults(index)
    Dim capacityRequested As Boolean: capacityRequested = profile.StrengthCapacityEnabled And Not capacitySkipped
    Dim preparationError As String, numericalReady As Boolean: numericalReady = True
    If Not mCoupledAnalysis Is Nothing And (profile.StrengthDirectStateEnabled Or capacityRequested) Then _
        numericalReady = TryConfigureCoupledNumerics(preparationError)
    Dim capacityPolicyError As String, capacityPolicyReady As Boolean
    If Not mCoupledAnalysis Is Nothing And numericalReady And capacityRequested Then _
        capacityPolicyReady = TryConfigureCoupledCapacityPolicy(capacityPolicyError)
    Dim calculationBudget As CCoupledWallBudget
    Dim assemblyBatchesBefore As Long, projectionsBefore As Long, spectralBefore As Long, strainBatchesBefore As Long
    Dim projectorSetsBefore As Long
    If Not mCoupledAnalysis Is Nothing Then
        assemblyBatchesBefore = mCoupledAnalysis.FlatAssemblyBatches
        projectionsBefore = mCoupledAnalysis.NativeProjectionCalls
        spectralBefore = mCoupledAnalysis.NativeSpectralTangentCalls
        strainBatchesBefore = mCoupledAnalysis.NativePointStrainBatches
        projectorSetsBefore = mCoupledAnalysis.NativeProjectorSets
    End If
    If Not mCoupledAnalysis Is Nothing And numericalReady And (profile.StrengthDirectStateEnabled Or capacityRequested) Then _
        Set calculationBudget = mCoupledAnalysis.NewCombinationBudget(includeCapacitySearch:=capacityPolicyReady)
    Dim meta As CResultMeta, field() As Double, resultants() As Double, trace As CCoupledLoadTrace
    Dim capacity As CCapacityResult, capacityTrace As CCoupledLoadTrace
    If profile.StabilityEnabled Then
        ReportSection "Продольный изгиб и устойчивость по N, Mx и My"
        RunStabilityFilter index, profile.StabilityValueSet
        Set meta = combined.StabilityMeta
        meta.ResultComment = Trim$(meta.ResultComment & " " & CoupledStabilityScope())
        combined.SetStabilityMeta meta
    Else
        combined.SetStabilityMeta NotRequestedMeta(rkStability)
    End If

    ReportSection "Связанное НДС по шести усилиям"
    If (mCoupledAnalysis Is Nothing Or Not numericalReady) And (profile.StrengthDirectStateEnabled Or capacityRequested) Then
        Dim reason As String: reason = mCoupledInputError
        If Len(preparationError) > 0 Then reason = preparationError
        If Len(reason) = 0 Then reason = "Для ненулевых T, Qx или Qy заполните параметры связанного расчёта."
        reason = reason & " " & mInputs(index).sourceReference
        combined.SetWorkflowMeta InvalidInputMeta(rkGeneric, reason)
        If profile.StrengthDirectStateEnabled Then combined.SetDirectStateMeta InvalidInputMeta(rkDirectState, reason)
        If capacityRequested Then StoreInvalidCapacity index, reason
        ReportStep reason
    ElseIf profile.StrengthDirectStateEnabled Then
        Dim acceptedState As CSectionStateResult, directSeconds As Double
        If capacityPolicyReady Then
            Set capacity = mCoupledAnalysis.SolveTargetAndCapacity(mWorkingLoads(index), mWorkingPaths(index), profile.strengthSpec, _
                mCapacityInitialLambda, mCapacityMaxLambda, mCapacityToleranceLambda, mCapacitySolverMaxIterations, _
                mCoupledCapacityRelativeTolerance, calculationBudget, meta, acceptedState, resultants, trace, directSeconds, capacityTrace)
        Else
            Set meta = mCoupledAnalysis.SolveTarget(mWorkingLoads(index), mWorkingPaths(index), profile.strengthSpec, field, resultants, _
                True, acceptedState, trace, combinationBudget:=calculationBudget)
            directSeconds = calculationBudget.ElapsedSeconds
        End If
        combined.StoreCoupledTrace False, trace
        If Not acceptedState Is Nothing Then
            combined.AddState acceptedState
            combined.StoreSectionStateResult acceptedState
            combined.StoreCoupledResultants resultants
        End If
        combined.SetDirectStateMeta meta
        ReportStep meta.ResultComment
        If Len(meta.diagnosticDetails) > 0 Then ReportStep meta.diagnosticDetails
        ReportValue "Расчётное время прямого связанного НДС", FormatNumberInvariant(directSeconds) & " с"
    End If

    If capacityRequested Then
        If Not mCoupledAnalysis Is Nothing And numericalReady Then
            If Not capacityPolicyReady Then
                StoreInvalidCapacity index, capacityPolicyError
                ReportStep capacityPolicyError
            Else
                ReportSection "Предельная нагрузка для связанного сечения"
                If capacity Is Nothing Then
                    Set capacity = mCoupledAnalysis.SolveCapacity(mWorkingLoads(index), mWorkingPaths(index), profile.strengthSpec, _
                        mCapacityInitialLambda, mCapacityMaxLambda, mCapacityToleranceLambda, mCapacitySolverMaxIterations, capacityTrace, _
                        relativeLambdaTolerance:=mCoupledCapacityRelativeTolerance, combinationBudget:=calculationBudget)
                End If
                combined.StoreCoupledTrace True, capacityTrace
                combined.StoreCapacityResult capacity
                Set meta = capacity.ResultMeta
                ReportStep meta.ResultComment
                If Len(meta.diagnosticDetails) > 0 Then ReportStep meta.diagnosticDetails
                If capacity.HasSteelLimitPoint And Not capacity.IsTransverseLimit Then _
                    ReportValue "Множитель предела продольной арматуры", FormatNumberInvariant(capacity.CoupledLimitLambda)
                If capacity.PeakLambda > 0# Then
                    ReportValue "Множитель при максимуме", FormatNumberInvariant(capacity.PeakLambda)
                    ReportValue "Оценка погрешности множителя", FormatNumberInvariant(capacity.PeakAccuracy)
                End If
            End If
        End If
    ElseIf Not capacitySkipped Then
        StoreNotCalculatedCapacity index
    End If
    If Not calculationBudget Is Nothing Then _
        ReportValue "Расчётное время связанного сочетания", FormatNumberInvariant(calculationBudget.ElapsedSeconds) & _
            " с из " & FormatNumberInvariant(calculationBudget.MaximumSeconds) & " с"
    If Not mCoupledAnalysis Is Nothing Then
        Dim assemblyBatches As Long: assemblyBatches = mCoupledAnalysis.FlatAssemblyBatches - assemblyBatchesBefore
        If assemblyBatches > 0 Then ReportValue "Пакетных сборок касательной ASD", CStr(assemblyBatches)
        Dim projections As Long: projections = mCoupledAnalysis.NativeProjectionCalls - projectionsBefore
        If projections > 0 Then ReportValue "Проекций уравнений ASD в библиотеке", CStr(projections)
        Dim spectral As Long: spectral = mCoupledAnalysis.NativeSpectralTangentCalls - spectralBefore
        If spectral > 0 Then ReportValue "Спектральных касательных ASD в библиотеке", CStr(spectral)
        Dim strainBatches As Long: strainBatches = mCoupledAnalysis.NativePointStrainBatches - strainBatchesBefore
        If strainBatches > 0 Then ReportValue "Пакетных вычислений деформаций ASD", CStr(strainBatches)
        Dim projectorSets As Long: projectorSets = mCoupledAnalysis.NativeProjectorSets - projectorSetsBefore
        If projectorSets > 0 Then ReportValue "Наборов спектральных проекторов ASD в библиотеке", CStr(projectorSets)
    End If

    ReportCoupledTransverse acceptedState, capacity

    If profile.CrackWidthEnabled Then
        ReportSection "Проверки трещин по N, Mx и My"
        ReportStep CoupledCrackScope()
        RunCrackWidth index, profile
        combined.crackResult.SetScopeComment CoupledCrackScope()
    End If
End Sub

' Выводит отдельный раздел проверки поперечной арматуры. У предельной точки
' показывает запас хомута и фактические значения на допустимой стороне предела.
Private Sub ReportCoupledTransverse(ByVal state As CSectionStateResult, ByVal capacity As CCapacityResult)
    Dim control As String, utilization As Double, stress As Double, hasState As Boolean, hasLimit As Boolean
    Dim strain As Double, strainLimit As Double
    If Not state Is Nothing Then hasState = state.CopyCoupledTransverseControl(control, utilization, stress, strain, strainLimit)
    If Not capacity Is Nothing Then hasLimit = capacity.IsTransverseLimit
    If Not hasState And Not hasLimit Then Exit Sub
    ReportSection "Поперечная арматура — хомуты и ветви"
    If hasState Then
        ReportValue "Статус по деформации при заданной нагрузке", state.CoupledTransverseStatus
        ReportValue "Контрольная точка", control
        ReportValue "Напряжение вдоль стержня, МПа", FormatNumberInvariant(stress)
        ReportValue "Деформация вдоль стержня", FormatNumberInvariant(strain)
        ReportValue "Предельная деформация своего знака", FormatNumberInvariant(strainLimit)
        ReportValue "Отношение деформации к пределу", FormatNumberInvariant(utilization)
    End If
    If hasLimit Then
        ReportValue "Статус предела поперечной арматуры", capacity.TransverseLimitStatus
        ReportStep capacity.LimitState
        If capacity.HasSteelLimitPoint Then
            ReportValue "Коэффициент запаса хомута на выбранной траектории", FormatNumberInvariant(capacity.CoupledLimitLambda)
            Dim LimitState As CSectionStateResult: Set LimitState = capacity.SteelLimitStateResult
            If Not LimitState Is Nothing Then
                If LimitState.CopyCoupledTransverseControl(control, utilization, stress, strain, strainLimit) Then
                    ReportValue "Контрольная точка при предельной нагрузке", control
                    ReportValue "Напряжение вдоль стержня при предельной нагрузке, МПа", FormatNumberInvariant(stress)
                    ReportValue "Деформация вдоль стержня при предельной нагрузке", FormatNumberInvariant(strain)
                    ReportValue "Предельная деформация своего знака", FormatNumberInvariant(strainLimit)
                    ReportValue "Отношение деформации к пределу при предельной нагрузке", FormatNumberInvariant(utilization)
                End If
            End If
        End If
    End If
End Sub

' Объясняет фактический набор усилий для проверки устойчивости.
Friend Function CoupledStabilityScope() As String
    CoupledStabilityScope = "Область проверки устойчивости по выбранному СП: продольная сила N и изгибающие моменты Mx, My."
End Function

' Объясняет набор усилий и область традиционного расчёта трещин.
Friend Function CoupledCrackScope() As String
    CoupledCrackScope = "Область проверки: нормальные и продольные трещины по N, Mx и My. Для наклонных трещин нет расчётной ширины."
End Function

' Применяет продольный изгиб к нагрузкам сочетания. CStabilityCalculator
' возвращает скорректированные N/Mx/My и поясняющие величины;
' дальнейшие проверки и общие статусы определяет пакетный расчёт.
Private Sub RunStabilityFilter(ByVal index As Long, ByVal valueSet As EMaterialValueSet)
    On Error GoTo Failed

    Dim durationInputError As String
    durationInputError = StabilityDurationInputError(mInputs(index).combinationID)
    If Len(durationInputError) > 0 Then
        mResults(index).SetStabilityMeta InvalidInputMeta(rkStability, durationInputError), durationInputError
        ReportStep "Устойчивость не рассчитана: " & durationInputError
        Exit Sub
    End If

    Dim referenceX As Double
    Dim referenceY As Double
    TransformedReferencePoint valueSet, referenceX, referenceY

    Dim sustainedN As Double
    Dim sustainedMx As Double
    Dim sustainedMy As Double
    StabilityDurationLoadForCombination mInputs(index).combinationID, referenceX, referenceY, _
        sustainedN, sustainedMx, sustainedMy

    Dim stability As CStabilityCalculator
    Set stability = New CStabilityCalculator
    Dim slot As Long
    slot = TransformedReferenceSlot(valueSet)
    If mRunTransformedProperties(slot) Is Nothing Then Set mRunTransformedProperties(slot) = New CSectionPropertiesCalculator
    If mRunConcreteProperties Is Nothing Then Set mRunConcreteProperties = New CSectionPropertiesCalculator
    stability.UseMechanicalPreparation mRunTransformedProperties(slot), mRunConcreteProperties
    Dim loadState As CSectionLoadState
    Set loadState = LoadStateForCombination(index)
    Dim referenceMx As Double
    Dim referenceMy As Double
    referenceMx = loadState.MxAboutPoint(referenceY)
    referenceMy = loadState.MyAboutPoint(referenceX)

    stability.Calculate mSection, mMaterialProvider, valueSet, mStabilityCode, _
        loadState.n, referenceMx, referenceMy, _
        sustainedN, sustainedMx, sustainedMy, _
        mStabilityElementLength, mStabilityMu1, mStabilityMu2, _
        mStabilitySystemType, mStabilityZeroSign1, mStabilityZeroSign2, _
        mStabilityPhiLMode, mStabilityAccidentalEccentricityMode, _
        mStabilityAccidentalEccentricityPlanes, _
        mStabilityAccidentalEccentricityUser1, mStabilityAccidentalEccentricityUser2, _
        mStabilitySP63Ks, mStabilitySP63DeltaEMin, _
        mStabilitySP63DeltaEMax, mStabilitySP35PhiP, _
        mStabilitySP35NOverNcrLimit, mStabilitySP35Table721, mMomentZeroFilter, mStabilitySP35TableInputError

    Dim StabilityMeta As CResultMeta
    Set StabilityMeta = stability.ResultMeta
    mResults(index).StoreStabilityResult StabilityMeta, stability, referenceX, referenceY
    If stability.inputValid And stability.applicable And stability.CheckPassed Then _
        ApplyStabilityDesignLoads index, stability, referenceX, referenceY

    ReportValue "Статус устойчивости", mResults(index).StabilityResult.status
    ReportMetaComment "Комментарий результата устойчивости", mResults(index).StabilityMeta
    ReportValue "Нормативный блок", mReport.StabilityCodeDisplayName(stability.code)
    ReportValue "Материалы для устойчивости", MaterialValueSetToText(valueSet)
    ReportValue "Расчетная ветвь", mReport.StabilityBranchDisplayName(stability.branch)
    ReportValue "Контрольная сила устойчивости", mReport.FormatCompressionForce(stability.CriticalForce)
    ReportValue "Минимальный запас устойчивости", FormatNumberInvariant(stability.ReserveFactor)
    ReportValue "Итоговые N/Mx/My после фильтра", _
        "N=" & mReport.FormatForce(mWorkingLoads(index).n) & "; " & _
        "Mx=" & mReport.FormatMx(mWorkingLoads(index).InternalMx) & "; " & _
        "My=" & mReport.FormatMy(mWorkingLoads(index).InternalMy)
    If Not mReport Is Nothing Then mReport.ReportStabilityDetails mResults(index).StabilityResult
    Exit Sub

Failed:
    If Err.number = 18 Then Err.Raise Err.number, Err.source, Err.description
    mResults(index).SetStabilityMeta InvalidInputMeta(rkStability, Err.description), Err.description
    ReportStep "Устойчивость не рассчитана: " & Err.description
End Sub

' Возвращает ошибку первой сопоставленной строки длительных нагрузок.
' Порядок совпадает с выбором самих усилий: последующая строка с тем же ID
' не должна менять уже выбранную строку, а прошлый запуск сбрасывается Clear.
Private Function StabilityDurationInputError(ByVal combinationID As String) As String
    Dim i As Long
    For i = 1 To mStabilityLoadCount
        If StrComp(mStabilityLoadCombinationID(i), Trim$(combinationID), vbTextCompare) = 0 Then
            StabilityDurationInputError = mStabilityLoadInputError(i)
            Exit Function
        End If
    Next i
End Function

' Берёт постоянную/длительную часть первой строки с нужным номером сочетания.
' Читатель таблицы заранее регистрирует ошибку, если соответствующей строки нет.
Private Sub StabilityDurationLoadForCombination(ByVal combinationID As String, _
        ByVal referenceX As Double, ByVal referenceY As Double, _
        ByRef nValue As Double, ByRef mxValue As Double, ByRef myValue As Double)
    Dim i As Long
    For i = 1 To mStabilityLoadCount
        If StrComp(mStabilityLoadCombinationID(i), Trim$(combinationID), vbTextCompare) = 0 Then
            Dim loadState As CSectionLoadState
            Set loadState = New CSectionLoadState
            loadState.Initialize mStabilityLoadN(i), mStabilityLoadUserMx(i), mStabilityLoadUserMy(i), _
                mLoadReferenceX, mLoadReferenceY, mMomentZeroFilter, mConcreteDepthForMx, mConcreteDepthForMy
            nValue = loadState.n
            mxValue = loadState.MxAboutPoint(referenceY)
            myValue = loadState.MyAboutPoint(referenceX)
            Exit Sub
        End If
    Next i
End Sub

' Заменяет только рабочую нагрузку расчетными усилиями устойчивости. Сам
' CStabilityCalculator работает с моментами относительно центра тяжести
' приведенного сечения, как требуют СП 35/63. Перед НДМ моменты снова
' переносятся к внутренней системе координат элементов.
Private Sub ApplyStabilityDesignLoads(ByVal index As Long, ByVal stability As CStabilityCalculator, _
        ByVal referenceX As Double, ByVal referenceY As Double)
    Dim loadState As CSectionLoadState
    Set loadState = New CSectionLoadState
    loadState.InitializeFromPointMoments stability.designN, stability.designMx, stability.designMy, _
        referenceX, referenceY, mLoadReferenceX, mLoadReferenceY, _
        mMomentZeroFilter, mConcreteDepthForMx, mConcreteDepthForMy

    loadState.SetSpatialComponents mInputs(index).torque, mInputs(index).qx, mInputs(index).qy
    Set mWorkingLoads(index) = loadState
    Dim finalDesignMx As Double
    Dim finalDesignMy As Double
    finalDesignMx = loadState.MxAboutPoint(referenceY) ' В сводку идут отфильтрованные усилия, используемые последующими проверками; момент переносится к выбранному центру.
    finalDesignMy = loadState.MyAboutPoint(referenceX)
    mResults(index).UpdateStabilityDesignLoads loadState.n, finalDesignMx, finalDesignMy, _
        stability.principalAngleRad
End Sub

' Возвращает объект нагрузки LC: он единолично переносит моменты между
' пользовательской точкой, произвольным центром и внутренним началом модели.
Private Function LoadStateForCombination(ByVal index As Long) As CSectionLoadState
    Set LoadStateForCombination = mWorkingLoads(index)
End Function

' Возвращает центр приведенного сечения для проверки относительно выбранного
' набора характеристик. Stability и центральная ветка трещин используют один
' и тот же расчетный смысл: моменты проверяются относительно приведенного
' сечения бетон + арматура, а не только бетонного центра.
Private Sub TransformedReferencePoint(ByVal valueSet As EMaterialValueSet, _
        ByRef referenceX As Double, ByRef referenceY As Double)
    Dim slot As Long
    slot = TransformedReferenceSlot(valueSet)
    If mTransformedReferenceValid(slot) Then
        referenceX = mTransformedReferenceX(slot)
        referenceY = mTransformedReferenceY(slot)
        Exit Sub
    End If

    Dim props As CSectionPropertiesCalculator
    If mExecuting Then
        If mRunTransformedProperties(slot) Is Nothing Then Set mRunTransformedProperties(slot) = New CSectionPropertiesCalculator
        Set props = mRunTransformedProperties(slot)
    Else
        Set props = New CSectionPropertiesCalculator ' При отдельном справочном чтении сохраняем вычисленные координаты центра. Временный объект подготовки в завершённый запуск не возвращаем.
    End If
    props.EnsureTransformed mSection, _
        mMaterialProvider.ConcreteElasticModulusFromValueSet(valueSet), _
        mMaterialProvider.SteelElasticModulusFromValueSet(valueSet)
    referenceX = props.centroidX
    referenceY = props.centroidY
    mTransformedReferenceX(slot) = referenceX
    mTransformedReferenceY(slot) = referenceY
    mTransformedReferenceValid(slot) = True
End Sub

' Удаляет сохранённые центры приведённого сечения при смене модели или материалов.
' Эти координаты зависят от геометрии CSectionModel и выбранных модулей Es/Eb.
Private Sub ClearTransformedReferenceCache()
    Dim i As Long
    For i = 1 To 2
        mTransformedReferenceValid(i) = False
        mTransformedReferenceX(i) = 0#
        mTransformedReferenceY(i) = 0#
        Set mRunTransformedProperties(i) = Nothing
    Next i
    Set mRunConcreteProperties = Nothing
End Sub

' Переводит набор характеристик материалов в маленький индекс кэша.
Private Function TransformedReferenceSlot(ByVal valueSet As EMaterialValueSet) As Long
    If valueSet = mvsSLS Then
        TransformedReferenceSlot = 2
    Else
        TransformedReferenceSlot = 1
    End If
End Function

' Возвращает центр приведенного сечения для распознавания истинного
' центрального растяжения в расчете трещин. Если задана модель
' CrackInitiation, берем ее ValueSet, потому что Ncrc считается через Ared
' и Rbt этой модели; иначе используем модель CrackedState, с которой
' работает текущий расчет трещин.
Private Sub CrackCentralReferencePoint(ByVal profile As CCalculationProfile, _
        ByRef referenceX As Double, ByRef referenceY As Double)
    Dim valueSet As EMaterialValueSet
    valueSet = profile.crackedStateSpec.valueSet
    If Not profile.crackInitiationSpec Is Nothing Then
        If profile.crackInitiationSpec.IsComplete Then valueSet = profile.crackInitiationSpec.valueSet
    End If
    TransformedReferencePoint valueSet, referenceX, referenceY
End Sub

' Возвращает расчетный центр для табличного вывода трещин по конкретному LC.
' Это тот же центр приведенного сечения, относительно которого crack-калькулятор
' распознает центральное растяжение и ищет точку образования нормальной
' трещины.
Private Sub CrackReferencePointForCombination(ByVal index As Long, _
        ByRef referenceX As Double, ByRef referenceY As Double)
    Dim profile As CCalculationProfile
    Set profile = mProfiles.ProfileById(mInputs(index).profileID)
    CrackCentralReferencePoint profile, referenceX, referenceY
End Sub

' Возвращает центр приведенного сечения для расчетов по модели прочности.
' Относительно этой точки таблица прочности показывает N, Mx, My
' в группе "относительно центральных осей приведенного сечения".
Private Sub StrengthReferencePointForCombination(ByVal index As Long, _
        ByRef referenceX As Double, ByRef referenceY As Double)
    Dim profile As CCalculationProfile
    If Not mProfiles.HasProfile(mInputs(index).profileID) Then Exit Sub
    Set profile = mProfiles.ProfileById(mInputs(index).profileID)
    TransformedReferencePoint profile.strengthSpec.valueSet, referenceX, referenceY
End Sub

' Запускает поиск несущей способности для LC.
' Пользовательский столбец LoadPath задает, какие компоненты нагрузки
' умножаются на lambda. Все варианты дальше сводятся к одной математике:
' Target = Offset + lambda*Base для N, Mx и My.
Private Sub RunCapacity(ByVal index As Long, ByVal strengthSpec As CMaterialModelSpec)
    Dim loadPath As CLoadPathDescriptor
    Dim capacityCalculator As CCapacityCalculator
    Dim loadState As CSectionLoadState
    Dim reportText As String

    Set capacityCalculator = New CCapacityCalculator
    ConfigureCapacityCalculator capacityCalculator
    Set loadState = LoadStateForCombination(index)
    Set loadPath = capacityCalculator.BuildLoadPath(mWorkingPaths(index), loadState)
    ReportValue "Путь нагрузки для несущей", IIf(loadPath.HasPath, loadPath.DisplayName, mWorkingPaths(index))

    ReportValue "Стратегия поиска несущей", capacityCalculator.solutionStrategy

    Dim strengthReferenceX As Double
    Dim strengthReferenceY As Double
    StrengthReferencePointForCombination index, strengthReferenceX, strengthReferenceY

    Dim capacityResult As CCapacityResult
    Set capacityResult = capacityCalculator.Calculate(mSection, _
        mMaterialProvider.ConcreteMaterialForEquilibriumFromSpec(strengthSpec), _
        mMaterialProvider.SteelMaterialForEquilibriumFromSpec(strengthSpec), strengthSpec, _
        loadPath, loadState, _
        strengthReferenceX, strengthReferenceY, mLoadReferenceX, mLoadReferenceY, mMomentZeroFilter, _
        mConcreteDepthForMx, mConcreteDepthForMy)

    mResults(index).StoreCapacityResult capacityResult
    If Not capacityResult.SearchExecuted Then
        ReportStep capacityResult.EarlyStopReport(loadPath)
        Exit Sub
    End If

    ReportStep capacityCalculator.SearchPlanReport(loadPath, capacityResult.PureAxialForMethod)
    reportText = capacityResult.MethodChoiceReport(capacityCalculator.solutionStrategy, loadPath)
    If Len(reportText) > 0 Then ReportStep reportText

    ReportValue "Статус несущей способности", mResults(index).StrengthResult.capacity.status
    ReportMetaComment "Комментарий результата несущей", mResults(index).capacityMeta
    ReportValue "Фактический метод несущей", mResults(index).StrengthResult.capacity.SolutionMethod
    ReportValue "lambda несущей", FormatNumberInvariant(mResults(index).StrengthResult.capacity.LambdaCapacity)
    ReportValue "Фактический путь несущей", mResults(index).CapacityPathDisplayName
    ReportBlock "Диагностика поиска несущей способности", capacityResult.DiagnosticLog
    reportText = capacityResult.LastSolverDiagnosticLog
    If Len(reportText) > 0 Then _
        ReportBlock "Итерации внутреннего CSectionSolver для последней capacity-точки", reportText
End Sub

' Решает НДС указанного типа по модели материалов выбранного профиля.
' Начальные приближения, повторные попытки и численное продолжение диаграмм
' обрабатывает общий CStateSolutionRunner.
Private Function RunProfileState(ByVal index As Long, ByVal stateType As ESectionStateType, _
        ByVal materialRole As ECalculationPurpose, ByVal spec As CMaterialModelSpec, _
        Optional ByVal useDiagramExtension As Boolean = True, _
        Optional ByVal mergeIntoDirectStateStatus As Boolean = True) As CStateSolutionRunner
    mResults(index).SetDiagramExtensionEnabled mMaterialProvider.DiagramExtensionEnabled
    Dim effectiveDiagramExtension As Boolean
    effectiveDiagramExtension = (useDiagramExtension And mResults(index).DiagramExtensionEnabled)

    Dim request As CStateRequest
    Set request = New CStateRequest
    request.Initialize stateType, materialRole, spec, mWorkingLoads(index).n, mWorkingLoads(index).InternalMx, mWorkingLoads(index).InternalMy, _
        effectiveDiagramExtension, effectiveDiagramExtension

    Dim provider As CStateProvider
    Set provider = CreateStateProvider(index)

    Dim StateResult As CSectionStateResult
    Set StateResult = provider.GetOrSolve(request)

    Dim runner As CStateSolutionRunner
    Set runner = provider.LastRunner

    If StateResult Is Nothing Then
        If mergeIntoDirectStateStatus Then MergeDirectStateMeta index, _
            MissingStateMeta(runner, "Прямое НДС не получено: решатель не вернул расчетное состояние.")
        ReportStep "Прямое НДС " & SectionStateDisplayName(stateType) & " не вернуло расчетное состояние."
        Set RunProfileState = runner
        Exit Function
    End If

    Dim service As CSectionSolver
    If Not runner Is Nothing Then Set service = runner.ResultSolver
    If stateType = sstStrengthState Then mResults(index).StoreSectionStateResult StateResult, _
        mMaterialProvider.ConcreteMaterialFromSpec(spec), mMaterialProvider.SteelMaterialFromSpec(spec)

    ReportValue "НДС " & SectionStateDisplayName(stateType) & " сошлось", IIf(StateResult.converged, "да", "нет")
    If provider.LastStateWasReused Then
        ReportStep "Прямое НДС " & SectionStateDisplayName(stateType) & " взято из сохранённого результата без повторного решения равновесия."
    ElseIf Not runner Is Nothing Then
        ReportValue "Итераций НДС", CStr(runner.iterations)
        ReportBlock "Сценарий прямого StateSolution", runner.DiagnosticLog
        If Not service Is Nothing Then ReportBlock "Итерации прямого CSectionSolver", service.DiagnosticLog
    End If

    If Not StateResult.converged Then
        If mergeIntoDirectStateStatus Then MergeDirectStateMeta index, StateResult.ResultMeta
        ReportStep "Прямое НДС " & SectionStateDisplayName(stateType) & " не сошлось: " & StateResult.StopReason
        Set RunProfileState = runner
        Exit Function
    End If

    Dim stateStatus As String
    stateStatus = mStatusPolicy.ExternalStatus(StateResult.ResultMeta)
    If StateResult.extensionUsed Or Not StateResult.withinPhysicalRange Then
        If mergeIntoDirectStateStatus Then MergeDirectStateMeta index, StateResult.ResultMeta
        ReportStep "Прямое НДС " & SectionStateDisplayName(stateType) & " найдено, но вышло за физический диапазон диаграммы материала."
    Else
        If mergeIntoDirectStateStatus Then MergeDirectStateMeta index, StateResult.ResultMeta
    End If
    ReportValue "Статус прямого НДС", stateStatus
    ReportMetaComment "Комментарий результата НДС", StateResult.ResultMeta
    ReportValue "Использовано продолжение диаграммы", IIf(StateResult.extensionUsed, "да", "нет")
    Set RunProfileState = runner
End Function

' Выполняет запрошенный профилем расчёт трещин. Сначала проверяет образование
' нормальной трещины и сохраняет пороговую нагрузку, если она найдена.
' Текущее НДС с трещинами по полной нагрузке сочетания рассчитывает всегда:
' оно нужно для продольных трещин и сохранения Results. Ширину определяет
' при наличии трещины либо пригодного текущего НДС с psi_s = 1, если порог
' не найден. Отсутствие текущего НДС делает обе проверки недоступными.
Private Sub RunCrackWidth(ByVal index As Long, ByVal profile As CCalculationProfile)
    Dim crack As CCrackWidthCalculator
    Set crack = New CCrackWidthCalculator
    ConfigureCrackCalculator crack
    ReportStep "Запускается проверка образования нормальной трещины."
    Dim loadState As CSectionLoadState
    Set loadState = LoadStateForCombination(index)
    Dim pathDescriptor As New CLoadPathDescriptor, normalPath As String
    normalPath = pathDescriptor.NormalCrackKey(mWorkingPaths(index), loadState)
    If normalPath <> mWorkingPaths(index) Then _
        ReportStep "Для образования нормальных трещин используются N, Mx и My. Путь " & _
            pathDescriptor.DisplayNameForKey(mWorkingPaths(index)) & " соответствует " & pathDescriptor.DisplayNameForKey(normalPath) & "."
    ReportValue "Путь образования трещины", normalPath
    ReportValue "Стратегия поиска образования трещины", mCrackFormationSolutionStrategy
    If Not mReport Is Nothing Then mReport.ReportCrackFormationSearchStart normalPath

    Dim crackReferenceX As Double
    Dim crackReferenceY As Double
    CrackCentralReferencePoint profile, crackReferenceX, crackReferenceY

    ' Центральная ветка трещин проверяется относительно центра тяжести
    ' приведенного сечения той материальной модели, по которой определяется
    ' Ncrc. Load.ReferenceOffset и сдвиг от бетонного центра учтены внутри
    ' CSectionLoadState, поэтому здесь нет ручной формулы N*dx/dy.
    Dim formationCalculator As CCrackFormationCalculator
    Set formationCalculator = New CCrackFormationCalculator
    ConfigureCrackFormationCalculator formationCalculator, normalPath
    Set formationCalculator.StateProvider = CreateStateProvider(index)
    Dim formationResult As CCrackFormationResult
    Set formationResult = formationCalculator.CheckFormation(mSection, _
        mMaterialProvider, profile.crackedStateSpec, profile.crackInitiationSpec, _
        loadState.n, loadState.InternalMx, loadState.InternalMy, loadState, _
        crackReferenceX, crackReferenceY)
    crack.InitializeForFormation formationResult
    If Not crack.converged Then AppendCrackDiagnostic index, crack
    If Not formationResult.PreCrackState Is Nothing Then mResults(index).AddState formationResult.PreCrackState
    If Not formationResult.PostCrackState Is Nothing Then mResults(index).AddState formationResult.PostCrackState
    ReportValue "Фактический путь образования трещины", formationResult.FormationMethod
    ReportValue "lambda образования трещины", FormatNumberInvariant(formationResult.LambdaCrc)
    ReportValue "Ncrc", mReport.FormatForce(formationResult.FormationNcrc)
    ReportValue "Mxy,crc", mReport.FormatMomentMagnitude(formationResult.Mcrc)
    ReportValue "Причина остановки поиска трещины", crack.StopReason
    If Not mReport Is Nothing Then mReport.ReportCrackFormationChoice formationResult
    ReportBlock "Диагностика образования трещины", formationResult.DiagnosticLog

    ReportStep "Запускается расчёт НДС с трещинами от полной нагрузки сочетания по выбранному профилю."
    Dim runner As CStateSolutionRunner
    Set runner = RunProfileState(index, sstCrackedState, cpCrackedNDS, profile.crackedStateSpec, True, False)
    Dim currentCrackedState As CSectionStateResult
    Set currentCrackedState = mResults(index).StateRepository.FindState(sstCrackedState)

    Dim currentStateMeta As CResultMeta
    Dim crackWidthMetaOverride As CResultMeta
    Dim longitudinalResult As CLongitudinalCrackResult
    Dim blockReason As String
    Dim longitudinalCalculator As CLongitudinalCrackCalculator
    Set longitudinalCalculator = New CLongitudinalCrackCalculator

    If Not CurrentCrackedStateReady(currentCrackedState, runner, currentStateMeta, blockReason) Then
        Set crackWidthMetaOverride = New CResultMeta
        crackWidthMetaOverride.SetBlockedByDependency rkCrackWidth, "CurrentCrackedState", blockReason
        Set longitudinalResult = longitudinalCalculator.BlockedByDependency( _
            "CurrentCrackedState", blockReason, mMaterialProvider.concreteParameters.RbMc2)
        ReportStep "Расчет ширины и продольных трещин не продолжается: " & blockReason
        GoTo ReportCrackResult
    End If

    Set longitudinalResult = longitudinalCalculator.Calculate(currentCrackedState, _
        mMaterialProvider.concreteParameters.RbMc2)
    If Not mReport Is Nothing Then mReport.ReportLongitudinalCrackResult longitudinalResult

    If Not crack.CrackFormed Then
        ReportStep "Ширина раскрытия не считается: нормальная трещина не образуется при текущей нагрузке."
        GoTo ReportCrackResult
    End If

    ReportStep "Запускается расчет ширины раскрытия нормальных трещин."
    If mCrackGeometryQuery Is Nothing Then Set mCrackGeometryQuery = New CSectionGeometryQuery
    crack.Calculate currentCrackedState, mSection, mMaterialProvider, profile.crackedStateSpec, _
        formationResult, loadState, mCrackGeometryQuery
    If Not crack.converged Then AppendCrackDiagnostic index, crack

ReportCrackResult:
    StoreCrackAggregateSnapshot index, crack, formationResult, currentStateMeta, _
        crackWidthMetaOverride, longitudinalResult
    ReportValue "Статус нормальных трещин", mResults(index).NormalCrackStatus
    ReportMetaComment "Комментарий образования трещины", mResults(index).CrackFormationMeta
    ReportMetaComment "Комментарий равновесия CrackedState", mResults(index).CrackCurrentStateMeta
    ReportMetaComment "Комментарий ширины нормальных трещин", mResults(index).CrackWidthMeta
    ReportMetaComment "Комментарий продольных трещин", mResults(index).LongitudinalCrackMeta
    ReportValue "Фактический путь образования трещины", mResults(index).crackResult.formation.FormationMethod
    ReportValue "lambda образования трещины", FormatNumberInvariant(mResults(index).crackResult.formation.LambdaCrc)
    If mResults(index).crackResult.formation.HasLimitPoint Then
        ReportValue "Трещина образована", IIf(mResults(index).crackResult.formation.CrackFormed, "да", "нет")
    Else
        ReportValue "Трещина образована", "пороговая точка не определена; см. результат поиска"
    End If
    ReportValue "a_crc", mReport.FormatLength(mResults(index).crackResult.width.crackWidth)
    ReportValue "psi_s", FormatNumberInvariant(mResults(index).crackResult.width.PsiS)
    ReportValue "As", mReport.FormatArea(mResults(index).crackResult.width.AsTension)
    ReportValue "Abt", mReport.FormatArea(mResults(index).crackResult.width.Abt)
    ReportValue "ds_eq", mReport.FormatLength(mResults(index).crackResult.width.DsEquivalent)
    ReportValue "ls", mReport.FormatLength(mResults(index).crackResult.width.CrackSpacing)
    ReportBlock "Диагностика расчета трещин", crack.DiagnosticLog
End Sub

' После доступных этапов собирает один окончательный результат трещин.
' Использует фактические результаты этапов; числа и статусы прежнего запуска
' как запасные данные не подставляются.
Private Sub StoreCrackAggregateSnapshot(ByVal index As Long, ByVal crack As CCrackWidthCalculator, _
        ByVal formationResult As CCrackFormationResult, _
        ByVal currentStateMeta As CResultMeta, ByVal widthMeta As CResultMeta, _
        ByVal longitudinalResult As CLongitudinalCrackResult)
    Dim widthResult As CCrackWidthResult
    Set widthResult = New CCrackWidthResult
    If widthMeta Is Nothing Then
        widthResult.InitializeFromCalculator crack, crack.ResultMeta, mInputs(index).combinationID
    Else
        widthResult.InitializeFromCalculator crack, widthMeta, mInputs(index).combinationID
    End If

    Dim crackResult As CCrackResult
    Set crackResult = New CCrackResult
    crackResult.Initialize formationResult, currentStateMeta, widthResult, longitudinalResult
    mResults(index).StoreCrackAggregateResult crackResult
End Sub

' Проверяет пригодность текущего НДС с трещинами для нормальных и продольных трещин.
' Если НДС непригодно, возвращает фактическую причину этого этапа,
' а зависимые формулы отдельно отмечаются как недоступные.
Private Function CurrentCrackedStateReady(ByVal StateResult As CSectionStateResult, _
        ByVal runner As CStateSolutionRunner, ByRef currentStateMeta As CResultMeta, _
        ByRef blockReason As String) As Boolean
    Set currentStateMeta = CurrentCrackedStateMeta(StateResult, runner, blockReason)
    If StateResult Is Nothing Then Exit Function
    If Not StateResult.converged Then Exit Function
    If StateResult.extensionUsed Or Not StateResult.withinPhysicalRange Then Exit Function
    CurrentCrackedStateReady = True
End Function

' Возвращает статус текущего НДС с трещинами, даже если CStateProvider
' не создал объект состояния. Так сохраняется исходная причина неудачи
' без подмены её ошибкой формулы ширины трещины.
Private Function CurrentCrackedStateMeta(ByVal StateResult As CSectionStateResult, _
        ByVal runner As CStateSolutionRunner, ByRef blockReason As String) As CResultMeta
    If Not StateResult Is Nothing Then
        Set CurrentCrackedStateMeta = StateResult.ResultMeta
        blockReason = CurrentCrackedStateMeta.ResultComment
        If Len(Trim$(blockReason)) = 0 Then
            If Not StateResult.converged Then blockReason = "Для заданного сочетания не найдено равновесие сечения с трещинами."
            If StateResult.extensionUsed Or Not StateResult.withinPhysicalRange Then _
                blockReason = "НДС с трещинами найдено с выходом за физические пределы диаграмм материалов."
        End If
        Exit Function
    End If

    blockReason = "Текущее НДС для расчета трещин не получено: отсутствует расчетное состояние."
    If Not runner Is Nothing Then
        If Not runner.ResultSolver Is Nothing Then
            If Not runner.ResultSolver.converged Then
                If Len(Trim$(runner.ResultSolver.StopReason)) > 0 Then blockReason = runner.ResultSolver.StopReason
            End If
        End If
    End If

    Set CurrentCrackedStateMeta = MissingStateMeta(runner, blockReason)
End Function

' Создаёт статус для случая, когда обязательное НДС не получено.
' Причина не угадывается по тексту blockReason: фиксируется отсутствие
' состояния, а подробности сохраняются как пояснение и диагностика.
Private Function MissingStateMeta(ByVal runner As CStateSolutionRunner, _
        ByVal blockReason As String) As CResultMeta
    Dim meta As CResultMeta
    Set meta = New CResultMeta

    If Not runner Is Nothing Then
        If Not runner.ResultSolver Is Nothing Then
            If Not runner.ResultSolver.converged Then
                meta.SetSolverFailure runner.ResultSolver.failureCode, rkDirectState, blockReason, _
                    (runner.ResultSolver.iterations > 0)
                Set MissingStateMeta = meta
                Exit Function
            End If
        End If
    End If

    meta.SetResult rsInternalError, rcSolverDidNotReturnState, rkDirectState, blockReason, _
        vbNullString, True, False
    Set MissingStateMeta = meta
End Function

' Записывает в краткий журнал причину неудачи подготовки или расчёта трещин.
' Подробный отчёт содержит отдельный DiagnosticLog; исходная причина этапа
' сохраняется для диагностики и повторяемой проверки результатов.
Private Sub AppendCrackDiagnostic(ByVal index As Long, ByVal crack As CCrackWidthCalculator)
    If crack Is Nothing Then Exit Sub

    mDiagnosticLog = mDiagnosticLog & "combination=" & mInputs(index).combinationID & _
        "; crackStopReason=" & crack.StopReason & vbCrLf
    If Len(crack.DiagnosticLog) > 0 Then
        mDiagnosticLog = mDiagnosticLog & crack.DiagnosticLog
    End If
End Sub

' Объединяет статусы нескольких решений НДС одного сочетания.
' N/A не ухудшает итог, а физический отказ, несходимость и ошибка ввода
' сохраняют соответствующую причину.
Private Sub MergeDirectStateMeta(ByVal index As Long, ByVal meta As CResultMeta)
    mResults(index).MergeDirectStateMeta meta
End Sub

' Останавливает только поиск предела по нулевому выбранному усилию.
' НДС и нормативные проверки продолжаются с полной заданной нагрузкой.
Private Function SkipUnscaledSpatialCapacity(ByVal index As Long, ByVal descriptor As CLoadPathDescriptor) As Boolean
    descriptor.InitializeFromLoadState mWorkingPaths(index), mWorkingLoads(index)
    Dim reason As String: reason = descriptor.MissingSpatialLoadReason
    If Len(reason) = 0 Then Exit Function
    If Len(mInputs(index).loadPathReference) > 0 Then _
        reason = InputDiagnosticText(reason, mInputs(index).loadPathReference, "Параметр LoadPath", mInputs(index).loadPath)
    Dim capacity As New CCapacityResult
    capacity.InitializeSkipped reason, descriptor.key
    mResults(index).StoreCapacityResult capacity
    ReportStep reason
    SkipUnscaledSpatialCapacity = True
End Function

' Отмечает несущую способность как незапрошенную, если её проверка
' не предусмотрена выбранной группой или режимом расчёта.
Private Sub StoreNotCalculatedCapacity(ByVal index As Long)
    Dim capacityResult As CCapacityResult
    Set capacityResult = New CCapacityResult
    capacityResult.InitializeNotRequested "Проверка несущей способности не запрошена профилем."
    mResults(index).StoreCapacityResult capacityResult
End Sub

' Сохраняет ошибку ввода через общий объект результата несущей способности.
' Даже если сочетание отклонено до решения НДС, этот раздел Results
' получает статус и пояснение тем же способом, что обычный расчёт предела.
Private Sub StoreInvalidCapacity(ByVal index As Long, ByVal reason As String)
    Dim capacityResult As CCapacityResult
    Set capacityResult = New CCapacityResult
    capacityResult.InitializeInvalidInput reason, CAPACITY_PATH_NONE
    mResults(index).StoreCapacityResult capacityResult
End Sub

' Создаёт статус проверки, отключённой профилем. Это не физическая
' неприменимость и не неудачная попытка расчёта: проверка не запускалась.
Private Function NotRequestedMeta(ByVal resultKind As EResultKind) As CResultMeta
    Dim meta As CResultMeta
    Set meta = New CResultMeta
    meta.SetNotRequested resultKind
    Set NotRequestedMeta = meta
End Function

' Создаёт статус и пояснение ошибки пользовательских данных или настроек.
Private Function InvalidInputMeta(ByVal resultKind As EResultKind, _
        ByVal reason As String) As CResultMeta
    Dim meta As CResultMeta
    Set meta = New CResultMeta
    meta.SetResult rsInvalidInput, rcInvalidInput, resultKind, reason
    Set InvalidInputMeta = meta
End Function

' Сохраняет InvalidInput для выбранного сочетания и не передаёт его в решатель.
' Причина выводится в таблице, а остальные сочетания продолжают рассчитываться.
Private Sub MarkInvalid(ByVal index As Long, ByVal reason As String)
    If Len(Trim$(reason)) = 0 Then reason = "Некорректное сочетание нагрузок."
    mResults(index).SetProfileId mInputs(index).profileID
    mResults(index).SetWorkflowMeta InvalidInputMeta(rkGeneric, reason)
    If mProfiles.HasProfile(mInputs(index).profileID) Then ' Ошибка одной строки относится только к запрошенным проверкам. Неизвестный профиль не дает права выдумывать набор активных расчетов.
        Dim profile As CCalculationProfile
        Set profile = mProfiles.ProfileById(mInputs(index).profileID)
        If profile.StrengthDirectStateEnabled Then mResults(index).SetDirectStateMeta InvalidInputMeta(rkDirectState, reason)
        If profile.StrengthCapacityEnabled Then StoreInvalidCapacity index, reason
        If profile.StabilityEnabled Then mResults(index).SetStabilityMeta InvalidInputMeta(rkStability, reason), reason
        If profile.CrackWidthEnabled Then mResults(index).crackResult.SetInputFailure reason
    End If
    If Not mMaterialProvider Is Nothing Then
        mResults(index).SetDiagramExtensionEnabled mMaterialProvider.DiagramExtensionEnabled
    End If
    AppendDiagnostic index
End Sub

' Передаёт CCapacityCalculator общие настройки поиска предела и решения равновесия.
' Физические пределы материалов тот получает из диаграмм выбранного профиля.
Private Sub ConfigureCapacityCalculator(ByVal calculator As CCapacityCalculator)
    calculator.ConfigureSearch mCapacityInitialLambda, mCapacitySolutionStrategy, _
        mCapacitySearchMethod, mCapacityMaxLambda, mCapacityToleranceLambda, _
        mCapacityToleranceStrain, mCapacityMaxRetries, mCapacityBaseLoadSteps, _
        mCapacitySolverMaxIterations
    calculator.ConfigureEquilibriumSolver mSolverToleranceN, mSolverToleranceMx, _
        mSolverToleranceMy, mSolverMethod, mSolverSecantMaxRestarts, _
        DetailedDiagnosticsEnabled()
End Sub

' Создаёт CStateProvider для одного сочетания и подключает хранилище его НДС.
' По запросу он возвращает пригодное прежнее состояние или решает равновесие заново.
Private Function CreateStateProvider(ByVal index As Long) As CStateProvider
    Dim provider As CStateProvider
    Set provider = New CStateProvider
    provider.Initialize mSection, mMaterialProvider, mResults(index).StateRepository
    ConfigureStateProvider provider
    Set CreateStateProvider = provider
End Function

' Передаёт CStateProvider прочитанные численные настройки НДС,
' которые применяются общим CStateSolutionRunner ко всем запрашиваемым состояниям.
Private Sub ConfigureStateProvider(ByVal provider As CStateProvider)
    provider.loadSteps = mSolverLoadSteps
    provider.SolverMethod = mSolverMethod
    provider.maxIterations = mSolverMaxIterations
    provider.toleranceN = mSolverToleranceN
    provider.toleranceMx = mSolverToleranceMx
    provider.toleranceMy = mSolverToleranceMy
    provider.SecantMaxRestarts = mSolverSecantMaxRestarts
    provider.DiagnosticsEnabled = DetailedDiagnosticsEnabled()
End Sub

' Передаёт параметры подготовки области и формулы ширины трещины.
' Их допустимость проверяет сам расчёт ширины; текущее НДС и его численные
' настройки подготавливаются отдельным объектом решения.
Private Sub ConfigureCrackCalculator(ByVal crack As CCrackWidthCalculator)
    crack.StandardCode = mCrackStandardCode
    crack.SP35GroupGapTolerance = mCrackSP35GroupGap
    crack.SP35RowTolerance = mCrackSP35RowTolerance
    crack.SP35NeighborRatioLimit = mCrackSP35NeighborRatioLimit
    crack.SP35RadiusDiameterMode = mCrackSP35DiameterMode
    crack.SP35InteractionRadiusMode = mCrackSP35RadiusMode
    crack.SP35RebarProfile = mCrackSP35RebarProfile
    crack.AllowableCrackWidth = mCrackAllowable
    crack.psiMode = mCrackPsiMode
    crack.sigmaSCrcAveragingMode = mCrackSigmaSCrcAveragingMode
    crack.Phi1 = mCrackPhi1
    crack.Phi2 = mCrackPhi2
    crack.phi3Mode = mCrackPhi3Mode
    crack.Phi3 = mCrackPhi3
    crack.PsiS = mCrackPsiS
    crack.TensionZoneMode = mCrackTensionZoneMode
    crack.coverMode = mCrackCoverDistanceMode
    crack.DiagnosticsEnabled = DetailedDiagnosticsEnabled()
End Sub

' Передаёт численные настройки расчёту образования трещины.
' Расчёт ширины не выбирает траекторию нагрузки и не ищет состояния
' до и после образования трещины.
Private Sub ConfigureCrackFormationCalculator(ByVal formation As CCrackFormationCalculator, ByVal normalPath As String)
    formation.CrackFormationPath = normalPath
    formation.CrackFormationSolutionStrategy = mCrackFormationSolutionStrategy
    formation.lambdaTolerance = mCrackToleranceLambda
    formation.SolverLoadSteps = mSolverLoadSteps
    formation.SolverMethod = mSolverMethod
    formation.SolverMaxIterations = mSolverMaxIterations
    formation.SolverToleranceN = mSolverToleranceN
    formation.SolverToleranceMx = mSolverToleranceMx
    formation.SolverToleranceMy = mSolverToleranceMy
    formation.SolverSecantMaxRestarts = mSolverSecantMaxRestarts
    formation.DiagnosticsEnabled = DetailedDiagnosticsEnabled()
End Sub

' Проверяет, нужен ли подробный журнал внутренних итераций.
' Краткая сводка по сочетаниям всегда остаётся в памяти для тестов и диагностики, но
' тяжелые строки CSectionSolver/CCapacitySolver/CCrackWidthCalculator имеют
' смысл только тогда, когда пользователь включил txt-отчет выполнения.
Private Function DetailedDiagnosticsEnabled() As Boolean
    If mReport Is Nothing Then Exit Function
    DetailedDiagnosticsEnabled = mReport.enabled
End Function

' Проверяет готовность к запуску расчётов: модель сечения
' и хотя бы одно сочетание нагрузок уже должны быть заданы.
Private Sub ValidateReady()
    If mSection Is Nothing Then Err.Raise vbObjectError + 3920, "CBatchSectionCalculator", "Пакетный расчетчик не инициализирован моделью сечения."
    If mMaterialProvider Is Nothing Then Err.Raise vbObjectError + 3922, "CBatchSectionCalculator", "Пакетный расчетчик не инициализирован поставщиком материалов."
    If mProfiles Is Nothing Then Err.Raise vbObjectError + 3923, "CBatchSectionCalculator", "Каталог расчетных профилей не загружен."
    If mCount <= 0 Then Err.Raise vbObjectError + 3921, "CBatchSectionCalculator", "Не задано ни одного сочетания нагрузок."
End Sub

' Сбрасывает все результаты одной строки перед повторным расчетом LC.
' Входные усилия и комментарий не трогаются.
Private Sub ClearResultRow(ByVal index As Long)
    Set mResults(index) = New CCombinationResult ' Прежний результат мог быть передан классу записи на лист или другому потребителю. Новый запуск создаёт отдельный объект, не меняя уже выданный результат.
    mResults(index).Clear CAPACITY_PATH_NONE
    mResults(index).SetDirectStateMeta NotRequestedMeta(rkDirectState)
    mResults(index).SetStabilityMeta NotRequestedMeta(rkStability)
    mResults(index).crackResult.SetNotRequested
    mResults(index).SetProfileId mInputs(index).profileID
End Sub

' Добавляет строку в краткий журнал пакетного расчёта.
' Подробные итерации численного решения сохраняются отдельно.
Private Sub AppendDiagnostic(ByVal index As Long)
    mDiagnosticLog = mDiagnosticLog & "combination=" & mInputs(index).combinationID & _
        "; OverallStatus=" & mResults(index).status & _
        "; DirectStateStatus=" & mResults(index).StrengthResult.DirectState.status & _
        "; ExtensionUsed=" & CStr(mResults(index).extensionUsed) & _
        "; CapacityStatus=" & mResults(index).StrengthResult.capacity.status & _
        "; CrackStatus=" & mResults(index).NormalCrackStatus & _
        "; LongitudinalCrackStatus=" & mResults(index).crackResult.longitudinal.status & _
        "; LongitudinalCrackUtil=" & FormatNumberInvariant(mResults(index).crackResult.longitudinal.utilization) & _
        "; StabilityStatus=" & mResults(index).StabilityResult.status & _
        "; StabilityUtil=" & FormatNumberInvariant(mResults(index).StabilityResult.utilization) & _
        "; governingUtil=" & FormatNumberInvariant(mResults(index).GoverningUtil) & vbCrLf
End Sub

' Добавляет краткий итог сочетания в подробный отчёт выполнения.
' Основная сводка остаётся на Results; отчёт показывает ход расчёта.
Private Sub ReportCombinationSummary(ByVal index As Long)
    ReportValue "Итоговый статус", mResults(index).status
    ReportValue "Статус прямого НДС", mResults(index).StrengthResult.DirectState.status
    ReportValue "Использовано продолжение диаграммы", mReport.YesNoRu(mResults(index).extensionUsed)
    ReportValue "Статус несущей способности", mResults(index).StrengthResult.capacity.status
    ReportValue "Статус нормальных трещин", mResults(index).NormalCrackStatus
    ReportValue "Статус продольных трещин", mResults(index).crackResult.longitudinal.status
    ReportValue "Использование по продольным трещинам", FormatNumberInvariant(mResults(index).crackResult.longitudinal.utilization)
    ReportValue "Статус устойчивости", mResults(index).StabilityResult.status
    ReportValue "Использование устойчивости", FormatNumberInvariant(mResults(index).StabilityResult.utilization)
    ReportValue "Определяющее использование", FormatNumberInvariant(mResults(index).GoverningUtil)
    ReportMetaComment "Итоговый комментарий", mResults(index).OverallMeta
End Sub

' Добавляет заголовок раздела в текстовый отчёт выполнения, если он включён.
Private Sub ReportSection(ByVal title As String)
    If mReport Is Nothing Then Exit Sub
    If Not mReport.enabled Then Exit Sub
    mReport.AddSection title
End Sub

' Добавляет название выполняемого этапа в отчёт, чтобы пользователь видел,
' какая проверка запускается сейчас.
Private Sub ReportStep(ByVal text As String)
    If mReport Is Nothing Then Exit Sub
    If Not mReport.enabled Then Exit Sub
    mReport.AddStep text
End Sub

' Добавляет параметр и его значение в отчёт, если отчёт включён.
' Вызывающему расчёту отдельно проверять эту настройку не требуется.
Private Sub ReportValue(ByVal label As String, ByVal valueText As String)
    If mReport Is Nothing Then Exit Sub
    If Not mReport.enabled Then Exit Sub
    mReport.AddValue label, valueText
End Sub

' Добавляет готовое пояснение ResultMeta нужной проверки в отчёт выполнения.
' Причины уже сформированы расчётом и при записи заново не собираются.
Private Sub ReportMetaComment(ByVal label As String, ByVal meta As CResultMeta)
    If meta Is Nothing Then Exit Sub
    If Len(Trim$(meta.ResultComment)) = 0 Then Exit Sub
    ReportValue label, meta.ResultComment
End Sub

' Добавляет многострочную диагностику в отчёт, предварительно
' преобразуя служебные записи решателя в понятный текст.
Private Sub ReportBlock(ByVal title As String, ByVal body As String)
    If mReport Is Nothing Then Exit Sub
    If Not mReport.enabled Then Exit Sub
    mReport.AddDiagnosticBlock title, body
End Sub

' Выбирает определяющее сочетание прочности по минимальному положительному запасу.
' Общий выбор Worst по General.WorstCombinationCriterion выполняется отдельно.
Private Function IsBetterGoverningCandidate(ByVal candidateIndex As Long, ByVal currentIndex As Long) As Boolean
    Dim candidateSafety As Double
    Dim currentSafety As Double
    candidateSafety = StrengthSafetyFactorForGoverning(candidateIndex)
    currentSafety = StrengthSafetyFactorForGoverning(currentIndex)

    If candidateSafety <= 0# Then
        IsBetterGoverningCandidate = False
    ElseIf currentSafety <= 0# Then
        IsBetterGoverningCandidate = True
    Else
        IsBetterGoverningCandidate = (candidateSafety < currentSafety)
    End If
End Function

' Возвращает прочностной запас LC как найденный множитель lambda.
' Для любого LoadPath множитель одинаково характеризует запас выбранной
' траектории: lambda*Mx, lambda*My, lambda*Mxy, lambda*N или lambda*NMxy.
Private Function StrengthSafetyFactorForGoverning(ByVal index As Long) As Double
    StrengthSafetyFactorForGoverning = mResults(index).StrengthResult.capacity.ReserveFactor
End Function

' Сравнивает только запасы по раскрытию трещин. Нулевой запас означает, что
' проверка трещин для LC не считалась или ширина раскрытия равна нулю.
Private Function IsBetterCrackGoverningCandidate(ByVal candidateIndex As Long, ByVal currentIndex As Long) As Boolean
    Dim candidateSafety As Double
    Dim currentSafety As Double
    candidateSafety = CrackSafetyFactorForGoverning(candidateIndex)
    If candidateSafety <= 0# Then Exit Function

    If currentIndex <= 0 Then
        IsBetterCrackGoverningCandidate = True
    Else
        currentSafety = CrackSafetyFactorForGoverning(currentIndex)
        IsBetterCrackGoverningCandidate = (currentSafety <= 0# Or candidateSafety < currentSafety)
    End If
End Function

' Возвращает запас по трещинам как величину, обратную использованию.
Private Function CrackSafetyFactorForGoverning(ByVal index As Long) As Double
    CrackSafetyFactorForGoverning = mResults(index).crackResult.width.ReserveFactor
End Function

' Выбирает сочетание Worst для верхней сводки по пользовательскому критерию.
' Его же используют схема Excel и экспорт AutoCAD
' при Output.CombinationMode = Worst.
Private Sub SelectWorstCombination()
    Dim i As Long
    mWorstCombinationIndex = 0
    For i = 1 To mCount
        If mInputs(i).inputValid Then
            If IsBetterWorstCandidate(i, mWorstCombinationIndex) Then mWorstCombinationIndex = i
        End If
    Next i
    If mWorstCombinationIndex <= 0 Then
        If mGoverningCombinationIndex > 0 Then
            mWorstCombinationIndex = mGoverningCombinationIndex
        Else
            For i = 1 To mCount
                If mInputs(i).inputValid Then
                    mWorstCombinationIndex = i
                    Exit For
                End If
            Next i
        End If
    End If
End Sub

' Сравнивает LC по минимальному положительному запасу выбранного типа.
' Нулевой запас означает, что соответствующая проверка для LC не применялась
' или не дала физически интерпретируемого результата.
Private Function IsBetterWorstCandidate(ByVal candidateIndex As Long, ByVal currentIndex As Long) As Boolean
    Dim candidateSafety As Double
    Dim currentSafety As Double
    candidateSafety = mResults(candidateIndex).ReserveForCriterion(mWorstCombinationCriterion)
    If candidateSafety <= 0# Then Exit Function

    If currentIndex <= 0 Then
        IsBetterWorstCandidate = True
    Else
        currentSafety = mResults(currentIndex).ReserveForCriterion(mWorstCombinationCriterion)
        IsBetterWorstCandidate = (currentSafety <= 0# Or candidateSafety < currentSafety)
    End If
End Function

' Форматирует число с точкой как десятичным разделителем для диагностической строки.
Private Function FormatNumberInvariant(ByVal value As Double) As String
    FormatNumberInvariant = Replace$(format$(value, "0.############"), ",", ".")
End Function

' Сколько сочетаний реально добавлено в пакет.
Public Property Get count() As Long
    count = mCount
End Property

' Исходные данные LC, прочитанные из фактических строк rngLoadCombinations.
Public Property Get combinationID(ByVal index As Long) As String
    combinationID = mInputs(index).combinationID
End Property

' Возвращает номер строки сочетания в данных rngLoadCombinations, начиная с 1.
' Это номер для записи Results; внутренний номер рассчитанного сочетания
' может отличаться из-за пропущенных пустых строк.
Public Property Get SourceDataOffset(ByVal index As Long) As Long
    SourceDataOffset = mInputs(index).SourceDataOffset
End Property

' Возвращает сохранённое место задания нагрузок; адрес получает ридер исходной таблицы.
' Для программно заданного сочетания возвращается пустая строка, адрес не выдумывается.
Public Property Get sourceReference(ByVal index As Long) As String
    sourceReference = mInputs(index).sourceReference
End Property

' Сопоставляет переданный расчётом ключ параметра с сохранённым местом его задания.
' Неизвестный ключ остаётся без адреса, чтобы не указывать пользователю постороннюю ячейку.
Public Function SettingLocation(ByVal key As String) As String
    If mSettingLocations Is Nothing Then Exit Function
    If mSettingLocations.Exists(key) Then SettingLocation = mSettingLocations(key)
End Function

' Разрешает ключи параметров по сохранённому снимку. Сводки и итоговое сообщение
' используют один способ сопоставления, не ищут ключи в тексте причины и не читают Excel.
Public Function SettingReferences(ByVal sourceKeys As String) As String
    Dim key As Variant, location As String
    If Len(sourceKeys) = 0 Then Exit Function
    For Each key In split(sourceKeys, ";")
        location = SettingLocation(Trim$(CStr(key)))
        If Len(location) > 0 Then
            If Len(SettingReferences) > 0 Then SettingReferences = SettingReferences & " "
            SettingReferences = SettingReferences & Trim$(CStr(key)) & ": " & location & "."
        End If
    Next key
End Function

' Исходные данные LC, прочитанные из фактических строк rngLoadCombinations.
Public Property Get CombinationName(ByVal index As Long) As String
    CombinationName = mInputs(index).comment
End Property

' Возвращает имя профиля из исходной строки до выполнения расчёта.
' Подготовка таблиц Results использует этот ввод, а не ещё пустые результаты.
Public Property Get InputProfileId(ByVal index As Long) As String
    InputProfileId = mInputs(index).profileID
End Property

' Возвращает путь из исходной строки до выполнения расчёта.
Friend Property Get InputLoadPath(ByVal index As Long) As String
    InputLoadPath = mInputs(index).loadPath
End Property

' Возвращает рабочую продольную силу текущего расчёта, Н; исходная строка сочетания сохраняется.
Public Property Get n(ByVal index As Long) As Double
    n = mWorkingLoads(index).n
End Property

' Показывает, что исходная строка усилий прочитана без ошибки ввода.
' Нулевые заглушки ошибочной строки не выдаются за заданные нагрузки.
Public Property Get OriginalLoadsAvailable(ByVal index As Long) As Boolean
    OriginalLoadsAvailable = mInputs(index).inputValid
End Property

' Возвращает заданную N до фильтров и продольного изгиба, во внутренних Н.
Public Property Get OriginalN(ByVal index As Long) As Double
    OriginalN = mInputs(index).n
End Property

' Возвращает заданный Mx в пользовательской точке до фильтров, Н*мм.
Public Property Get OriginalMx(ByVal index As Long) As Double
    OriginalMx = mInputs(index).mx
End Property

' Возвращает заданный My в пользовательской точке до фильтров, Н*мм.
Public Property Get OriginalMy(ByVal index As Long) As Double
    OriginalMy = mInputs(index).my
End Property

' Определяет, требуется ли связанное решение для фактически заданных усилий.
Public Function HasSpatialLoads(ByVal index As Long) As Boolean
    HasSpatialLoads = (mInputs(index).torque <> 0# Or mInputs(index).qx <> 0# Or mInputs(index).qy <> 0#)
End Function

' Возвращает три новые компоненты из исходной строки во внутренних единицах.
Public Sub OriginalSpatialLoads(ByVal index As Long, ByRef torque As Double, ByRef qx As Double, ByRef qy As Double)
    torque = mInputs(index).torque: qx = mInputs(index).qx: qy = mInputs(index).qy
End Sub

' Возвращает рабочий момент Mx относительно начала координат модели, Н*мм.
Public Property Get mx(ByVal index As Long) As Double
    mx = mWorkingLoads(index).InternalMx
End Property

' Возвращает рабочий момент My относительно начала координат модели, Н*мм.
Public Property Get my(ByVal index As Long) As Double
    my = mWorkingLoads(index).InternalMy
End Property

' Возвращает рабочий момент Mx в пользовательской точке приложения нагрузки, Н*мм.
Public Property Get UserMx(ByVal index As Long) As Double
    UserMx = mWorkingLoads(index).LoadPointMx
End Property

' Возвращает рабочий момент My в пользовательской точке приложения нагрузки, Н*мм.
Public Property Get UserMy(ByVal index As Long) As Double
    UserMy = mWorkingLoads(index).LoadPointMy
End Property

' X точки приложения нагрузки относительно расчетной модели, мм.
Public Property Get loadReferenceX() As Double
    loadReferenceX = mLoadReferenceX
End Property

' Y точки приложения нагрузки относительно расчетной модели, мм.
Public Property Get loadReferenceY() As Double
    loadReferenceY = mLoadReferenceY
End Property

' Смещение точки нагрузки от центра тяжести бетонного сечения по X, мм.
Public Property Get LoadReferenceOffsetX() As Double
    LoadReferenceOffsetX = mLoadReferenceOffsetX
End Property

' Смещение точки нагрузки от центра тяжести бетонного сечения по Y, мм.
Public Property Get LoadReferenceOffsetY() As Double
    LoadReferenceOffsetY = mLoadReferenceOffsetY
End Property

' Геометрическая длина элемента l, мм.
Public Property Get StabilityElementLength() As Double
    StabilityElementLength = mStabilityElementLength
End Property

' Коэффициент расчетной длины для первой главной плоскости.
Public Property Get StabilityMu1() As Double
    StabilityMu1 = mStabilityMu1
End Property

' Коэффициент расчетной длины для второй главной плоскости.
Public Property Get StabilityMu2() As Double
    StabilityMu2 = mStabilityMu2
End Property

' Возвращает общий объект результатов сочетания для чтения.
' Отдельные копии всех численных полей в пакетном расчёте не хранятся.
Public Property Get ResultAt(ByVal index As Long) As CCombinationResult
    If index < 1 Or index > mCount Then Err.Raise vbObjectError + 3943, _
        "CBatchSectionCalculator", "Номер результата сочетания вне диапазона пакета."
    mResults(index).Freeze
    Set ResultAt = mResults(index)
End Property

' Возвращает Mx после учёта устойчивости в пользовательской точке приложения нагрузки, Н*мм.
Public Property Get StabilityLoadPointMx(ByVal index As Long) As Double
    StabilityLoadPointMx = mWorkingLoads(index).LoadPointMx
End Property

' Возвращает My после устойчивости в пользовательской точке задания нагрузки.
Public Property Get StabilityLoadPointMy(ByVal index As Long) As Double
    StabilityLoadPointMy = mWorkingLoads(index).LoadPointMy
End Property

' Возвращает пользовательский предел N/Ncr для СП 35. Он же указывается
' в заголовках Results, чтобы формула запаса соответствовала настройке Config.
Public Property Get StabilitySP35NOverNcrLimit() As Double
    StabilitySP35NOverNcrLimit = mStabilitySP35NOverNcrLimit
End Property

' Усилия трещин относятся к сохраненной нагрузке LC после устойчивости.
' Продольная сила не зависит от точки приведения.
Public Property Get CrackReferenceN(ByVal index As Long) As Double
    CrackReferenceN = LoadStateForCombination(index).n
End Property

' Переносит Mx в принятую для трещин точку; добавка определяется N и ее Y.
Public Property Get CrackReferenceMx(ByVal index As Long) As Double
    Dim referenceX As Double
    Dim referenceY As Double
    CrackReferencePointForCombination index, referenceX, referenceY
    CrackReferenceMx = LoadStateForCombination(index).MxAboutPoint(referenceY)
End Property

' Переносит My в принятую для трещин точку; добавка определяется N и ее X.
Public Property Get CrackReferenceMy(ByVal index As Long) As Double
    Dim referenceX As Double
    Dim referenceY As Double
    CrackReferencePointForCombination index, referenceX, referenceY
    CrackReferenceMy = LoadStateForCombination(index).MyAboutPoint(referenceX)
End Property

' Усилие N в принятой точке приложения для проверки трещинообразования, Н.
Public Property Get CrackLoadPointN(ByVal index As Long) As Double
    CrackLoadPointN = LoadStateForCombination(index).n
End Property

' Усилие Mx в принятой точке приложения для проверки трещинообразования, Н·мм.
Public Property Get CrackLoadPointMx(ByVal index As Long) As Double
    CrackLoadPointMx = LoadStateForCombination(index).LoadPointMx
End Property

' Усилие My в принятой точке приложения для проверки трещинообразования, Н·мм.
Public Property Get CrackLoadPointMy(ByVal index As Long) As Double
    CrackLoadPointMy = LoadStateForCombination(index).LoadPointMy
End Property

' Возвращает подготовку диаграмм материалов для прочности, образования трещины и НДС с
' трещинами.
Public Property Get CrackSteelElasticModulus() As Double
    CrackSteelElasticModulus = mMaterialProvider.SteelElasticModulus(cpCrackedNDS)
End Property

' Предельная сжатая деформация бетона именно для модели прочности.
Public Function StrengthConcreteCompressionLimitForCombination(ByVal index As Long) As Double
    Dim spec As CMaterialModelSpec
    Set spec = StrengthMaterialSpecForCombination(index)
    If Not spec Is Nothing Then StrengthConcreteCompressionLimitForCombination = mMaterialProvider.ConcreteCompressionLimitFromSpec(spec)
End Function

' Предельная растянутая деформация бетона именно для модели прочности.
Public Function StrengthConcreteTensionLimitForCombination(ByVal index As Long) As Double
    Dim spec As CMaterialModelSpec
    Set spec = StrengthMaterialSpecForCombination(index)
    If Not spec Is Nothing Then StrengthConcreteTensionLimitForCombination = mMaterialProvider.ConcreteTensionLimitFromSpec(spec)
End Function

' Показывает, учитывает ли модель прочности растяжение бетона и нужно ли выводить его предел.
Public Function StrengthConcreteTensionLimitEnabledForCombination(ByVal index As Long) As Boolean
    Dim spec As CMaterialModelSpec
    Set spec = StrengthMaterialSpecForCombination(index)
    If Not spec Is Nothing Then StrengthConcreteTensionLimitEnabledForCombination = mMaterialProvider.ConcreteTensionLimitEnabledFromSpec(spec)
End Function

' Предельная сжатая деформация арматуры именно для модели прочности.
Public Function StrengthSteelCompressionLimitForCombination(ByVal index As Long) As Double
    Dim spec As CMaterialModelSpec
    Set spec = StrengthMaterialSpecForCombination(index)
    If Not spec Is Nothing Then StrengthSteelCompressionLimitForCombination = mMaterialProvider.SteelCompressionLimitFromSpec(spec)
End Function

' Предельная растянутая деформация арматуры именно для модели прочности.
Public Function StrengthSteelTensionLimitForCombination(ByVal index As Long) As Double
    Dim spec As CMaterialModelSpec
    Set spec = StrengthMaterialSpecForCombination(index)
    If Not spec Is Nothing Then StrengthSteelTensionLimitForCombination = mMaterialProvider.SteelTensionLimitFromSpec(spec)
End Function

' Возвращает фактические параметры материалов для подробной таблицы прочности.
' Сначала берёт их из сохранённого НДС. Если состояния нет, использует профиль
' для вывода пределов в строках, где расчёт не запускался или завершился ошибкой.
Private Function StrengthMaterialSpecForCombination(ByVal index As Long) As CMaterialModelSpec
    Dim StateResult As CSectionStateResult
    Set StateResult = mResults(index).StateRepository.FindState(sstStrengthState)
    If StateResult Is Nothing Then Set StateResult = mResults(index).StateRepository.FindState(sstCapacityState)
    If Not StateResult Is Nothing Then
        Set StrengthMaterialSpecForCombination = StateResult.materialSpec
        Exit Function
    End If

    Dim profile As CCalculationProfile
    If mProfiles.HasProfile(mInputs(index).profileID) Then
        Set profile = mProfiles.ProfileById(mInputs(index).profileID)
        If Not profile Is Nothing Then Set StrengthMaterialSpecForCombination = profile.strengthSpec
    End If
End Function

' Возвращает индекс, ID и подпись сочетания, определяющего итог прочностного
' расчета. До выбора такого сочетания индекс равен нулю, строки остаются пустыми.
Public Property Get GoverningCombinationIndex() As Long
    GoverningCombinationIndex = mGoverningCombinationIndex
End Property

' Возвращает номер сочетания, определяющего результат проверки прочности.
Public Property Get GoverningCombinationID() As String
    If mGoverningCombinationIndex > 0 Then GoverningCombinationID = mInputs(mGoverningCombinationIndex).combinationID
End Property

' Возвращает имя определяющего сочетания для общей сводки пакетного расчёта.
Public Property Get GoverningCombinationName() As String
    If mGoverningCombinationIndex > 0 Then GoverningCombinationName = mInputs(mGoverningCombinationIndex).comment
End Property

' Возвращает данные сочетания с определяющим результатом проверки трещин.
' Отсутствие выбранного сочетания обозначается нулевым индексом и пустыми строками.
Public Property Get CrackGoverningCombinationIndex() As Long
    CrackGoverningCombinationIndex = mCrackGoverningCombinationIndex
End Property

' Индекс LC с минимальным запасом по раскрытию трещин.
Public Property Get CrackGoverningCombinationID() As String
    If mCrackGoverningCombinationIndex > 0 Then CrackGoverningCombinationID = mInputs(mCrackGoverningCombinationIndex).combinationID
End Property

' Возвращает имя сочетания с минимальным запасом по раскрытию трещин.
Public Property Get CrackGoverningCombinationName() As String
    If mCrackGoverningCombinationIndex > 0 Then CrackGoverningCombinationName = mInputs(mCrackGoverningCombinationIndex).comment
End Property

' Возвращает данные худшего сочетания по настроенному итоговому критерию.
' Этот выбор может отличаться от определяющего сочетания отдельного раздела.
Public Property Get WorstCombinationIndex() As Long
    WorstCombinationIndex = mWorstCombinationIndex
End Property

' Возвращает номер сочетания Worst по выбранному критерию общей сводки.
Public Property Get WorstCombinationID() As String
    If mWorstCombinationIndex > 0 Then WorstCombinationID = mInputs(mWorstCombinationIndex).combinationID
End Property

' Возвращает имя сочетания Worst по выбранному критерию общей сводки.
Public Property Get WorstCombinationName() As String
    If mWorstCombinationIndex > 0 Then WorstCombinationName = mInputs(mWorstCombinationIndex).comment
End Property

' Возвращает критерий выбора определяющего сочетания: деформации, несущая способность, трещины
' или устойчивость.
Public Property Get WorstCombinationCriterion() As String
    WorstCombinationCriterion = mWorstCombinationCriterion
End Property

' Возвращает число вызовов CSectionSolver.Solve во всём пакетном расчёте.
Public Property Get SolverCallCount() As Long
    SolverCallCount = mSolverCallCount
End Property

' Возвращает общее число фактически выполненных итераций НДС.
Public Property Get SolverIterationCount() As Long
    SolverIterationCount = mSolverIterationCount
End Property

' Возвращает число попыток поиска предела с разными начальными полями деформаций.
Public Property Get UltimateStrainStartCount() As Long
    UltimateStrainStartCount = mUltimateStrainStartCount
End Property

' Возвращает общее число итераций UltimateStrain для прочности и образования трещины.
Public Property Get UltimateStrainIterationCount() As Long
    UltimateStrainIterationCount = mUltimateStrainIterationCount
End Property

' Полное время пакетного расчета, сек.
Public Property Get ElapsedSeconds() As Double
    ElapsedSeconds = mElapsedSeconds
End Property

' Возвращает краткий журнал выполнения отдельных сочетаний нагрузок.
Public Property Get DiagnosticLog() As String
    DiagnosticLog = mDiagnosticLog
End Property

' Считает сочетания, завершившиеся ошибкой ввода по общим правилам статусов.
' Физический отказ и численная несходимость в это число не входят.
Public Property Get InvalidInputCount() As Long
    Dim i As Long
    For i = 1 To mCount
        If mStatusPolicy.IsMetaInvalid(mResults(i).OverallMeta) Then InvalidInputCount = InvalidInputCount + 1
    Next i
End Property

' Находит первую ошибку входа в порядке строк сочетаний и возвращает сообщение
' с идентификатором строки. При отсутствии InputErr возвращает пустую строку.
Public Property Get FirstInvalidInputMessage() As String
    Dim i As Long
    For i = 1 To mCount
        If mStatusPolicy.IsMetaInvalid(mResults(i).OverallMeta) Then
            FirstInvalidInputMessage = DetailedInvalidInputMessage(i)
            Exit Property
        End If
    Next i
End Property

' Возвращает первую человекочитаемую причину InputErr для итогового сообщения.
' Короткий статус остается в Results, а popup показывает, какая настройка,
' профиль или геометрическая величина фактически остановила расчет.
Private Function DetailedInvalidInputMessage(ByVal index As Long) As String
    Dim detail As String, references As String
    detail = Trim$(mInputs(index).inputError)
    If Len(detail) = 0 Then detail = Trim$(mResults(index).OverallMeta.ResultComment) ' Берём готовое пояснение общего результата, включая трещины; машинный код предела и краткий статус его не заменяют.
    If Len(detail) = 0 Then detail = Trim$(mResults(index).status)
    If Len(detail) = 0 Then detail = mStatusPolicy.InputErr

    DetailedInvalidInputMessage = "CombinationID=" & DisplayCombinationID(index) & _
        ": " & detail & " (статус " & mResults(index).status & ")"
    references = SettingReferences(mResults(index).OverallMeta.sourceKeys)
    If Len(references) > 0 Then DetailedInvalidInputMessage = DetailedInvalidInputMessage & " " & references
    If Len(mInputs(index).sourceReference) > 0 Then DetailedInvalidInputMessage = DetailedInvalidInputMessage & _
        " Исходная строка сочетания: " & mInputs(index).sourceReference & "."
End Function

' Формирует устойчивое имя LC для сообщения об ошибке даже при неполной строке
' сочетания, когда пользователь мог оставить CombinationID пустым.
Private Function DisplayCombinationID(ByVal index As Long) As String
    DisplayCombinationID = Trim$(mInputs(index).combinationID)
    If Len(DisplayCombinationID) = 0 Then DisplayCombinationID = "#" & CStr(index)
End Function

' Читает сохраненную N прочностного LC; перенос точки не меняет силу.
Public Property Get StrengthReferenceN(ByVal index As Long) As Double
    StrengthReferenceN = LoadStateForCombination(index).n
End Property

' Переносит Mx в принятую для прочности точку, сохраняя нагрузку после устойчивости.
Public Property Get StrengthReferenceMx(ByVal index As Long) As Double
    Dim referenceX As Double
    Dim referenceY As Double
    StrengthReferencePointForCombination index, referenceX, referenceY
    StrengthReferenceMx = LoadStateForCombination(index).MxAboutPoint(referenceY)
End Property

' Переносит My в принятую для прочности точку, сохраняя нагрузку после устойчивости.
Public Property Get StrengthReferenceMy(ByVal index As Long) As Double
    Dim referenceX As Double
    Dim referenceY As Double
    StrengthReferencePointForCombination index, referenceX, referenceY
    StrengthReferenceMy = LoadStateForCombination(index).MyAboutPoint(referenceX)
End Property

' Усилие N в принятой точке приложения для проверки прочности, Н.
Public Property Get StrengthLoadPointN(ByVal index As Long) As Double
    StrengthLoadPointN = LoadStateForCombination(index).n
End Property

' Усилие Mx в принятой точке приложения для проверки прочности, Н·мм.
Public Property Get StrengthLoadPointMx(ByVal index As Long) As Double
    StrengthLoadPointMx = LoadStateForCombination(index).LoadPointMx
End Property

' Усилие My в принятой точке приложения для проверки прочности, Н·мм.
Public Property Get StrengthLoadPointMy(ByVal index As Long) As Double
    StrengthLoadPointMy = LoadStateForCombination(index).LoadPointMy
End Property

' Показывает, запрошено ли НДС прочности профилем сочетания.
' Если профиля нет, возвращает False; ошибку профиля обрабатывает общий запуск.
Public Property Get StrengthDirectStateRequested(ByVal index As Long) As Boolean
    If mProfiles.HasProfile(mInputs(index).profileID) Then _
        StrengthDirectStateRequested = mProfiles.ProfileById(mInputs(index).profileID).StrengthDirectStateEnabled
End Property

' Показывает, запрошена ли проверка несущей способности профилем данного сочетания.
Public Property Get StrengthCapacityRequested(ByVal index As Long) As Boolean
    If mProfiles.HasProfile(mInputs(index).profileID) Then _
        StrengthCapacityRequested = mProfiles.ProfileById(mInputs(index).profileID).StrengthCapacityEnabled
End Property

' Показывает, запрошен ли расчёт ширины раскрытия трещин профилем данного сочетания.
Public Property Get CrackWidthRequested(ByVal index As Long) As Boolean
    If mProfiles.HasProfile(mInputs(index).profileID) Then _
        CrackWidthRequested = mProfiles.ProfileById(mInputs(index).profileID).CrackWidthEnabled
End Property

' Показывает, запрошена ли проверка устойчивости профилем данного сочетания.
Public Property Get StabilityRequested(ByVal index As Long) As Boolean
    If mProfiles.HasProfile(mInputs(index).profileID) Then _
        StabilityRequested = mProfiles.ProfileById(mInputs(index).profileID).StabilityEnabled
End Property

' Считает сочетания, для которых сохранено хотя бы одно НДС.
' Наличие сохранённого состояния само по себе не означает успешной инженерной проверки.
Public Property Get StateAvailableCount() As Long
    Dim i As Long
    For i = 1 To mCount
        If mResults(i).StateRepository.stateCount > 0 Then StateAvailableCount = StateAvailableCount + 1
    Next i
End Property

' ==========================================================================
' ДЛЯ ТЕСТОВ
' ==========================================================================

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Подставляет готовые метаданные только для синтетической проверки представления.
' Численный расчёт не вызывается; публичный ResultAt замораживает результат.
Friend Sub TestStoreResultForPresentation(ByVal index As Long, ByVal result As CCombinationResult)
    If index < 1 Or index > mCount Or result Is Nothing Then Err.Raise vbObjectError + 3943, _
        "CBatchSectionCalculator.TestStoreResultForPresentation", "Тестовый результат сочетания вне диапазона или не передан."
    Set mResults(index) = result
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' возвращает число успешных построений общей области в последнем Execute.
Friend Property Get TestCrackDomainBuildCount() As Long
    TestCrackDomainBuildCount = mCrackDomainBuildCount
End Property

' -------------------- ДЛЯ ТЕСТОВ --------------------
' возвращает число фактических подготовок общих массивов геометрии
' за текущий запуск, без повторного решения НДС.
Friend Property Get TestMechanicalPreparationBuildCount() As Long
    TestMechanicalPreparationBuildCount = mMechanicalPreparationBuildCount
End Property

' -------------------- ДЛЯ ТЕСТОВ --------------------
' проверяет, освобождены ли после Execute ссылки на временные расчётные данные.
Friend Property Get TestRunPreparationReleased() As Boolean
    TestRunPreparationReleased = mCrackGeometryQuery Is Nothing And mRunConcreteProperties Is Nothing And _
        mRunTransformedProperties(1) Is Nothing And mRunTransformedProperties(2) Is Nothing
End Property

' -------------------- ДЛЯ ТЕСТОВ --------------------
' возвращает первый готовый результат трещин и повторяет обычный
' расчёт до завершения сочетания. Новые расчётчики используют уже найденные
' НДС из общего хранилища без нового решения равновесия.
Public Function TestRepeatCrackCalculation(ByVal index As Long) As CCrackResult
    If index < 1 Or index > mCount Then Err.Raise vbObjectError + 4270, _
        "CBatchSectionCalculator", "Индекс тестового сочетания вне диапазона."
    Dim profile As CCalculationProfile
    Set profile = mProfiles.ProfileById(mInputs(index).profileID)
    Set TestRepeatCrackCalculation = mResults(index).crackResult
    TestRepeatCrackCalculation.Freeze
    RunCrackWidth index, profile
End Function




' Читает общую численную подготовку только для фактически запрошенной пространственной прочности.
' Переданный reader содержит готовый снимок Config; обращения к ячейкам внутри расчёта нет.
Private Function TryConfigureCoupledNumerics(ByRef reason As String) As Boolean
    If mCoupledNumericsReady Then
        reason = mCoupledNumericsError: TryConfigureCoupledNumerics = (Len(reason) = 0)
        Exit Function
    End If
    mCoupledNumericsReady = True
    If mCoupledSettingsSnapshot Is Nothing Then TryConfigureCoupledNumerics = True: Exit Function
    On Error GoTo Failed
    Const BOUNDARY_KEY As String = "Coupled.BoundaryPointTarget"
    Dim boundaryTarget As Long: boundaryTarget = mCoupledSettingsSnapshot.GetRequiredLong(BOUNDARY_KEY)
    If boundaryTarget < 4 Or boundaryTarget > 100000 Then Err.Raise vbObjectError + 4194, "CBatchSectionCalculator", _
        mCoupledSettingsSnapshot.InputErrorMessage(BOUNDARY_KEY, "Целевое число граничных точек вне допустимого диапазона.", "Введите целое число от 4 до 100000.")
    Dim automaticIntegration As Boolean, userForcePointTarget As Long
    mCoupledSettingsSnapshot.ReadCoupledIntegration automaticIntegration, userForcePointTarget
    mCoupledAnalysis.ConfigureNumericalControl boundaryTarget, automaticIntegration, userForcePointTarget
    TryConfigureCoupledNumerics = True
    Exit Function
Failed:
    If Err.number = 18 Then Err.Raise Err.number, Err.source, Err.description
    reason = Err.description: mCoupledNumericsError = reason
End Function

' Настраивает поиск один раз при фактическом запросе Capacity; ошибка не отменяет уже найденное прямое НДС.
' При выключенной остановке по пику процент спада не запрашивается и не проверяется.
Private Function TryConfigureCoupledCapacityPolicy(ByRef reason As String) As Boolean
    If mCoupledCapacityPolicyReady Then
        reason = mCoupledCapacityPolicyError: TryConfigureCoupledCapacityPolicy = (Len(reason) = 0)
        Exit Function
    End If
    mCoupledCapacityPolicyReady = True
    If mCoupledSettingsSnapshot Is Nothing Then TryConfigureCoupledCapacityPolicy = True: Exit Function
    On Error GoTo Failed
    Const STOP_KEY As String = "Capacity.StopAfterFirstPeak"
    Const DROP_KEY As String = "Capacity.PeakDropPercent"
    Const RELATIVE_KEY As String = "Capacity.CoupledRelativeTolerancePercent"
    Dim stopAfterPeak As Boolean, dropPercent As Double, relativePercent As Double
    stopAfterPeak = mCoupledSettingsSnapshot.GetRequiredBoolean(STOP_KEY)
    If stopAfterPeak Then
        dropPercent = mCoupledSettingsSnapshot.GetRequiredDouble(DROP_KEY)
        If dropPercent <= 0# Or dropPercent >= 100# Then Err.Raise vbObjectError + 4194, "CBatchSectionCalculator", _
            mCoupledSettingsSnapshot.InputErrorMessage(DROP_KEY, "Процент спада вне допустимого диапазона.", "Введите число больше 0 и меньше 100.")
    End If
    relativePercent = mCoupledSettingsSnapshot.GetRequiredDouble(RELATIVE_KEY)
    If relativePercent < 0# Or relativePercent >= 100# Then Err.Raise vbObjectError + 4194, "CBatchSectionCalculator", _
        mCoupledSettingsSnapshot.InputErrorMessage(RELATIVE_KEY, "Относительная точность поиска вне допустимого диапазона.", "Введите процент от 0 включительно до 100; ноль сохраняет абсолютный Capacity.ToleranceLambda.")
    mCoupledCapacityRelativeTolerance = relativePercent / 100# ' Политика ядра получает долю единицы вместо пользовательского процента.
    If mCoupledAnalysis.UsesAutomaticIntegration Then
        mCoupledAnalysis.ConfigureCapacityTermination stopAfterPeak, dropPercent
    Else
        mCoupledAnalysis.ConfigureCapacityTermination stopAfterPeak, dropPercent, mCoupledSettingsSnapshot.ReadCoupledCapacityTimeLimit()
    End If
    TryConfigureCoupledCapacityPolicy = True
    Exit Function
Failed:
    If Err.number = 18 Then Err.Raise Err.number, Err.source, Err.description
    reason = Err.description: mCoupledCapacityPolicyError = reason
End Function




