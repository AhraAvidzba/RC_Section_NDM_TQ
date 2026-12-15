Attribute VB_Name = "CCoupledSearchAccuracy"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' ==========================================================================
' Неизменяемая политика точности поиска предела связанного сечения
' ==========================================================================
' Нулевой относительный допуск сохраняет абсолютный контракт lambda.
' Положительный относительный допуск относится к найденной нагрузке пути.
' Диаграммы, равновесие и предельные деформации эта политика не изменяет.

Private Const DECISION_TOLERANCE As Double = 0.0001
Private mAbsolute As Double, mRelative As Double, mInitialized As Boolean
Private mMaterialStrainRelative As Double
Private mStopAfterFirstPeak As Boolean, mPeakDropFraction As Double
Private mUserPeakRegrowth As Boolean
Private mDirectShearContinuation As Boolean
Private mMaterialDirectedHandoff As Boolean
Private mSmallReboundContinuation As Boolean, mBiaxialShearTurn As Boolean
Private mFullBranchSeconds As Double

' Фиксирует параметры один раз; относительный режим должен быть задан явно.
Friend Sub Initialize(ByVal absoluteTolerance As Double, Optional ByVal relativeTolerance As Double = 0#, _
        Optional ByVal MaterialStrainRelativeTolerance As Double = 0.01, _
        Optional ByVal stopAtFirstPeak As Boolean = False, Optional ByVal requiredDropPercent As Double = 5#, Optional ByVal fullBranchSeconds As Double = 240#, _
        Optional ByVal directShearContinuation As Boolean = False, Optional ByVal materialDirectedHandoff As Boolean = False, _
        Optional ByVal smallReboundContinuation As Boolean = False, Optional ByVal biaxialShearTurn As Boolean = False, _
        Optional ByVal userPeakRegrowth As Boolean = False)
    If mInitialized Then Err.Raise 5, "CCoupledSearchAccuracy", "Параметры точности уже заданы. Создайте отдельную политику для другого расчёта."
    If Not IsFiniteNumber(absoluteTolerance) Or Not IsFiniteNumber(relativeTolerance) Then _
        Err.Raise 5, "CCoupledSearchAccuracy", "Допуски поиска должны быть конечными числами."
    If absoluteTolerance <= 0# Or relativeTolerance < 0# Or relativeTolerance >= 1# Then _
        Err.Raise 5, "CCoupledSearchAccuracy", "Абсолютный допуск lambda должен быть положительным, относительный — от нуля до единицы, не включая единицу."
    If Not IsFiniteNumber(MaterialStrainRelativeTolerance) Or MaterialStrainRelativeTolerance < 0# Or MaterialStrainRelativeTolerance >= 1# Then _
        Err.Raise 5, "CCoupledSearchAccuracy", "Относительный допуск локализации деформации должен быть от нуля до единицы, не включая единицу."
    If stopAtFirstPeak Then
        If Not IsFiniteNumber(requiredDropPercent) Or requiredDropPercent <= 0# Or requiredDropPercent >= 100# Then _
            Err.Raise 5, "CCoupledSearchAccuracy", "Процент спада после пика должен быть больше нуля и меньше100."
        mPeakDropFraction = requiredDropPercent / 100#
    End If
    If Not IsFiniteNumber(fullBranchSeconds) Or fullBranchSeconds <= 0# Or fullBranchSeconds >= 86400# Then _
        Err.Raise 5, "CCoupledSearchAccuracy", "Время поиска должно быть положительным и меньше суток."
    mFullBranchSeconds = fullBranchSeconds
    mDirectShearContinuation = directShearContinuation
    mMaterialDirectedHandoff = materialDirectedHandoff
    mSmallReboundContinuation = smallReboundContinuation And Not stopAtFirstPeak
    mBiaxialShearTurn = biaxialShearTurn And Not stopAtFirstPeak
    mStopAfterFirstPeak = stopAtFirstPeak
    mUserPeakRegrowth = userPeakRegrowth And stopAtFirstPeak
    mMaterialStrainRelative = MaterialStrainRelativeTolerance
    mAbsolute = absoluteTolerance: mRelative = relativeTolerance: mInitialized = True
End Sub

' Возобновление роста относится к пользовательскому поиску с порогом спада.
Friend Property Get UserPeakRegrowth() As Boolean
    RequireInitialized
    UserPeakRegrowth = mUserPeakRegrowth
End Property

' Разрешает прямое продолжение после разворота изгиба и двух регулируемых поперечных сил.
Friend Property Get BiaxialShearTurn() As Boolean
    RequireInitialized
    BiaxialShearTurn = mBiaxialShearTurn
End Property

' Разрешает сменить управляющую координату после малого разворота на смешанном пути.
Friend Property Get SmallReboundContinuation() As Boolean
    RequireInitialized
    SmallReboundContinuation = mSmallReboundContinuation
End Property

' Разрешает вернуться к полному поиску при опровержении раннего максимума на допустимой ветви.
Friend Property Get MaterialDirectedHandoff() As Boolean
    RequireInitialized
    MaterialDirectedHandoff = mMaterialDirectedHandoff
End Property

' Сообщает, нужно ли пересчитывать требуемую точность при уточнении нагрузки.
Friend Property Get IsRelative() As Boolean
    RequireInitialized
    IsRelative = (mRelative > 0#)
End Property

' Возвращает точность пика; дополнительное уточнение нужно только при неопределённом положении относительно lambda=1.
Friend Function PeakTolerance(ByVal Lambda As Double) As Double
    RequireInitialized
    If Not IsFiniteNumber(Lambda) Or Lambda <= 0# Then Err.Raise 5, "CCoupledSearchAccuracy", "Для точности максимума передайте положительный конечный множитель нагрузки."
    Dim tolerance As Double: tolerance = AtLoad(Lambda)
    If mRelative = 0# Then
        If Abs(Lambda - 1#) <= 0.05 Then tolerance = GeomMin(tolerance, DECISION_TOLERANCE)
    ElseIf Abs(Lambda - 1#) <= tolerance Then
        tolerance = DecisionTolerance(tolerance, Abs(Lambda - 1#))
    End If
    PeakTolerance = tolerance
End Function

' Возвращает точность материального интервала; нагружение постоянной части сохраняет абсолютный допуск доли.
Friend Function MaterialTolerance(ByVal first As Double, ByVal second As Double, Optional ByVal offsetStage As Boolean = False, Optional ByVal verifiedDesignLoad As Boolean = False) As Double
    RequireInitialized
    If Not IsFiniteNumber(first) Or Not IsFiniteNumber(second) Or first < 0# Or second < 0# Then _
        Err.Raise 5, "CCoupledSearchAccuracy", "Границы материального интервала должны быть конечными неотрицательными числами."
    If offsetStage Then MaterialTolerance = mAbsolute: Exit Function
    Dim low As Double, high As Double, tolerance As Double, distance As Double
    low = GeomMin(first, second): high = GeomMax(first, second)
    If high <= 0# Then Err.Raise 5, "CCoupledSearchAccuracy", "Материальный интервал должен содержать положительный множитель."
    tolerance = AtLoad(high)
    If verifiedDesignLoad And low > 1# Then MaterialTolerance = tolerance: Exit Function ' Допустимость исходной нагрузки уже проверена отдельным равновесием; сохраняется заданная пользователем точность предела.
    If mRelative = 0# Then
        If low <= 1.05 And high >= 0.95 Then tolerance = GeomMin(tolerance, DECISION_TOLERANCE)
    Else
        If low <= 1# And high >= 1# Then distance = 0# Else distance = GeomMin(Abs(low - 1#), Abs(high - 1#))
        If distance <= tolerance Then tolerance = DecisionTolerance(tolerance, distance)
    End If
    MaterialTolerance = tolerance
End Function

' Переводит относительную погрешность усилия пути в абсолютное приращение lambda.
Private Function AtLoad(ByVal Lambda As Double) As Double
    If mRelative > 0# Then AtLoad = mRelative * Abs(Lambda) Else AtLoad = mAbsolute
    If AtLoad <= 0# Then Err.Raise 5, "CCoupledSearchAccuracy", "Требуемая точность lambda не представима положительным Double."
End Function

' Оставляет запас до расчётной нагрузки; совпадение с ней не объявляется физическим отказом.
Private Function DecisionTolerance(ByVal requested As Double, ByVal distance As Double) As Double
    DecisionTolerance = GeomMin(requested, GeomMax(DECISION_TOLERANCE, 0.25 * distance))
End Function

' Защищает использование объекта до фиксации численного контракта.
Private Sub RequireInitialized()
    If Not mInitialized Then Err.Raise 5, "CCoupledSearchAccuracy", "Политика точности поиска предела не задана."
End Sub

' Проверяет конечность параметров тем же численным контрактом, что общие одномерные решатели.
Private Function IsFiniteNumber(ByVal value As Double) As Boolean
    If value <> value Then Exit Function
    If Abs(value) > 1.79769313486231E+308 Then Exit Function
    IsFiniteNumber = True
End Function




' Проверяет численную близость активного материального ограничения только с допустимой стороны.
' Нулевой допуск отключает этот критерий; он не расширяет область допустимых деформаций.
Friend Function IsMaterialStrainLocalized(ByVal utilization As Double) As Boolean
    RequireInitialized
    If Not IsFiniteNumber(utilization) Or utilization < 0# Then Err.Raise 5, "CCoupledSearchAccuracy", "Отношение деформации к пределу должно быть конечным неотрицательным числом."
    If mMaterialStrainRelative = 0# Then Exit Function
    IsMaterialStrainLocalized = (utilization <= 1# And utilization >= 1# - mMaterialStrainRelative)
End Function

' Возвращает заданную численную точность локализации, отдельно от физического ограничения материала.
Friend Property Get MaterialStrainRelativeTolerance() As Double
    RequireInitialized
    MaterialStrainRelativeTolerance = mMaterialStrainRelative
End Property




' Возвращает выбранный критерий завершения; пределы материалов остаются активны в обоих режимах.
Friend Property Get StopAfterFirstPeak() As Boolean
    RequireInitialized
    StopAfterFirstPeak = mStopAfterFirstPeak
End Property

' Возвращает активный процент снижения переменной части выбранного LoadPath.
Friend Property Get PeakDropPercent() As Double
    RequireInitialized
    PeakDropPercent = 100# * mPeakDropFraction
End Property

' Ограничивает общий новый поиск, включая уточнения и повторные попытки.
Friend Property Get MaximumSearchSeconds() As Double
    RequireInitialized
    MaximumSearchSeconds = mFullBranchSeconds
    If mStopAfterFirstPeak Then MaximumSearchSeconds = GeomMin(MaximumSearchSeconds, 120#)
End Property

' Подтверждает заданный спад только при разделённых интервалах неопределённости пика и следующего равновесия.
' Сравнивается множитель переменной части нагрузки; постоянные компоненты пути не масштабируются.
Friend Function HasRequiredPeakDrop(ByVal peakFactor As Double, ByVal peakUncertainty As Double, _
        ByVal followingFactor As Double, ByVal followingUncertainty As Double) As Boolean
    RequireInitialized
    If Not mStopAfterFirstPeak Then Exit Function
    If Not IsFiniteNumber(peakFactor) Or Not IsFiniteNumber(peakUncertainty) Or _
            Not IsFiniteNumber(followingFactor) Or Not IsFiniteNumber(followingUncertainty) Then _
        Err.Raise 5, "CCoupledSearchAccuracy", "Для проверки спада передайте конечные нагрузки и оценки их погрешности."
    If peakFactor <= 0# Or peakUncertainty < 0# Or followingFactor < 0# Or followingUncertainty < 0# Then _
        Err.Raise 5, "CCoupledSearchAccuracy", "Пик должен быть положительным, следующая нагрузка и оценки погрешности — неотрицательными."
    Dim peakLower As Double: peakLower = peakFactor - peakUncertainty
    If peakLower <= 0# Then Exit Function
    HasRequiredPeakDrop = (followingFactor + followingUncertainty <= (1# - mPeakDropFraction) * peakLower)
End Function




' Формирует короткую причину неподтверждённого предела, отделяя цель поиска от технической диагностики.
Friend Function UnfinishedComment(ByVal stopCause As String, ByVal passedPeak As Boolean, ByVal descending As Boolean, _
        ByVal verifiedPeak As Boolean, Optional ByVal nearMaterial As Boolean = False, _
        Optional ByVal observedDecline As Boolean = False, Optional ByVal materialAwaitingPeak As Boolean = False) As String
    RequireInitialized
    Dim goal As String
    If materialAwaitingPeak Then
        UnfinishedComment = MaterialEndAwaitingPeakComment(stopCause, passedPeak, descending, observedDecline)
        Exit Function
    ElseIf mStopAfterFirstPeak Then
        If verifiedPeak Then goal = "спад " & CStr(PeakDropPercent) & "% не подтверждён" Else goal = "пик не подтверждён"
    ElseIf nearMaterial Then
        goal = "граница деформаций не уточнена"
    Else
        goal = "предел деформаций не достигнут"
    End If
    UnfinishedComment = stopCause & UnfinishedStage(passedPeak, descending, observedDecline) & ": " & goal & "."
End Function

' Описывает наблюдённый материал при неопределённом максимуме; текст не зависит от настроек точности и режима поиска.
Friend Function MaterialEndAwaitingPeakComment(ByVal stopCause As String, ByVal passedPeak As Boolean, _
        ByVal descending As Boolean, Optional ByVal observedDecline As Boolean = False) As String
    MaterialEndAwaitingPeakComment = stopCause & UnfinishedStage(passedPeak, descending, observedDecline) & _
        ": предел деформации уточнён, определяющий пик не подтверждён."
End Function

' Отделяет фактическую стадию принятой ветви от причины технической остановки.
Private Function UnfinishedStage(ByVal passedPeak As Boolean, ByVal descending As Boolean, ByVal observedDecline As Boolean) As String
    If descending Then
        UnfinishedStage = " на нисходящей ветви"
    ElseIf passedPeak Then
        UnfinishedStage = " после пика"
    ElseIf observedDecline Then
        UnfinishedStage = " после спада"
    End If
End Function






' Проверяет точность найденного максимума отдельно от подтверждения спада между двумя решёнными равновесиями.
' peakSearchAccuracy включает разрешение максимума по шагам; peakPointUncertainty относится только к нагрузке фактически найденной пиковой точки.
Friend Function HasVerifiedPeakDrop(ByVal peakFactor As Double, ByVal peakSearchAccuracy As Double, _
        ByVal peakPointUncertainty As Double, ByVal followingFactor As Double, ByVal followingPointUncertainty As Double) As Boolean
    RequireInitialized
    If Not IsFiniteNumber(peakSearchAccuracy) Or peakSearchAccuracy < 0# Then _
        Err.Raise 5, "CCoupledSearchAccuracy", "Оценка точности найденного максимума должна быть конечной и неотрицательной."
    If peakSearchAccuracy > PeakTolerance(peakFactor) Then Exit Function
    HasVerifiedPeakDrop = HasRequiredPeakDrop(peakFactor, peakPointUncertainty, followingFactor, followingPointUncertainty)
End Function








' Разрешает связанное продолжение при изменении сдвига по обеим осям на целевой квадратуре.
Friend Property Get UsesDirectShearContinuation() As Boolean
    RequireInitialized
    UsesDirectShearContinuation = mDirectShearContinuation
End Property
