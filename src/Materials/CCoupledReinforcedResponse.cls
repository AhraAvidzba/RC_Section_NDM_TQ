VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledReinforcedResponse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Материальный отклик бетона с направленной ненапрягаемой арматурой
' ==========================================================================
' Бетонный закон вычисляется также в точках замещённого объёма.
' В этих точках суммируется отклик стали и вычитается совпадающий
' отклик бетона. История закладывается для каждой точки интегрирования.

Implements ICoupledPointResponse

Private Const COMPONENT_COUNT As Long = 6
Private mConcrete As ICoupledPointResponse
Private mSteel() As CCoupledSteelModel
Private mDirection() As Double
Private mPlastic() As Double, mBackstress() As Double
Private mAxialStress() As Double ' Фактическое продольное напряжение стали до вычитания замещённого бетона.
Private mFirstSteel As Long, mLastSteel As Long, mFirstTransverse As Long
Private mAcceptedBuffer As Long, mTrialBuffer As Long
Private mTrialSteelUtilization As Double
Private mAcceptedSteelUtilization As Double
Private mTrialSteelPoint As Long, mAcceptedSteelPoint As Long
Private mTrialTransversePoint As Long, mAcceptedTransversePoint As Long
Private mTrialTransverseUtilization As Double, mAcceptedTransverseUtilization As Double
Private mTrialLongitudinalUtilization As Double, mAcceptedLongitudinalUtilization As Double
Private mTrialLongitudinalPoint As Long, mAcceptedLongitudinalPoint As Long
Private mConcreteLimits As CCoupledASDStrainLimits, mCriterionConcrete As CCoupledConcreteResponse
Private mTrialConcreteUtilization As Double, mAcceptedConcreteUtilization As Double
Private mTrialConcretePoint As Long, mAcceptedConcretePoint As Long
Private mTrialConcreteKind As ECoupledPhysicalLimitKind, mAcceptedConcreteKind As ECoupledPhysicalLimitKind
Private mConfigurationRevision As Long

Private Enum EAcceptedCriterion
    acSteel = 1
    acLongitudinal = 2
    acTransverse = 3
    acConcrete = 4
End Enum

' Даёт доступ к чтению принятой центральной истории бетона для формирования полей результатов.
Friend Property Get OutputConcrete() As CCoupledConcreteResponse
    If TypeOf mConcrete Is CCoupledConcreteResponse Then Set OutputConcrete = mConcrete
End Property

' Передаёт масштаб координаты только для бетонного закона с подготовленными энергиями огибающих.
Friend Property Get EnvelopeReferenceStress() As Double
    If Not (TypeOf mConcrete Is CCoupledConcreteResponse) Then Exit Property
    Dim concrete As CCoupledConcreteResponse: Set concrete = mConcrete
    EnvelopeReferenceStress = concrete.EnvelopeReferenceStress
End Property

' Читает координату исходного бетона; вытесненный под сталью бетон не меняет правило бетонной квадратуры.
' Пробный буфер читает только владелец полностью проверенного кандидата.
Friend Function TryReadBufferedEnvelope(ByVal point As Long, ByVal accepted As Boolean, ByRef value As Double) As Boolean
    If Not (TypeOf mConcrete Is CCoupledConcreteResponse) Then Exit Function
    Dim concrete As CCoupledConcreteResponse: Set concrete = mConcrete
    TryReadBufferedEnvelope = concrete.TryReadBufferedEnvelope(point, accepted, value)
End Function

' Делегирует чтение пробной координаты исходному бетонному закону без записи истории бетона и стали.
Friend Function TryReadEnvelope(ByVal point As Long, ByRef strain() As Double, ByRef value As Double) As Boolean
    If Not (TypeOf mConcrete Is CCoupledConcreteResponse) Then Exit Function
    Dim concrete As CCoupledConcreteResponse: Set concrete = mConcrete
    TryReadEnvelope = concrete.TryReadEnvelope(point, strain, value)
End Function

' Один раз сопоставляет точкам их диаграммы и проекции.
' Models индексируется классом стали, указанным в сформированной геометрии.
Friend Sub Initialize(ByVal operators As CCoupledElasticState, ByVal concrete As ICoupledPointResponse, _
        ByVal models As Object, Optional ByVal concreteLimits As CCoupledASDStrainLimits = Nothing)
    If operators Is Nothing Or concrete Is Nothing Then _
        Err.Raise 5, "CCoupledReinforcedResponse", "Для связанного отклика требуется подготовленное сечение и бетон."
    mConfigurationRevision = mConfigurationRevision + 1
    Set mConcrete = Nothing: Set mCriterionConcrete = Nothing: Set mConcreteLimits = concreteLimits
    Erase mSteel: Erase mDirection
    mFirstSteel = operators.ConcretePointCount + 1
    mLastSteel = operators.PointCount
    mFirstTransverse = mLastSteel + 1
    If mLastSteel >= mFirstSteel Then
        If models Is Nothing Then Err.Raise 5, "CCoupledReinforcedResponse", "Не подготовлены диаграммы стали."
        ReDim mSteel(mFirstSteel To mLastSteel)
        ReDim mDirection(1 To COMPONENT_COUNT, mFirstSteel To mLastSteel)
        Dim point As Long, j As Long, projection(1 To COMPONENT_COUNT) As Double, material As String
        For point = mFirstSteel To mLastSteel
            If mFirstTransverse > mLastSteel And operators.TransverseGroupAt(point) > 0 Then mFirstTransverse = point
            material = operators.SteelClassAt(point)
            If Not models.Exists(material) Then Err.Raise vbObjectError + 1781, "CCoupledReinforcedResponse", _
                "Для связанного расчёта нет параметров стали класса " & material & "."
            Set mSteel(point) = models.Item(material)
            operators.SteelProjection point, projection
            For j = 1 To COMPONENT_COUNT
                mDirection(j, point) = projection(j)
            Next j
        Next point
    End If
    Set mConcrete = concrete
    ICoupledPointResponse_ClearHistory
    If Not mConcreteLimits Is Nothing Then
        If Not TypeOf concrete Is CCoupledConcreteResponse Then _
            Err.Raise 5, "CCoupledReinforcedResponse", "Явные ограничения ASD требуют подготовленного спектрального бетона."
        Set mCriterionConcrete = concrete
        Dim usage As Double, measure As Double, compression As Boolean
        If Not mConcreteLimits.TryEvaluateAccepted(mCriterionConcrete, 1, usage, measure, compression) Then _
            Err.Raise 5, "CCoupledReinforcedResponse", "Явные ограничения ASD неприменимы к выбранному закону бетона."
    End If
End Sub

' Читает бетонную координату управления через тот же материал, который проверяет физические ограничения.
Friend Function TryReadAcceptedASDCompression(ByVal point As Long, ByRef value As Double) As Boolean
    If mCriterionConcrete Is Nothing Then Exit Function
    Dim tension As Double
    TryReadAcceptedASDCompression = mCriterionConcrete.TryReadAcceptedASDStrains(point, tension, value)
End Function

' Выбирает наибольшую принятую меру сжатия только среди бетонных точек; номер и геометрический тип не задаются заранее.
Friend Function TrySelectASDCompressionPoint(ByRef point As Long, ByRef value As Double, ByRef limit As Double) As Boolean
    point = 0: value = 0#: limit = 0#
    If mCriterionConcrete Is Nothing Or mConcreteLimits Is Nothing Then Exit Function
    If Not mCriterionConcrete.SupportsASDCompressionDrive Then Exit Function
    Dim index As Long, tension As Double, compression As Double
    For index = 1 To mFirstSteel - 1
        If Not mCriterionConcrete.TryReadAcceptedASDStrains(index, tension, compression) Then Exit Function
        If point = 0 Or compression > value Then point = index: value = compression
    Next index
    If point = 0 Then Exit Function
    limit = mConcreteLimits.LimitStrain(True)
    TrySelectASDCompressionPoint = (limit > 0#)
End Function

' Выбирает аналитическую спектральную касательную при продолжении ASD.
Friend Sub UseRefinedSpectralTangent(Optional ByVal enabled As Boolean = True)
    If Not mCriterionConcrete Is Nothing Then mCriterionConcrete.UseRefinedSpectralTangent enabled
End Sub

' Возвращает выбор касательной бетонной составляющей одной станции.
Friend Property Get UsesRefinedSpectralTangent() As Boolean
    If Not mCriterionConcrete Is Nothing Then UsesRefinedSpectralTangent = mCriterionConcrete.UsesRefinedSpectralTangent
End Property

' Считает производные двух координат ASD от одной принятой истории, без записи пробного материала.
Friend Function ReadASDCoordinateGradients(ByVal point As Long, ByRef strain() As Double, _
        ByRef tensile() As Double, ByRef compressive() As Double) As Boolean
    Const H As Double = 0.0000000002
    If mCriterionConcrete Is Nothing Then Exit Function
    Dim trial(1 To COMPONENT_COUNT) As Double, i As Long, middle As Double
    Dim plusT As Double, plusC As Double, minusT As Double, minusC As Double
    For i = 1 To COMPONENT_COUNT: trial(i) = strain(i): Next i
    For i = 1 To COMPONENT_COUNT
        middle = trial(i): trial(i) = middle + H
        If Not mCriterionConcrete.TryReadASDStrains(point, trial, plusT, plusC) Then Exit Function
        trial(i) = middle - H
        If Not mCriterionConcrete.TryReadASDStrains(point, trial, minusT, minusC) Then Exit Function
        trial(i) = middle
        tensile(i) = (plusT - minusT) / (2# * H)
        compressive(i) = (plusC - minusC) / (2# * H)
    Next i
    ReadASDCoordinateGradients = True
End Function

' Читает текущую, ещё не ограниченную прежним максимумом координату; принятая история не меняется.
Friend Function TryReadASDCompressionDrive(ByVal point As Long, ByRef strain() As Double, ByRef value As Double, _
        ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True, Optional ByVal tensionActivation As Boolean = False) As Boolean
    If mCriterionConcrete Is Nothing Then Exit Function
    TryReadASDCompressionDrive = mCriterionConcrete.TryReadASDCompressionDrive(point, strain, value, gradient, needGradient, tensionActivation)
End Function

' Показывает, задан ли полный явный контракт ограничений ASD для бетонной составляющей.
Friend Property Get HasConcreteLimits() As Boolean
    HasConcreteLimits = Not mConcreteLimits Is Nothing
End Property

' Показывает наличие хотя бы одного физического ограничения в данном материальном отклике.
Friend Property Get HasMaterialLimits() As Boolean
    HasMaterialLimits = HasSteel Or HasConcreteLimits
End Property

' Возвращает только явно включённый предел бетонной составляющей; ноль означает неприменимость.
Friend Function ConcreteStrainLimit(ByVal compression As Boolean) As Double
    If Not mConcreteLimits Is Nothing Then ConcreteStrainLimit = mConcreteLimits.LimitStrain(compression)
End Function

' Суммирует критерии выбором наибольшего использования без изменения отдельных показателей стали.
Friend Property Get TrialMaterialUtilization() As Double
    TrialMaterialUtilization = GeomMax(mTrialSteelUtilization, mTrialConcreteUtilization)
End Property

' Возвращает наибольшее использование принятого состояния, включая явно проверенный бетон.
Friend Property Get AcceptedMaterialUtilization() As Double
    AcceptedMaterialUtilization = GeomMax(mAcceptedSteelUtilization, mAcceptedConcreteUtilization)
End Property

' Возвращает точку определяющего критерия полной пробы; при равенстве сохраняет приоритет стали.
Friend Property Get TrialMaterialPoint() As Long
    If mTrialConcreteUtilization > mTrialSteelUtilization Then
        TrialMaterialPoint = mTrialConcretePoint
    Else
        TrialMaterialPoint = mTrialSteelPoint
    End If
End Property

' Указывает материал и ветвь определяющего ограничения пробного состояния.
Friend Property Get TrialMaterialKind() As ECoupledPhysicalLimitKind
    If mTrialConcreteUtilization > mTrialSteelUtilization Then
        TrialMaterialKind = mTrialConcreteKind
    ElseIf mTrialSteelPoint > 0 Then
        TrialMaterialKind = cplSteel
    End If
End Property

' Возвращает точку определяющего критерия принятого состояния.
Friend Property Get AcceptedMaterialPoint() As Long
    If mAcceptedConcreteUtilization > mAcceptedSteelUtilization Then
        AcceptedMaterialPoint = mAcceptedConcretePoint
    Else
        AcceptedMaterialPoint = mAcceptedSteelPoint
    End If
End Property

' Указывает материал и ветвь определяющего ограничения принятого состояния.
Friend Property Get AcceptedMaterialKind() As ECoupledPhysicalLimitKind
    If mAcceptedConcreteUtilization > mAcceptedSteelUtilization Then
        AcceptedMaterialKind = mAcceptedConcreteKind
    ElseIf mAcceptedSteelPoint > 0 Then
        AcceptedMaterialKind = cplSteel
    End If
End Property

' Показывает наличие продольной или поперечной арматуры в балансе сечения.
Friend Property Get HasSteel() As Boolean
    HasSteel = (mFirstSteel > 0 And mLastSteel >= mFirstSteel)
End Property

' Показывает максимальное отношение деформации к пределу на последнем
' полностью вычисленном пробном поле. Первый вызов точки сбрасывает максимум.
Friend Property Get TrialSteelUtilization() As Double
    TrialSteelUtilization = mTrialSteelUtilization
End Property

' Показывает максимум принятого состояния, не изменяемый отклонёнными пробами.
Friend Property Get AcceptedSteelUtilization() As Double
    AcceptedSteelUtilization = mAcceptedSteelUtilization
End Property

' Возвращает точку максимального использования на последней полной пробе.
Friend Property Get TrialSteelCriticalPoint() As Long
    TrialSteelCriticalPoint = mTrialSteelPoint
End Property

' Возвращает контрольную точку принятого состояния по всей арматуре.
Friend Property Get AcceptedSteelCriticalPoint() As Long
    AcceptedSteelCriticalPoint = mAcceptedSteelPoint
End Property

' Возвращает точку максимального использования поперечной арматуры.
' При её отсутствии сохраняется нулевой индекс.
Friend Property Get AcceptedTransverseCriticalPoint() As Long
    AcceptedTransverseCriticalPoint = mAcceptedTransversePoint
End Property

' Возвращает использование по деформации в принятой точке хомута или ветви.
Friend Property Get AcceptedTransverseSteelUtilization() As Double
    AcceptedTransverseSteelUtilization = mAcceptedTransverseUtilization
End Property

' Возвращает максимальное использование отдельно по продольным стержням.
Friend Property Get AcceptedLongitudinalUtilization() As Double
    AcceptedLongitudinalUtilization = mAcceptedLongitudinalUtilization
End Property

' Возвращает продольную контрольную точку отдельно от хомутов.
Friend Property Get AcceptedLongitudinalPoint() As Long
    AcceptedLongitudinalPoint = mAcceptedLongitudinalPoint
End Property

' Считывает принятое напряжение стержня материальной точки в МПа.
Friend Property Get AcceptedSteelStress(ByVal point As Long) As Double
    AcceptedSteelStress = mAxialStress(point, mAcceptedBuffer)
End Property

' Обновляет независимую материальную точку. В поправке замещения площадь
' берётся у геометрических операторов и здесь не учитывается повторно.
Private Function ICoupledPointResponse_EvaluatePoint(ByVal point As Long, ByRef strain() As Double, _
        ByRef stress() As Double, ByRef tangent() As Double, _
        Optional ByVal tangentMode As ECoupledTangentMode = ctmFull, _
        Optional ByVal recordTrial As Boolean = True) As ESolverFailureCode
    If (tangentMode = ctmFullBranchConsistent Or tangentMode = ctmRefinedBranchConsistent) And recordTrial Then
        ICoupledPointResponse_EvaluatePoint = sfcInvalidConfiguration
        Exit Function
    End If
    If point = 1 And recordTrial Then
        mTrialSteelUtilization = 0#: mTrialSteelPoint = 0
        mTrialTransverseUtilization = 0#: mTrialTransversePoint = 0
        mTrialLongitudinalUtilization = 0#: mTrialLongitudinalPoint = 0
        mTrialConcreteUtilization = 0#: mTrialConcretePoint = 0: mTrialConcreteKind = cplNone
    End If
    ICoupledPointResponse_EvaluatePoint = mConcrete.EvaluatePoint(point, strain, stress, tangent, tangentMode, recordTrial)
    If ICoupledPointResponse_EvaluatePoint <> sfcNone Then Exit Function
    If point < mFirstSteel Then
        If recordTrial And Not mConcreteLimits Is Nothing Then
            If Not RecordConcreteLimit(point) Then ICoupledPointResponse_EvaluatePoint = sfcInvalidConfiguration
        End If
        Exit Function
    End If
    Dim j As Long, k As Long, axialStrain As Double, axialStress As Double, axialTangent As Double
    Dim utilization As Double, plastic As Double, backstress As Double
    ReadSteelTrial point, strain, axialStrain, axialStress, axialTangent, plastic, backstress
    If recordTrial Then
        mPlastic(point, mTrialBuffer) = plastic: mBackstress(point, mTrialBuffer) = backstress
        mAxialStress(point, mTrialBuffer) = axialStress
        utilization = mSteel(point).StrainUtilization(axialStrain)
        If utilization > mTrialSteelUtilization Then
            mTrialSteelUtilization = utilization: mTrialSteelPoint = point
        End If
        If point >= mFirstTransverse Then
            If utilization > mTrialTransverseUtilization Or mTrialTransversePoint = 0 Then
                mTrialTransverseUtilization = utilization: mTrialTransversePoint = point
            End If
        ElseIf utilization > mTrialLongitudinalUtilization Or mTrialLongitudinalPoint = 0 Then
            mTrialLongitudinalUtilization = utilization: mTrialLongitudinalPoint = point
        End If
    End If
    For j = 1 To COMPONENT_COUNT
        stress(j) = axialStress * mDirection(j, point) - stress(j)
        If tangentMode <> ctmStressOnly Then
            For k = 1 To COMPONENT_COUNT
                If tangentMode <> ctmAxialGradient Or k = 3 Or k >= 5 Then _
                    tangent(j, k) = axialTangent * mDirection(j, point) * mDirection(k, point) - tangent(j, k)
            Next k
        End If
    Next j
End Function

' Читает готовые координаты только физической бетонной квадратуры.
' Отрицательные бетонные поправки в точках стали не являются дополнительным физическим бетоном.
Private Function RecordConcreteLimit(ByVal point As Long) As Boolean
    Dim usage As Double, measure As Double, compression As Boolean
    If Not mConcreteLimits.TryEvaluateBuffered(mCriterionConcrete, point, False, usage, measure, compression) Then Exit Function
    If usage > mTrialConcreteUtilization Then
        mTrialConcreteUtilization = usage: mTrialConcretePoint = point
        If compression Then mTrialConcreteKind = cplConcreteCompression Else mTrialConcreteKind = cplConcreteTension
    End If
    RecordConcreteLimit = True
End Function

' Считывает только бетонный вклад, включая знак вытеснения под стержнем.
' Используется для разностной касательной от фиксированной принятой истории.
Friend Function ReadConcreteStress(ByVal point As Long, ByRef strain() As Double, ByRef stress() As Double) As ESolverFailureCode
    Dim unusedTangent(1 To COMPONENT_COUNT, 1 To COMPONENT_COUNT) As Double, i As Long
    ReadConcreteStress = mConcrete.EvaluatePoint(point, strain, stress, unusedTangent, ctmStressOnly, recordTrial:=False)
    If ReadConcreteStress <> sfcNone Or point < mFirstSteel Then Exit Function
    For i = 1 To COMPONENT_COUNT: stress(i) = -stress(i): Next i
End Function

' Считывает осевой отклик стали от принятого буфера без записи пробы.
' Номер ветви берётся до округления накопленной пластической деформации.
Friend Function ReadSteelBranch(ByVal point As Long, ByRef strain() As Double, ByRef axialStrain As Double, _
        ByRef axialStress As Double, ByRef axialTangent As Double) As Long
    Dim plastic As Double, backstress As Double, yieldBranch As Long
    ReadSteelTrial point, strain, axialStrain, axialStress, axialTangent, plastic, backstress, yieldBranch
    ReadSteelBranch = yieldBranch
End Function

' Вычисляет скалярную пробу для полного отклика и для поправки касательной.
Private Sub ReadSteelTrial(ByVal point As Long, ByRef strain() As Double, ByRef axialStrain As Double, _
        ByRef axialStress As Double, ByRef axialTangent As Double, ByRef plastic As Double, ByRef backstress As Double, _
        Optional ByRef yieldBranch As Long = 0)
    Dim i As Long
    axialStrain = 0#
    For i = 1 To COMPONENT_COUNT
        axialStrain = axialStrain + mDirection(i, point) * strain(i)
    Next i
    mSteel(point).EvaluateTrial axialStrain, mPlastic(point, mAcceptedBuffer), mBackstress(point, mAcceptedBuffer), _
        axialStress, axialTangent, plastic, backstress, yieldBranch
End Sub

' Читает пробный критерий вытесненного или обычного бетона.
' Коэффициенты знака замещения учитываются в уравнениях, а не здесь.
Friend Function TryReadTrialYield(ByVal point As Long, ByRef strain() As Double, ByRef value As Double, _
        ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True) As Boolean
    If Not TypeOf mConcrete Is CCoupledConcreteResponse Then Exit Function
    Dim concrete As CCoupledConcreteResponse: Set concrete = mConcrete
    TryReadTrialYield = concrete.TryReadTrialYield(point, strain, value, gradient, needGradient)
End Function

' Передаёт наличие спектральных знаковых границ у бетонной составляющей.
Friend Property Get HasPrincipalBoundaries() As Boolean
    If Not TypeOf mConcrete Is CCoupledConcreteResponse Then Exit Property
    Dim concrete As CCoupledConcreteResponse: Set concrete = mConcrete
    HasPrincipalBoundaries = concrete.HasPrincipalBoundaries
End Property

' Читает знаковую границу ASD бетонной составляющей, включая вытесненный бетон стержня.
Friend Function TryReadPrincipalBoundary(ByVal point As Long, ByRef strain() As Double, ByVal principalIndex As Long, _
        ByRef value As Double, ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True) As Boolean
    If Not TypeOf mConcrete Is CCoupledConcreteResponse Then Exit Function
    Dim concrete As CCoupledConcreteResponse: Set concrete = mConcrete
    TryReadPrincipalBoundary = concrete.TryReadPrincipalBoundary(point, strain, principalIndex, value, gradient, needGradient)
End Function

' Читает упругий прогноз бетонной составляющей, включая точки вытесненного бетона.
Friend Function TryReadASDEffectiveStress(ByVal point As Long, ByRef strain() As Double, ByRef trial() As Double) As Boolean
    Dim concrete As CCoupledConcreteResponse: Set concrete = OutputConcrete
    If concrete Is Nothing Then Exit Function
    TryReadASDEffectiveStress = concrete.TryReadASDEffectiveStress(point, strain, trial)
End Function

' Читает фактическую ветвь бетонной составляющей от принятой истории
' без записи отклика бетона или стали в пробные буферы.
Friend Function TryReadConcreteBranch(ByVal point As Long, ByRef strain() As Double, _
        ByRef plasticIncrement As Boolean, ByRef principalSign As Long, ByRef substeps As Long) As Boolean
    If Not TypeOf mConcrete Is CCoupledConcreteResponse Then Exit Function
    Dim concrete As CCoupledConcreteResponse: Set concrete = mConcrete
    TryReadConcreteBranch = concrete.TryReadConcreteBranch(point, strain, plasticIncrement, principalSign, substeps)
End Function

' Публикует новый буфер после принятия бетонных проб, без копирования массивов.
Private Sub ICoupledPointResponse_AcceptTrial()
    mConcrete.AcceptTrial
    mAcceptedBuffer = mTrialBuffer
    mTrialBuffer = 3 - mAcceptedBuffer
    mAcceptedSteelUtilization = mTrialSteelUtilization
    mAcceptedLongitudinalUtilization = mTrialLongitudinalUtilization: mAcceptedLongitudinalPoint = mTrialLongitudinalPoint
    mAcceptedSteelPoint = mTrialSteelPoint
    mAcceptedTransversePoint = mTrialTransversePoint
    mAcceptedTransverseUtilization = mTrialTransverseUtilization
    mAcceptedConcreteUtilization = mTrialConcreteUtilization: mAcceptedConcretePoint = mTrialConcretePoint
    mAcceptedConcreteKind = mTrialConcreteKind
End Sub

' Удаляет историю независимого сочетания в обоих материалах.
Private Sub ICoupledPointResponse_ClearHistory()
    mConcrete.ClearHistory
    mAcceptedBuffer = 1: mTrialBuffer = 2
    mTrialSteelUtilization = 0#: mAcceptedSteelUtilization = 0#
    mTrialLongitudinalUtilization = 0#: mAcceptedLongitudinalUtilization = 0#
    mTrialLongitudinalPoint = 0: mAcceptedLongitudinalPoint = 0
    mTrialSteelPoint = 0: mAcceptedSteelPoint = 0
    mTrialTransversePoint = 0: mAcceptedTransversePoint = 0
    mTrialTransverseUtilization = 0#: mAcceptedTransverseUtilization = 0#
    mTrialConcreteUtilization = 0#: mAcceptedConcreteUtilization = 0#
    mTrialConcretePoint = 0: mAcceptedConcretePoint = 0: mTrialConcreteKind = cplNone: mAcceptedConcreteKind = cplNone
    Erase mPlastic: Erase mBackstress: Erase mAxialStress
    If mLastSteel >= mFirstSteel Then
        ReDim mPlastic(mFirstSteel To mLastSteel, 1 To 2)
        ReDim mBackstress(mFirstSteel To mLastSteel, 1 To 2)
        ReDim mAxialStress(mFirstSteel To mLastSteel, 1 To 2)
    End If
End Sub

' Возвращает редакцию исходной схемы материалов и ограничений станции.
Friend Property Get ConfigurationRevision() As Long
    ConfigurationRevision = mConfigurationRevision
End Property

' Сверяет два уже рассчитанных буфера станции. Нулевые веса участвуют в проверке пределов, но не дают результирующих.
Friend Function HasReversibleASDStep(ByVal operators As CCoupledElasticState) As Boolean
    Dim concrete As CCoupledConcreteResponse: Set concrete = OutputConcrete
    If concrete Is Nothing Then Exit Function
    Dim point As Long, x As Double, y As Double, area As Double
    For point = 1 To operators.PointCount
        operators.Point point, x, y, area
        If area <> 0# Then
            If Not concrete.IsReversibleASDPoint(point) Then Exit Function
            If point >= mFirstSteel Then
                If mPlastic(point, mTrialBuffer) <> mPlastic(point, mAcceptedBuffer) Then Exit Function
                If mBackstress(point, mTrialBuffer) <> mBackstress(point, mAcceptedBuffer) Then Exit Function
            End If
        End If
    Next point
    HasReversibleASDStep = True
End Function

' Сохраняет только принятые материальные значения и фактические показатели остановки.
Friend Function CaptureASDHistory() As CCoupledASDStationHistory
    Dim concrete As CCoupledConcreteResponse: Set concrete = OutputConcrete
    If concrete Is Nothing Then Exit Function
    If Not concrete.HasPrincipalBoundaries Then Exit Function
    Dim steel() As Double, revisions() As Long, point As Long
    If mLastSteel >= mFirstSteel Then
        ReDim steel(mFirstSteel To mLastSteel, 1 To 3): ReDim revisions(mFirstSteel To mLastSteel)
        For point = mFirstSteel To mLastSteel
            steel(point, 1) = mPlastic(point, mAcceptedBuffer)
            steel(point, 2) = mBackstress(point, mAcceptedBuffer)
            steel(point, 3) = mAxialStress(point, mAcceptedBuffer)
            revisions(point) = mSteel(point).ConfigurationRevision
        Next point
    Else
        ReDim steel(0 To 0, 1 To 3): ReDim revisions(0 To 0)
    End If
    Dim utilization(acSteel To acConcrete) As Double, points(acSteel To acConcrete) As Long
    utilization(acSteel) = mAcceptedSteelUtilization: points(acSteel) = mAcceptedSteelPoint
    utilization(acLongitudinal) = mAcceptedLongitudinalUtilization: points(acLongitudinal) = mAcceptedLongitudinalPoint
    utilization(acTransverse) = mAcceptedTransverseUtilization: points(acTransverse) = mAcceptedTransversePoint
    utilization(acConcrete) = mAcceptedConcreteUtilization: points(acConcrete) = mAcceptedConcretePoint
    Dim history As New CCoupledASDStationHistory
    history.Initialize Me, mConfigurationRevision, concrete.CaptureAcceptedHistory, steel, revisions, utilization, points, mAcceptedConcreteKind
    Set CaptureASDHistory = history
End Function

' Сверяет расположение стальных точек и тот же неизменяемый набор ограничений.
Friend Function SharesASDHistoryLayout(ByVal firstSteel As Long, ByVal lastSteel As Long, _
        ByVal firstTransverse As Long, ByVal limits As CCoupledASDStrainLimits) As Boolean
    SharesASDHistoryLayout = firstSteel = mFirstSteel And lastSteel = mLastSteel And _
        firstTransverse = mFirstTransverse And (limits Is mConcreteLimits)
End Function

' Проверяет тот же объект диаграммы стержня и редакцию её фактических параметров.
Friend Function UsesSteelHistoryModel(ByVal point As Long, ByVal model As CCoupledSteelModel, ByVal revision As Long) As Boolean
    UsesSteelHistoryModel = (mSteel(point) Is model) And model.ConfigurationRevision = revision
End Function

' Ничего не меняет при проверке совместимости всех материальных данных станции.
Friend Function CanLoadASDHistory(ByVal history As CCoupledASDStationHistory) As Boolean
    If history Is Nothing Then Exit Function
    Dim source As CCoupledReinforcedResponse: Set source = history.Source
    If source Is Nothing Then Exit Function
    If Not source.SharesASDHistoryLayout(mFirstSteel, mLastSteel, mFirstTransverse, mConcreteLimits) Then Exit Function
    Dim concrete As CCoupledConcreteResponse: Set concrete = OutputConcrete
    If concrete Is Nothing Then Exit Function
    If Not concrete.CanLoadASDHistory(source.OutputConcrete, history.Concrete) Then Exit Function
    Dim point As Long
    For point = mFirstSteel To mLastSteel
        If Not source.UsesSteelHistoryModel(point, mSteel(point), history.SteelRevision(point)) Then Exit Function
    Next point
    CanLoadASDHistory = True
End Function

' Загружает принятый отклик в буферы предварительно проверенной станции.
Friend Sub LoadASDHistory(ByVal history As CCoupledASDStationHistory)
    If Not CanLoadASDHistory(history) Then Err.Raise 5, "CCoupledReinforcedResponse", "Снимок несовместим с арматурой или бетоном станции ASD."
    Dim source As CCoupledReinforcedResponse: Set source = history.Source
    Dim concrete As CCoupledConcreteResponse: Set concrete = OutputConcrete
    concrete.LoadASDHistory source.OutputConcrete, history.Concrete
    Dim steel() As Double, utilization() As Double, points() As Long, point As Long
    history.CopyAcceptedSteel steel, utilization, points, mAcceptedConcreteKind
    For point = mFirstSteel To mLastSteel
        mPlastic(point, mAcceptedBuffer) = steel(point, 1)
        mBackstress(point, mAcceptedBuffer) = steel(point, 2)
        mAxialStress(point, mAcceptedBuffer) = steel(point, 3)
    Next point
    mAcceptedSteelUtilization = utilization(acSteel): mAcceptedSteelPoint = points(acSteel)
    mAcceptedLongitudinalUtilization = utilization(acLongitudinal): mAcceptedLongitudinalPoint = points(acLongitudinal)
    mAcceptedTransverseUtilization = utilization(acTransverse): mAcceptedTransversePoint = points(acTransverse)
    mAcceptedConcreteUtilization = utilization(acConcrete): mAcceptedConcretePoint = points(acConcrete)
End Sub

' Ищет знаковый предел внутри линейной оценки поправки поля. Оценка
' применяется только для запуска уточнения на той же материальной истории.
Friend Function SteelBoundaryWithinCorrection(ByVal operators As CCoupledElasticState, ByRef field() As Double, _
        ByRef correction() As Double, ByRef governingPoint As Long, ByRef unresolved As ECoupledSteelUncertainty, _
        Optional ByVal halfStep As Double = 0#, Optional ByRef governingPosition As Double, Optional ByRef governingLimit As Double) As Boolean
    Const ROUNDING_STEP As Double = 2.22044604925031E-16
    Dim point As Long, degree As Long, strain As Double, limit As Double, otherLimit As Double, margin As Double
    Dim side As Long, extent As Long, position As Double, projection() As Double, movement As Double, arithmeticScale As Double
    Dim family As Long, best(0 To 1) As Double, candidates(0 To 1) As Long, exceeded(0 To 1) As Boolean
    Dim positions(0 To 1) As Double, limits(0 To 1) As Double
    If halfStep <> 0# Then
        If operators.HasAxialGradient(field) Or operators.HasAxialGradient(correction) Then extent = 1
    End If
    governingPoint = 0: governingPosition = 0#: governingLimit = 0#
    For point = mFirstSteel To mLastSteel
        family = 0
        If point >= mFirstTransverse Then family = 1
        For side = -extent To extent
            position = side * halfStep
            ReadSteelStrain operators, point, field, strain, limit, position
            operators.CopySteelStrainProjection point, projection, position
            movement = 0#: arithmeticScale = Abs(limit)
            For degree = 1 To UBound(projection)
                movement = movement + Abs(projection(degree) * correction(degree))
                arithmeticScale = arithmeticScale + Abs(projection(degree) * field(degree))
            Next degree
            otherLimit = mSteel(point).SignedStrainLimit(-limit)
            margin = Abs(strain - limit)
            If Abs(strain - otherLimit) < margin Then
                limit = otherLimit: margin = Abs(strain - limit)
                arithmeticScale = arithmeticScale + Abs(limit)
            End If
            If margin <= movement + (4# * UBound(projection) + 12#) * ROUNDING_STEP * arithmeticScale Then
                margin = margin / Abs(limit)
                If candidates(family) = 0 Or margin < best(family) Then
                    candidates(family) = point: best(family) = margin
                    positions(family) = position: limits(family) = limit
                End If
            ElseIf mSteel(point).StrainUtilization(strain) > 1# Then
                exceeded(family) = True ' Достоверное превышение на любой станции определяет статус группы.
            End If
        Next side
    Next point
    unresolved = csuNone
    For family = 0 To 1
        If Not exceeded(family) And candidates(family) <> 0 Then
            If family = 0 Then unresolved = csuLongitudinal Else unresolved = unresolved Or csuTransverse
            If governingPoint = 0 Then
                governingPoint = candidates(family): governingPosition = positions(family): governingLimit = limits(family)
            End If
        End If
    Next family
    SteelBoundaryWithinCorrection = (governingPoint <> 0)
End Function

' Проецирует поле на выбранный знаковый предел той же материальной станции.
Friend Function ProjectSteelBoundary(ByVal operators As CCoupledElasticState, ByVal point As Long, _
        ByRef field() As Double, Optional ByVal position As Double = 0#, Optional ByVal targetLimit As Double = 0#) As Boolean
    Dim strain As Double, limit As Double, projection() As Double
    ReadSteelStrain operators, point, field, strain, limit, position
    If targetLimit = 0# Then targetLimit = limit
    operators.CopySteelStrainProjection point, projection, position
    Dim i As Long, chosen As Long, maximum As Double
    For i = 1 To UBound(projection)
        If Abs(projection(i)) > maximum Then
            maximum = Abs(projection(i)): chosen = i
        End If
    Next i
    If chosen = 0 Then Exit Function
    field(chosen) = field(chosen) + (targetLimit - strain) / projection(chosen)
    ReadSteelStrain operators, point, field, strain, limit, position
    ProjectSteelBoundary = (strain = targetLimit)
End Function

' Проекция текущего поля на ось реального стержня в координате z/L.
Friend Sub ReadSteelStrain(ByVal operators As CCoupledElasticState, ByVal point As Long, _
        ByRef field() As Double, ByRef strain As Double, ByRef limit As Double, Optional ByVal position As Double = 0#)
    Dim tensor(1 To COMPONENT_COUNT) As Double, i As Long
    operators.PointStrainAtStation point, field, position, tensor
    strain = 0#
    For i = 1 To COMPONENT_COUNT
        strain = strain + mDirection(i, point) * tensor(i)
    Next i
    limit = mSteel(point).SignedStrainLimit(strain)
End Sub

' Возвращает группы заданной арматуры. При отсутствии подтверждённой
' чувствительности каждая фактически заданная группа требует уточнения.
Friend Property Get PresentSteelCriteria() As ECoupledSteelUncertainty
    If Not HasSteel Then Exit Property
    Dim groups As ECoupledSteelUncertainty
    If mFirstSteel < mFirstTransverse Then groups = csuLongitudinal
    If mFirstTransverse <= mLastSteel Then groups = groups Or csuTransverse
    PresentSteelCriteria = groups
End Property

' Переключает только бетон частной копии станции прогноза.
Friend Sub EnableGuideIntegration()
    If mCriterionConcrete Is Nothing Then Err.Raise 5, , "Требуется подготовленный спектральный бетон."
    mCriterionConcrete.EnableGuideIntegration
End Sub

' Возвращает квадрат приращения и половину его градиента по инженерным компонентам деформации.
Friend Function IrreversibleIncrementSquare(ByVal point As Long, ByRef strain() As Double, ByVal withGradient As Boolean, _
        ByRef gradient() As Double) As Double
    Dim i As Long
    If withGradient Then
        For i = 1 To 6: gradient(i) = 0#: Next i
    End If
    If point >= mFirstSteel Then
        Dim axial As Double, stress As Double, tangent As Double, plastic As Double, backstress As Double, change As Double
        ReadSteelTrial point, strain, axial, stress, tangent, plastic, backstress
        change = plastic - mPlastic(point, mAcceptedBuffer)
        IrreversibleIncrementSquare = change * change
        If withGradient And change <> 0# Then
            For i = 1 To 6
                gradient(i) = change * (1# - tangent / mSteel(point).ElasticModulus) * mDirection(i, point)
            Next i
        End If
        Exit Function
    End If
    Dim oldT As Double, oldC As Double, newT As Double, newC As Double, dT As Double, dC As Double
    If Not mCriterionConcrete.TryReadAcceptedASDStrains(point, oldT, oldC) Then Err.Raise 5, , "Не прочитана исходная история."
    If Not mCriterionConcrete.TryReadASDStrains(point, strain, newT, newC) Then Err.Raise 5, , "Не прочитана пробная история."
    dT = newT - oldT: dC = newC - oldC
    IrreversibleIncrementSquare = dT * dT + dC * dC
    If Not withGradient Or IrreversibleIncrementSquare = 0# Then Exit Function
    Dim plusT As Double, plusC As Double, minusT As Double, minusC As Double, middle As Double
    Const H As Double = 0.0000000002
    Dim trial(1 To 6) As Double
    For i = 1 To 6: trial(i) = strain(i): Next i
    For i = 1 To 6
        middle = strain(i): trial(i) = middle + H
        If Not mCriterionConcrete.TryReadASDStrains(point, trial, plusT, plusC) Then Err.Raise 5, , "Не вычислена положительная проба."
        trial(i) = middle - H
        If Not mCriterionConcrete.TryReadASDStrains(point, trial, minusT, minusC) Then Err.Raise 5, , "Не вычислена отрицательная проба."
        trial(i) = middle
        gradient(i) = (dT * (plusT - minusT) + dC * (plusC - minusC)) / (2# * H)
    Next i
End Function

' Ограничивает одноосный отклик с той же принятой историей, что и у силовой пробы.
Friend Function ReadSteelIntervalPrice(ByVal point As Long, ByRef center() As Double, ByRef covariance() As Double, _
        ByRef weight() As Double, ByRef stressEnvelope As Double) As Double
    Dim axis(1 To 6) As Double, axial As Double, projected As Double, i As Long
    Dim support As Double, lowStress As Double, highStress As Double, slope As Double, plastic As Double, back As Double
    For i = 1 To 6
        axis(i) = mDirection(i, point)
        axial = axial + axis(i) * center(i): projected = projected + axis(i) * weight(i)
    Next i
    support = CoupledCovarianceSupport(covariance, axis)
    mSteel(point).EvaluateTrial axial - support, mPlastic(point, mAcceptedBuffer), mBackstress(point, mAcceptedBuffer), _
        lowStress, slope, plastic, back
    mSteel(point).EvaluateTrial axial + support, mPlastic(point, mAcceptedBuffer), mBackstress(point, mAcceptedBuffer), _
        highStress, slope, plastic, back
    ' Одноосные ветви устойчивы и имеют неотрицательный наклон на всём интервале.
    ReadSteelIntervalPrice = GeomMin(projected * lowStress, projected * highStress)
    stressEnvelope = GeomMax(Abs(lowStress), Abs(highStress)) * Sqr(axis(1) ^ 2 + axis(2) ^ 2 + axis(3) ^ 2 + _
        2# * (axis(4) ^ 2 + axis(5) ^ 2 + axis(6) ^ 2))
End Function
