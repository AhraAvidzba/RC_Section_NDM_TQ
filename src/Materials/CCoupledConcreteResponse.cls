VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledConcreteResponse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mGuideIntegration As Boolean
Private mPreferSpectralTangent As Boolean

' ==========================================================================
' Пространственный бетон с пластичностью и раздельным повреждением
' ==========================================================================
' CDP использует поверхность Барселоны, гиперболический потенциал и историю
' пластических энергий. ASD использует спектральное разложение и полные
' эквивалентные координаты подготовленных одноосных ветвей. Значения этих
' координат не взаимозаменяемы. Истории исходного и замещённого бетона едины.

Implements ICoupledPointResponse

Private Type TConcreteHistory
    strain(1 To 6) As Double ' Полная деформация принятой точки для локального деления шага.
    stress(1 To 6) As Double ' Напряжения той же принятой точки при точно нулевом приращении.
    effective(1 To 6) As Double ' Эффективный тензор спектрального закона при той же принятой деформации.
    plastic(1 To 6) As Double
    tension As Double ' Пластическая координата CDP либо полная эквивалентная деформация ASD.
    compression As Double ' Положительная мера сжатия в том же контракте выбранного закона.
    ElasticTangentExact As Boolean
    TensionCohesion As Double ' Значения огибающих при тех же Tension и Compression.
    CompressionCohesion As Double
    TensionDamage As Double
    CompressionDamage As Double
    tensionEnergy As Double
    compressionEnergy As Double
    ASDNominalT As Double ' Ордината при хранимой координате. Отрицательная величина отключает повторное использование.
    ASDEffectiveT As Double
    ASDNominalC As Double
    ASDEffectiveC As Double
End Type

Private Const N_COMPONENTS As Long = 6
Private Const PLASTIC_ROUNDOFF As Double = 32# / (2# ^ 52) ' Относительный масштаб округления при восстановлении пластической деформации ASD.
Private Const MATERIAL_ITERATIONS As Long = 70
Private Const STATE_TOLERANCE As Double = 0.0000000005
Private Const YIELD_TOLERANCE_RATIO As Double = 0.00000001 ' Единый допуск для возврата и повторной оценки принятой истории.
Private Const STRAIN_PERTURBATION As Double = 0.000000002
Private Const MIXED_DAMAGE_WEIGHT As Double = 20#
Private Const MAXIMUM_DAMPING As Double = 0.5
Private Const MAX_LOCAL_DIVISIONS As Long = 16
Private Const TENSILE_AXIS_BAND_RATIO As Double = 0.000000000001 ' Непрерывное сопряжение внутри численной полосы q/fc.

' Точные исходные параметры CDP для независимых ненагруженных контрольных массивов.
Private Type TConcreteConfiguration
    modulus As Double
    poisson As Double
    fc0 As Double
    fc As Double
    ft As Double
    peakCompression As Double
    gt As Double
    gc As Double
    localizationLength As Double
    alpha As Double
    gamma As Double
    frictionAngle As Double
    dilationAngle As Double
    eccentricity As Double
End Type
Private mConfiguration As TConcreteConfiguration
Private mConfigurationRevision As Long

' Базовый отклик ASD кэшируется по всем деформациям и эпохе принятой истории.
Private mBaseHistory() As TConcreteHistory
Private mBaseEpoch() As Long, mBaseSubsteps() As Long
Private mHistory() As TConcreteHistory
Private mCommitted As Long, mTrial As Long, mPointCount As Long
Private mTrialEpoch As Long ' Меняется при каждом принятии истории.
Private mCachedEpoch() As Long, mCachedMode() As ECoupledTangentMode
Private mReadEpoch() As Long, mReadMode() As ECoupledTangentMode
Private mReadStrain() As Double, mReadTangent() As Double
Private mCachedTangent() As Double ' Столбцы касательной последней нелинейной пробы каждой точки.
Private mElastic(1 To 6, 1 To 6) As Double
Private mReturn As CCoupledConcreteReturn
Private mTension As CCoupledConcreteEnvelope, mCompression As CCoupledConcreteEnvelope
Private mASDFlow As CCoupledASDFlow
Private mLastFailure As CCoupledMaterialFailure
Private mFt As Double, mFc As Double, mAlpha As Double, mGamma As Double
Private mTensionEnergyDensity As Double, mCompressionEnergyDensity As Double
Private mFrictionMax As Double, mDilationMax As Double
Private mPressureModulus As Double ' 3K: изменение давления от одинакового приращения трёх нормальных деформаций.
Private mApexPotentialOffset As Double ' Эксцентриситет потенциала, умноженный на ft, МПа.
Private mDeviatorCompliance As Double ' 1/(2G): перевод девиатора напряжений в тензорные деформации.

' Готовит единственный набор параметров бетона для текущей секции.
' Прочности в МПа, G в Н/мм, характерная длина в мм, углы в градусах.
' Деформация пика сжатия задаётся положительной величиной.
Friend Sub Initialize(ByVal pointCount As Long, ByVal modulus As Double, ByVal poisson As Double, _
        ByVal fc0 As Double, ByVal fc As Double, ByVal ft As Double, ByVal peakCompression As Double, _
        ByVal gt As Double, ByVal gc As Double, ByVal localizationLength As Double, _
        Optional ByVal alpha As Double = 0.12, Optional ByVal gamma As Double = 3#, _
        Optional ByVal friction As Double = 65#, Optional ByVal dilation As Double = 32#, _
        Optional ByVal eccentricity As Double = 0.1)
    If pointCount < 1 Or modulus <= 0# Or ft <= 0# Or fc0 <= ft Or fc <= fc0 Or _
            gt <= 0# Or gc <= 0# Or localizationLength <= 0# Then _
        InvalidInput "Укажите положительные модули, энергии, характерную длину и прочности ft < fc0 < fc."
    If peakCompression <= fc / modulus Or InvalidDilationAngles(friction, dilation) Then _
        InvalidInput "Проверьте деформацию пика сжатия и углы дилатансии и внутреннего трения."
    If alpha < 0# Or alpha >= 1# Or gamma < 0# Or eccentricity <= 0# Or poisson <= -1# Or poisson >= 0.5 Then _
        InvalidInput "Проверьте коэффициент Пуассона и параметры пластического потенциала."
    If fc0 / ft * (1# - alpha) < 1# + alpha Then _
        InvalidInput "Соотношение начальных прочностей несовместимо с поверхностью текучести."

    mConfigurationRevision = mConfigurationRevision + 1
    Set mASDFlow = Nothing
    Set mReturn = New CCoupledConcreteReturn
    mReturn.Initialize modulus, poisson, alpha, gamma, eccentricity
    CoupledElasticTensor modulus, poisson, mElastic
    mPressureModulus = modulus / (1# - 2# * poisson)
    mDeviatorCompliance = 1# / (2# * mElastic(4, 4))
    Dim calibration As New CCoupledConcreteCalibration
    calibration.Initialize modulus, fc0, fc, ft, peakCompression, gt, gc, localizationLength
    Set mTension = calibration.TensionEnvelope: Set mCompression = calibration.CompressionEnvelope
    mTensionEnergyDensity = gt / localizationLength: mCompressionEnergyDensity = gc / localizationLength
    mAlpha = alpha: mGamma = gamma
    mFt = ft: mFc = fc
    mApexPotentialOffset = eccentricity * ft
    mFrictionMax = friction * GEOM_PI / 180#: mDilationMax = dilation * GEOM_PI / 180#
    With mConfiguration
        .modulus = modulus
        .poisson = poisson
        .fc0 = fc0
        .fc = fc
        .ft = ft
        .peakCompression = peakCompression
        .gt = gt
        .gc = gc
        .localizationLength = localizationLength
        .alpha = alpha
        .gamma = gamma
        .frictionAngle = friction
        .dilationAngle = dilation
        .eccentricity = eccentricity
    End With
    mPointCount = pointCount
    ICoupledPointResponse_ClearHistory
End Sub

' Подключает неизменяемый спектральный закон с собственными таблицами.
' Касательные, пробные буферы и восстановление полей используют общий контракт материала.
Friend Sub InitializeASD(ByVal pointCount As Long, ByVal flow As CCoupledASDFlow)
    If flow Is Nothing Then InvalidInput "Подготовьте спектральный закон бетона."
    If pointCount < 1 Or flow.modulus <= 0# Then InvalidInput "Проверьте число точек и готовность спектрального бетона."
    mConfigurationRevision = mConfigurationRevision + 1
    Set mASDFlow = flow
    Set mReturn = Nothing: Set mTension = Nothing: Set mCompression = Nothing
    CoupledElasticTensor flow.modulus, flow.poisson, mElastic
    mFt = flow.PeakStress(False): mFc = flow.PeakStress(True)
    mPointCount = pointCount
    ICoupledPointResponse_ClearHistory
End Sub

' Возвращает обозначение применённого пространственного закона, отдельно от одноосных диаграмм.
Friend Property Get LawIdentifier() As String
    If mASDFlow Is Nothing Then LawIdentifier = "Barcelona-CDP" Else LawIdentifier = mASDFlow.LawIdentifier
End Property

' Возвращает масштаб CDP-координаты огибающих; ноль означает неприменимость к текущему закону.
Friend Property Get EnvelopeReferenceStress() As Double
    If mASDFlow Is Nothing And mPointCount > 0 Then EnvelopeReferenceStress = mFt
End Property

' Читает принятые полные эквивалентные деформации ASD без обновления материала.
' Обе меры неотрицательны и необратимы; они не являются компонентами тензора.
' Для CDP возвращает False и нули: его пластические координаты имеют иной смысл.
Friend Function TryReadAcceptedASDStrains(ByVal point As Long, ByRef tension As Double, ByRef compression As Double) As Boolean
    tension = 0#: compression = 0#
    If mASDFlow Is Nothing Then Exit Function
    If point < 1 Or point > mPointCount Then InvalidInput "Точка эквивалентных деформаций ASD находится вне подготовленного материала."
    tension = mHistory(point, mCommitted).tension
    compression = mHistory(point, mCommitted).compression
    TryReadAcceptedASDStrains = True
End Function

' Читает координаты принятого либо уже вычисленного пробного буфера без повторного обновления.
' Пробное значение читает владелец сразу после успешной оценки данной точки с recordTrial=True.
Friend Function TryReadBufferedASDStrains(ByVal point As Long, ByVal accepted As Boolean, _
        ByRef tension As Double, ByRef compression As Double) As Boolean
    tension = 0#: compression = 0#
    If mASDFlow Is Nothing Then Exit Function
    If point < 1 Or point > mPointCount Then InvalidInput "Точка эквивалентных деформаций ASD находится вне подготовленного материала."
    Dim buffer As Long: buffer = mTrial
    If accepted Then buffer = mCommitted
    tension = mHistory(point, buffer).tension: compression = mHistory(point, buffer).compression
    TryReadBufferedASDStrains = True
End Function

' При упругом росте эквивалентной координаты обе ординаты равны E*x с точностью округления.
' При разгрузке повреждённой точки координата сохраняется. Рост за упругим участком исключает обратимость.
Friend Function IsReversibleASDPoint(ByVal point As Long) As Boolean
    If mASDFlow Is Nothing Then Exit Function
    If Not mASDFlow.UsesNativeSingleUpdate Then Exit Function
    Dim elastic As Double
    With mHistory(point, mTrial)
        If .tension <> mHistory(point, mCommitted).tension Then
            elastic = mASDFlow.modulus * .tension
            If Abs(.ASDNominalT - elastic) > PLASTIC_ROUNDOFF * elastic Then Exit Function
            If Abs(.ASDEffectiveT - elastic) > PLASTIC_ROUNDOFF * elastic Then Exit Function
        End If
        If .compression <> mHistory(point, mCommitted).compression Then
            elastic = mASDFlow.modulus * .compression
            If Abs(.ASDNominalC - elastic) > PLASTIC_ROUNDOFF * elastic Then Exit Function
            If Abs(.ASDEffectiveC - elastic) > PLASTIC_ROUNDOFF * elastic Then Exit Function
        End If
    End With
    IsReversibleASDPoint = True
End Function

' Проверяет, вышла ли принятая координата сжатия из линейного участка своей ветви ASD.
Friend Function HasAcceptedNonlinearASDCompression(ByVal point As Long) As Boolean
    If mASDFlow Is Nothing Then Exit Function
    If Not mASDFlow.UsesNativeSingleUpdate Then Exit Function
    If point < 1 Or point > mPointCount Then InvalidInput "Точка сжатия ASD находится вне подготовленного материала."
    Dim elastic As Double
    With mHistory(point, mCommitted)
        elastic = mASDFlow.modulus * .compression
        If elastic <= 0# Then Exit Function
        HasAcceptedNonlinearASDCompression = (Abs(.ASDNominalC - elastic) > PLASTIC_ROUNDOFF * elastic Or _
            Abs(.ASDEffectiveC - elastic) > PLASTIC_ROUNDOFF * elastic)
    End With
End Function

' Вычисляет полные эквивалентные деформации кандидата ASD от принятой истории.
' Не меняет принятый или пробный буфер, касательную и исходный массив деформаций.
' Меры относятся к тому же обновлению, что и напряжения; порог разрушения здесь не задаётся.
Friend Function TryReadASDStrains(ByVal point As Long, ByRef strain() As Double, _
        ByRef tension As Double, ByRef compression As Double) As Boolean
    tension = 0#: compression = 0#
    If mASDFlow Is Nothing Then Exit Function
    If point < 1 Or point > mPointCount Then InvalidInput "Точка эквивалентных деформаций ASD находится вне подготовленного материала."
    Dim updated As TConcreteHistory, stress(1 To N_COMPONENTS) As Double, elastic As Boolean, substeps As Long
    If Not UpdateWithSubsteps(strain, mHistory(point, mCommitted), updated, stress, elastic, substeps) Then Exit Function
    tension = updated.tension: compression = updated.compression
    TryReadASDStrains = True
End Function


' Координата растяжения ASD и производная по шести инженерным деформациям на одной принятой истории.
Friend Function TryReadASDTensionMeasure(ByVal point As Long, ByRef strain() As Double, ByRef value As Double, _
        ByRef gradient() As Double, ByVal needGradient As Boolean) As Boolean
    If mASDFlow Is Nothing Then Exit Function
    If point < 1 Or point > mPointCount Then InvalidInput "Точка эквивалентной деформации находится вне подготовленного материала."
    Dim prior(1 To 6) As Double, effective(1 To 6) As Double, i As Long
    For i = 1 To 6
        prior(i) = mHistory(point, mCommitted).strain(i): effective(i) = mHistory(point, mCommitted).effective(i)
    Next i
    If mASDFlow.TryReadTensionMeasure(strain, prior, effective, mHistory(point, mCommitted).tension, value, gradient, needGradient) Then
        TryReadASDTensionMeasure = True: Exit Function
    End If
    Dim compression As Double, plus As Double, minus As Double, perturbed(1 To 6) As Double, component As Long
    Const DIFFERENCE As Double = 0.0000000002
    If Not TryReadASDStrains(point, strain, value, compression) Then Exit Function
    If needGradient Then
        For i = 1 To 6: perturbed(i) = strain(i): Next i
        For component = 1 To 6
            perturbed(component) = strain(component) + DIFFERENCE
            If Not TryReadASDStrains(point, perturbed, plus, compression) Then Exit Function
            perturbed(component) = strain(component) - DIFFERENCE
            If Not TryReadASDStrains(point, perturbed, minus, compression) Then Exit Function
            gradient(component) = (plus - minus) / (2# * DIFFERENCE): perturbed(component) = strain(component)
        Next component
    End If
    TryReadASDTensionMeasure = True
End Function

' Показывает доступность текущей меры сжатия в подготовленном ASD-законе.
Friend Property Get SupportsASDCompressionDrive() As Boolean
    If mASDFlow Is Nothing Then Exit Property
    SupportsASDCompressionDrive = mASDFlow.SupportsCompressionDrive
End Property

' Читает текущую меру сжатия до необратимого максимума, без изменения истории и буферов.
' Эта численная координата сама по себе не является критерием разрушения.
Friend Function TryReadASDCompressionDrive(ByVal point As Long, ByRef strain() As Double, ByRef value As Double, _
        ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True, Optional ByVal tensionActivation As Boolean = False) As Boolean
    If mASDFlow Is Nothing Then Exit Function
    If point < 1 Or point > mPointCount Then InvalidInput "Точка текущей меры сжатия ASD находится вне подготовленного материала."
    Dim prior(1 To 6) As Double, effective(1 To 6) As Double, i As Long
    For i = 1 To 6
        prior(i) = mHistory(point, mCommitted).strain(i): effective(i) = mHistory(point, mCommitted).effective(i)
    Next i
    Dim oldCoordinate As Double: oldCoordinate = mHistory(point, mCommitted).compression
    If tensionActivation Then oldCoordinate = mHistory(point, mCommitted).tension
    TryReadASDCompressionDrive = mASDFlow.TryReadCompressionDrive(strain, prior, effective, _
        oldCoordinate, value, gradient, needGradient, tensionActivation)
End Function

' Читает границы текущего отрезка от принятой истории без пробной записи материала.
Friend Function TryReadASDBackboneCoordinate(ByVal point As Long, ByRef strain() As Double, ByVal compression As Boolean, _
        ByRef value As Double, ByRef gradient() As Double, ByRef lower As Double, ByRef upper As Double, ByRef limits As Long, _
        Optional ByVal needGradient As Boolean = True, Optional ByVal readLimits As Boolean = True) As Boolean
    If mASDFlow Is Nothing Then Exit Function
    If point < 1 Or point > mPointCount Then InvalidInput "Точка отрезка ASD вне подготовленного материала."
    Dim prior(1 To 6) As Double, effective(1 To 6) As Double, component As Long, oldCoordinate As Double
    For component = 1 To 6
        prior(component) = mHistory(point, mCommitted).strain(component)
        effective(component) = mHistory(point, mCommitted).effective(component)
    Next component
    If compression Then oldCoordinate = mHistory(point, mCommitted).compression Else oldCoordinate = mHistory(point, mCommitted).tension
    TryReadASDBackboneCoordinate = mASDFlow.TryReadBackboneCoordinate(strain, prior, effective, oldCoordinate, compression, _
        value, gradient, lower, upper, limits, needGradient, readLimits)
End Function

' Читает координату огибающих в МПа из принятого либо полностью подготовленного пробного буфера.
' Пробный буфер допустим только после успешного расчёта всего кандидата; координата не является критерием разрушения.
Friend Function TryReadBufferedEnvelope(ByVal point As Long, ByVal accepted As Boolean, ByRef value As Double) As Boolean
    If EnvelopeReferenceStress <= 0# Then Exit Function
    If point < 1 Or point > mPointCount Then InvalidInput "Точка координаты огибающих находится вне подготовленного материала."
    Dim buffer As Long: buffer = mTrial
    If accepted Then buffer = mCommitted
    value = mTensionEnergyDensity * mHistory(point, buffer).tensionEnergy + _
        mCompressionEnergyDensity * mHistory(point, buffer).compressionEnergy
    TryReadBufferedEnvelope = True
End Function

' Вычисляет ту же пробную координату от принятой истории без изменения буферов, включая внутреннее деление шага.
Friend Function TryReadEnvelope(ByVal point As Long, ByRef strain() As Double, ByRef value As Double) As Boolean
    If EnvelopeReferenceStress <= 0# Then Exit Function
    If point < 1 Or point > mPointCount Then InvalidInput "Точка координаты огибающих находится вне подготовленного материала."
    Dim updated As TConcreteHistory, stress(1 To N_COMPONENTS) As Double, elastic As Boolean, substeps As Long
    If Not UpdateWithSubsteps(strain, mHistory(point, mCommitted), updated, stress, elastic, substeps) Then Exit Function
    value = mTensionEnergyDensity * updated.tensionEnergy + mCompressionEnergyDensity * updated.compressionEnergy
    TryReadEnvelope = True
End Function

' Передаёт неизменяемый контекст последнего отказа; успешные пробы его не подменяют.
Friend Property Get LastFailure() As CCoupledMaterialFailure
    Set LastFailure = mLastFailure
End Property

' Вычисляет одну пробу и её касательную. Возмущения вычисляются от
' того же принятого состояния, без изменения пробной истории.
Private Function ICoupledPointResponse_EvaluatePoint(ByVal point As Long, ByRef strain() As Double, _
        ByRef stress() As Double, ByRef tangent() As Double, _
        Optional ByVal tangentMode As ECoupledTangentMode = ctmFull, _
        Optional ByVal recordTrial As Boolean = True) As ESolverFailureCode
    Dim updated As TConcreteHistory, virginElastic As Boolean, cachedMode As ECoupledTangentMode
    Dim sameTrial As Boolean, i As Long, j As Long, baseSubsteps As Long, failedComponent As Long
    Dim failureStage As Long: failureStage = 1 ' Название этапа формируется только при фактическом отказе.
    Dim branchConsistent As Boolean
    branchConsistent = (tangentMode = ctmFullBranchConsistent Or tangentMode = ctmRefinedBranchConsistent)
    If (branchConsistent Or tangentMode = ctmCenteredProbe) And recordTrial Then
        ICoupledPointResponse_EvaluatePoint = sfcInvalidConfiguration
        Exit Function
    End If
    cachedMode = ctmStressOnly
    If Not branchConsistent And tangentMode <> ctmCenteredProbe Then sameTrial = MatchesNonlinearTrial(point, strain)
    If sameTrial Then
        updated = mHistory(point, mTrial)
        For i = 1 To N_COMPONENTS: stress(i) = updated.stress(i): Next i
        cachedMode = mCachedMode(point)
    Else
        If recordTrial Then mCachedEpoch(point) = 0 ' Касательная базового поля остаётся пригодной после возмущения.
        If Not CopyASDBase(point, strain, updated, stress, virginElastic, baseSubsteps) Then
            If Not UpdateWithSubsteps(strain, mHistory(point, mCommitted), updated, stress, virginElastic, baseSubsteps) Then GoTo failure
            If Not mASDFlow Is Nothing Then
                mBaseHistory(point) = updated: mBaseSubsteps(point) = baseSubsteps
                mBaseEpoch(point) = mTrialEpoch
            End If
        End If
    End If
    If tangentMode = ctmStressOnly Then GoTo StoreTrial
    If virginElastic And tangentMode <> ctmCenteredProbe Then
        For j = 1 To N_COMPONENTS
            If tangentMode <> ctmAxialGradient Or j = 3 Or j >= 5 Then
                For i = 1 To N_COMPONENTS: tangent(i, j) = mElastic(i, j): Next i
            End If
        Next j
    Else
        failureStage = 2
        Dim keepRead As Boolean
        keepRead = (Not recordTrial And cachedMode = ctmStressOnly And Not mASDFlow Is Nothing)
        If keepRead Then
            If CopyReadTangent(point, strain, tangentMode, tangent) Then Exit Function
        End If
        If Not NonlinearTangent(point, strain, stress, tangent, tangentMode, cachedMode, recordTrial, _
                updated, baseSubsteps, failedComponent) Then GoTo failure
        If keepRead Then SaveReadTangent point, strain, tangentMode, tangent
    End If
StoreTrial:
    If Not recordTrial Then Exit Function
    mHistory(point, mTrial) = updated
    If Not virginElastic Then
        mCachedEpoch(point) = mTrialEpoch
        If tangentMode < cachedMode Then cachedMode = tangentMode
        mCachedMode(point) = cachedMode
    End If
    Exit Function
failure:
    RememberFailure point, failureStage, failedComponent, tangentMode, strain
    ICoupledPointResponse_EvaluatePoint = sfcNumericalFailure
End Function

' Снимает вход и принятую историю, не меняя ни материальных буферов, ни статуса разрушения.
Private Sub RememberFailure(ByVal point As Long, ByVal stage As Long, ByVal component As Long, _
        ByVal mode As ECoupledTangentMode, ByRef requested() As Double)
    Dim prior(1 To 6) As Double, effective(1 To 6) As Double, i As Long, j As Long
    For i = 1 To 6: prior(i) = mHistory(point, mCommitted).strain(i): Next i
    If mASDFlow Is Nothing Then
        For i = 1 To 6
            For j = 1 To 6
                effective(i) = effective(i) + mElastic(i, j) * (prior(j) - mHistory(point, mCommitted).plastic(j))
            Next j
        Next i
    Else
        For i = 1 To 6: effective(i) = mHistory(point, mCommitted).effective(i): Next i
    End If
    Dim snapshot As New CCoupledMaterialFailure
    snapshot.Initialize point, mTrialEpoch, stage, component, mode, LawIdentifier, requested, prior, effective, _
        mHistory(point, mCommitted).tension, mHistory(point, mCommitted).compression
    Set mLastFailure = snapshot
End Sub

' Сравнивает все шесть деформаций точно. Номер принятой истории исключает
' повторное использование после перестановки буферов или восстановления.
Private Function MatchesNonlinearTrial(ByVal point As Long, ByRef strain() As Double) As Boolean
    If mCachedEpoch(point) <> mTrialEpoch Then Exit Function
    Dim i As Long
    For i = 1 To N_COMPONENTS
        If strain(i) <> mHistory(point, mTrial).strain(i) Then Exit Function
    Next i
    MatchesNonlinearTrial = True
End Function

' Сохраняет готовые столбцы при переходе от невязки к полной касательной.
' Все недостающие разности вычисляются от той же принятой истории. При
' возмущении найденные столбцы не заменяют столбцы базовой деформации.
' При заданной материальной ветви предпочтительны те же признаки
' приращения и число подшагов. У точно принятого поля на границе может
' существовать только односторонняя производная соседней ветви.
Private Function NonlinearTangent(ByVal point As Long, ByRef strain() As Double, ByRef stress() As Double, _
        ByRef tangent() As Double, ByVal mode As ECoupledTangentMode, ByVal cachedMode As ECoupledTangentMode, _
        ByVal recordTrial As Boolean, ByRef baseHistory As TConcreteHistory, ByVal baseSubsteps As Long, _
        ByRef failedComponent As Long) As Boolean
    Dim perturbed(1 To N_COMPONENTS) As Double, plus(1 To N_COMPONENTS) As Double, minus(1 To N_COMPONENTS) As Double
    Dim delta As Double, plusOk As Boolean, minusOk As Boolean, unused As Boolean, attempt As Long
    Dim scratch As TConcreteHistory, i As Long, j As Long, gradientColumn As Boolean
    Dim branchConsistent As Boolean, basePlastic As Boolean, basePrincipalSign As Long, sideSubsteps As Long
    Dim atAcceptedPosition As Boolean, plusAdjacent As Boolean, minusAdjacent As Boolean
    branchConsistent = (mode = ctmFullBranchConsistent Or mode = ctmRefinedBranchConsistent)
    Dim spectral As Boolean
    spectral = mPreferSpectralTangent And mode = ctmRefinedBranchConsistent And baseSubsteps = 1
    If (Not branchConsistent Or spectral) And mode <> ctmCenteredProbe And Not mASDFlow Is Nothing And cachedMode <> ctmFull Then
        If mode <> ctmAxialGradient Or cachedMode <> ctmAxialGradient Then
            If TryASDTangent(point, strain, stress, tangent, baseHistory) Then
                If recordTrial Then
                    For j = 1 To N_COMPONENTS
                        If mode <> ctmAxialGradient Or j = 3 Or j >= 5 Then
                            For i = 1 To N_COMPONENTS: mCachedTangent(i, j, point) = tangent(i, j): Next i
                        End If
                    Next j
                End If
                NonlinearTangent = True: Exit Function
            End If
        End If
    End If
    Dim stressOnlyProbe As Boolean
    Dim priorStrain(1 To N_COMPONENTS) As Double, priorEffective(1 To N_COMPONENTS) As Double
    Dim priorT As Double, priorC As Double, priorNominalT As Double, priorEffectiveT As Double
    Dim priorNominalC As Double, priorEffectiveC As Double
    Dim nextT As Double, nextC As Double, effective(1 To N_COMPONENTS) As Double, unusedPlastic(1 To N_COMPONENTS) As Double
    Dim damageT As Double, damageC As Double
    If mode = ctmCenteredProbe And Not mGuideIntegration And Not mASDFlow Is Nothing Then
        stressOnlyProbe = mASDFlow.UsesNativeSingleUpdate
        If stressOnlyProbe Then
            With mHistory(point, mCommitted) ' Обе стороны разности читают одну и ту же принятую историю.
                For i = 1 To N_COMPONENTS: priorStrain(i) = .strain(i): priorEffective(i) = .effective(i): Next i
                priorT = .tension: priorC = .compression
                priorNominalT = .ASDNominalT: priorEffectiveT = .ASDEffectiveT
                priorNominalC = .ASDNominalC: priorEffectiveC = .ASDEffectiveC
            End With
        End If
    End If
    If branchConsistent Then
        ReadBranchSigns baseHistory, mHistory(point, mCommitted), basePlastic, basePrincipalSign
        atAcceptedPosition = (baseSubsteps = 0)
        If atAcceptedPosition Then baseSubsteps = 1 ' Нулевая проба возвращает принятое поле; соседняя проба входит через один возврат.
    End If
    For i = 1 To N_COMPONENTS: perturbed(i) = strain(i): Next i
    For j = 1 To N_COMPONENTS
        gradientColumn = (j = 3 Or j >= 5) ' Продольный градиент имеет компоненты zz, xz, yz.
        If mode <> ctmAxialGradient Or gradientColumn Then
            If cachedMode = ctmFull Or (cachedMode = ctmAxialGradient And gradientColumn) Then
                For i = 1 To N_COMPONENTS: tangent(i, j) = mCachedTangent(i, j, point): Next i
            Else
                delta = STRAIN_PERTURBATION * (1# + Abs(strain(j)))
                If mode = ctmRefinedBranchConsistent Then delta = delta / 64#
                If mode = ctmCenteredProbe Then delta = STRAIN_PERTURBATION * 0.1
                For attempt = 1 To 3
                    perturbed(j) = strain(j) + delta
                    If stressOnlyProbe Then
                        plusOk = mASDFlow.TryStep(perturbed, priorStrain, priorEffective, priorT, priorC, nextT, nextC, effective, _
                            plus, unusedPlastic, damageT, damageC, priorNominalT, priorEffectiveT, priorNominalC, priorEffectiveC, probeOnly:=True)
                    Else
                        plusOk = UpdateWithSubsteps(perturbed, mHistory(point, mCommitted), scratch, plus, unused, sideSubsteps)
                    End If
                    If plusOk And branchConsistent Then
                        plusOk = (sideSubsteps = baseSubsteps)
                        plusAdjacent = plusOk
                        If plusOk Then _
                            plusOk = MatchesBranchSigns(scratch, mHistory(point, mCommitted), basePlastic, basePrincipalSign)
                    Else
                        plusAdjacent = False
                    End If
                    perturbed(j) = strain(j) - delta
                    If stressOnlyProbe Then
                        minusOk = mASDFlow.TryStep(perturbed, priorStrain, priorEffective, priorT, priorC, nextT, nextC, effective, _
                            minus, unusedPlastic, damageT, damageC, priorNominalT, priorEffectiveT, priorNominalC, priorEffectiveC, probeOnly:=True)
                    Else
                        minusOk = UpdateWithSubsteps(perturbed, mHistory(point, mCommitted), scratch, minus, unused, sideSubsteps)
                    End If
                    If minusOk And branchConsistent Then
                        minusOk = (sideSubsteps = baseSubsteps)
                        minusAdjacent = minusOk
                        If minusOk Then _
                            minusOk = MatchesBranchSigns(scratch, mHistory(point, mCommitted), basePlastic, basePrincipalSign)
                    Else
                        minusAdjacent = False
                    End If
                    If plusOk Or minusOk Then Exit For
                    If attempt = 3 And atAcceptedPosition Then
                        plusOk = plusAdjacent: minusOk = (minusAdjacent And Not plusAdjacent)
                        If plusOk Or minusOk Then Exit For
                    End If
                    delta = delta * 0.25 ' На границе ветвей уменьшаем только численное возмущение.
                Next attempt
                perturbed(j) = strain(j)
                If Not plusOk And Not minusOk Then failedComponent = j: Exit Function
                For i = 1 To N_COMPONENTS
                    If plusOk And minusOk Then
                        tangent(i, j) = (plus(i) - minus(i)) / (2# * delta)
                    ElseIf plusOk Then
                        tangent(i, j) = (plus(i) - stress(i)) / delta
                    Else
                        tangent(i, j) = (stress(i) - minus(i)) / delta
                    End If
                    If recordTrial Then mCachedTangent(i, j, point) = tangent(i, j)
                Next i
            End If
        End If
    Next j
    NonlinearTangent = True
End Function

' Передаёт неизменные копии принятого состояния и сверяемой пробы в спектральную производную.
' У ASD нет деления материального приращения; отказ производной оставляет общий разностный путь.
Private Function TryASDTangent(ByVal point As Long, ByRef strain() As Double, ByRef stress() As Double, _
        ByRef tangent() As Double, ByRef updated As TConcreteHistory) As Boolean
    If mGuideIntegration Then Exit Function
    Dim priorStrain(1 To 6) As Double, priorEffective(1 To 6) As Double, effective(1 To 6) As Double, i As Long
    For i = 1 To 6
        priorStrain(i) = mHistory(point, mCommitted).strain(i)
        priorEffective(i) = mHistory(point, mCommitted).effective(i)
        effective(i) = updated.effective(i)
    Next i
    TryASDTangent = mASDFlow.TryTangent(strain, priorStrain, priorEffective, _
        mHistory(point, mCommitted).tension, mHistory(point, mCommitted).compression, stress, effective, _
        updated.tension, updated.compression, tangent)
End Function

' Читает значение пробной поверхности Барселоны в МПа от принятой
' истории. Производная в инженерных деформациях определена при ненулевом
' девиаторе и простом старшем главном напряжении вне границы знака.
Friend Function TryReadTrialYield(ByVal point As Long, ByRef strain() As Double, ByRef value As Double, _
        ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True) As Boolean
    If Not mASDFlow Is Nothing Then Exit Function ' Скалярная поверхность возврата CDP не является границей спектрального обновления.
    If point < 1 Or point > mPointCount Then Exit Function
    Dim c As TConcreteHistory: c = mHistory(point, mCommitted)
    Dim effective(1 To N_COMPONENTS) As Double, i As Long, j As Long
    Dim ex As Double, ey As Double, ez As Double
    ex = strain(1) - c.plastic(1): ey = strain(2) - c.plastic(2): ez = strain(3) - c.plastic(3)
    For i = 1 To 3
        effective(i) = mElastic(i, 1) * ex + mElastic(i, 2) * ey + mElastic(i, 3) * ez
        effective(i + 3) = mElastic(i + 3, i + 3) * (strain(i + 3) - c.plastic(i + 3))
    Next i
    Dim trace As Double, q As Double, high As Double, middle As Double, low As Double
    CoupledStressInvariants effective, trace, q, high, middle, low
    value = CoupledBarcelonaYield(trace, q, high, c.CompressionCohesion, c.TensionCohesion, mAlpha, mGamma)
    If Not needGradient Then TryReadTrialYield = True: Exit Function
    Dim StressScale As Double
    StressScale = GeomMax(1#, GeomMax(Abs(high), Abs(low)))
    If q <= 0.000000000001 * StressScale Or Abs(high) <= 0.000000000001 * StressScale Or _
            high - middle <= 0.000000000001 * StressScale Then Exit Function
    Dim tensor(1 To 3, 1 To 3) As Double, highProjector(1 To 3, 1 To 3) As Double
    For i = 1 To 3: tensor(i, i) = effective(i): Next i
    tensor(1, 2) = effective(4): tensor(2, 1) = effective(4)
    tensor(1, 3) = effective(5): tensor(3, 1) = effective(5)
    tensor(2, 3) = effective(6): tensor(3, 2) = effective(6)
    Dim k As Long, divisor As Double, x As Double, branchSlope As Double
    divisor = (high - middle) * (high - low)
    For i = 1 To 3
        For j = 1 To 3
            x = -(middle + low) * tensor(i, j)
            For k = 1 To 3: x = x + tensor(i, k) * tensor(k, j): Next k
            If i = j Then x = x + middle * low
            highProjector(i, j) = x / divisor
        Next j
    Next i
    branchSlope = mGamma
    If high > 0# Then _
        branchSlope = (c.CompressionCohesion / c.TensionCohesion) * (1# - mAlpha) - (1# + mAlpha)
    Dim derivative(1 To N_COMPONENTS) As Double
    For i = 1 To 3
        derivative(i) = (mAlpha + 1.5 * (effective(i) - trace / 3#) / q + branchSlope * highProjector(i, i)) / (1# - mAlpha)
    Next i
    derivative(4) = (3# * effective(4) / q + 2# * branchSlope * highProjector(1, 2)) / (1# - mAlpha)
    derivative(5) = (3# * effective(5) / q + 2# * branchSlope * highProjector(1, 3)) / (1# - mAlpha)
    derivative(6) = (3# * effective(6) / q + 2# * branchSlope * highProjector(2, 3)) / (1# - mAlpha)
    For j = 1 To N_COMPONENTS
        gradient(j) = 0#
        For i = 1 To N_COMPONENTS: gradient(j) = gradient(j) + derivative(i) * mElastic(i, j): Next i
    Next j
    TryReadTrialYield = True
End Function

' Сообщает, что подготовленный материал предоставляет знаковые границы спектрального прогноза.
Friend Property Get HasPrincipalBoundaries() As Boolean
    HasPrincipalBoundaries = Not (mASDFlow Is Nothing)
End Property

' Читает конкретную знаковую границу ASD из принятого эффективного тензора без обновления буферов.
' Номер главного напряжения идёт от наибольшего к наименьшему; это не поверхность разрушения.
Friend Function TryReadPrincipalBoundary(ByVal point As Long, ByRef strain() As Double, ByVal principalIndex As Long, _
        ByRef value As Double, ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True) As Boolean
    If mASDFlow Is Nothing Or point < 1 Or point > mPointCount Then Exit Function
    Dim priorStrain(1 To 6) As Double, priorEffective(1 To 6) As Double, i As Long
    For i = 1 To 6
        priorStrain(i) = mHistory(point, mCommitted).strain(i)
        priorEffective(i) = mHistory(point, mCommitted).effective(i)
    Next i
    TryReadPrincipalBoundary = mASDFlow.TryReadPrincipalBoundary(strain, priorStrain, priorEffective, principalIndex, value, gradient, needGradient)
End Function

' Читает упругий прогноз ASD без записи пробных напряжений или истории.
Friend Function TryReadASDEffectiveStress(ByVal point As Long, ByRef strain() As Double, ByRef trial() As Double) As Boolean
    If mASDFlow Is Nothing Or point < 1 Or point > mPointCount Then Exit Function
    Dim priorStrain(1 To 6) As Double, priorEffective(1 To 6) As Double, i As Long
    For i = 1 To 6
        priorStrain(i) = mHistory(point, mCommitted).strain(i)
        priorEffective(i) = mHistory(point, mCommitted).effective(i)
    Next i
    TryReadASDEffectiveStress = mASDFlow.TryReadEffectiveTrialStress(strain, priorStrain, priorEffective, trial)
End Function

' Возвращает признаки фактически вычисленной пробы от принятой истории:
' пластическое приращение, знак старшего главного напряжения и подшаги.
' Ноль подшагов означает точное совпадение с принятой деформацией.
Friend Function TryReadConcreteBranch(ByVal point As Long, ByRef strain() As Double, _
        ByRef plasticIncrement As Boolean, ByRef principalSign As Long, ByRef substeps As Long) As Boolean
    If point < 1 Or point > mPointCount Then Exit Function
    Dim updated As TConcreteHistory, stress(1 To N_COMPONENTS) As Double, virginElastic As Boolean
    If Not UpdateWithSubsteps(strain, mHistory(point, mCommitted), updated, stress, virginElastic, substeps) Then Exit Function
    ReadBranchSigns updated, mHistory(point, mCommitted), plasticIncrement, principalSign
    TryReadConcreteBranch = True
End Function

' Сравнивает с принятой пластической деформацией. Знак старшего
' номинального напряжения совпадает со знаком эффективного при
' положительном множителе повреждения.
Private Sub ReadBranchSigns(ByRef updated As TConcreteHistory, ByRef committed As TConcreteHistory, _
        ByRef plasticIncrement As Boolean, ByRef principalSign As Long)
    plasticIncrement = HasPlasticIncrement(updated, committed)
    principalSign = PrincipalStressSign(updated)
End Sub

' Проверяет сохранение знаковых признаков материального возврата
' при одном возмущении касательной.
Private Function MatchesBranchSigns(ByRef updated As TConcreteHistory, ByRef committed As TConcreteHistory, _
        ByVal basePlastic As Boolean, ByVal basePrincipalSign As Long) As Boolean
    If HasPlasticIncrement(updated, committed) <> basePlastic Then Exit Function
    MatchesBranchSigns = (PrincipalStressSign(updated) = basePrincipalSign)
End Function
' Вычисляет признак пластического приращения по тем же компонентным границам.
Private Function HasPlasticIncrement(ByRef updated As TConcreteHistory, ByRef committed As TConcreteHistory) As Boolean
    Dim i As Long, strainScale As Double, threshold As Double
    If Not mASDFlow Is Nothing Then
        For i = 1 To N_COMPONENTS
            strainScale = GeomMax(strainScale, GeomMax(Abs(updated.strain(i)), Abs(committed.strain(i))))
            strainScale = GeomMax(strainScale, GeomMax(Abs(updated.plastic(i)), Abs(committed.plastic(i))))
        Next i
        threshold = PLASTIC_ROUNDOFF * strainScale
    End If
    For i = 1 To N_COMPONENTS
        If Abs(updated.plastic(i) - committed.plastic(i)) > threshold Then HasPlasticIncrement = True: Exit Function
    Next i
End Function

' Положительный диагональный элемент или отрицательный минор порядка два гарантирует положительное собственное значение.
' Отрицательная верхняя оценка Гершгорина гарантирует отрицательный спектр. Около нуля используется исходный алгоритм.
Private Function PrincipalStressSign(ByRef updated As TConcreteHistory) As Long
    Dim stress(1 To N_COMPONENTS) As Double, i As Long, stressScale As Double
    Dim trace As Double, q As Double, high As Double, middle As Double, low As Double
    For i = 1 To N_COMPONENTS: stress(i) = updated.stress(i): Next i
    If Not mASDFlow Is Nothing Then
        For i = 1 To N_COMPONENTS: stressScale = GeomMax(stressScale, Abs(stress(i))): Next i
        If stressScale < 1E+100 Then
            Dim margin As Double, determinantMargin As Double
            margin = 0.0000001 * GeomMax(1#, stressScale): determinantMargin = margin * stressScale
            If stress(1) > margin Or stress(2) > margin Or stress(3) > margin Then
                PrincipalStressSign = 1: Exit Function
            End If
            If stress(4) ^ 2 - stress(1) * stress(2) > determinantMargin Or _
                    stress(5) ^ 2 - stress(1) * stress(3) > determinantMargin Or _
                    stress(6) ^ 2 - stress(2) * stress(3) > determinantMargin Then
                PrincipalStressSign = 1: Exit Function
            End If
            If stress(1) + Abs(stress(4)) + Abs(stress(5)) < -margin And _
                    stress(2) + Abs(stress(4)) + Abs(stress(6)) < -margin And _
                    stress(3) + Abs(stress(5)) + Abs(stress(6)) < -margin Then
                PrincipalStressSign = -1: Exit Function
            End If
        End If
    End If
    CoupledStressInvariants stress, trace, q, high, middle, low
    PrincipalStressSign = Sgn(high)
End Function


' Восстанавливает напряжения и историю точки вывода на известном принятом
' поле. Точка не участвует в равновесии, её касательная не нужна.
Friend Function EvaluateOutputPoint(ByVal point As Long, ByRef strain() As Double, ByRef stress() As Double) As Boolean
    Dim updated As TConcreteHistory, virginElastic As Boolean
    If Not UpdateWithSubsteps(strain, mHistory(point, mCommitted), updated, stress, virginElastic) Then Exit Function
    mHistory(point, mTrial) = updated
    mCachedEpoch(point) = 0
    EvaluateOutputPoint = True
End Function

' Подтверждает вычисленный шаг точек вывода перед переходом к следующему полю.
Friend Sub AcceptOutputPoints()
    ICoupledPointResponse_AcceptTrial
End Sub

' При отказе обратного Эйлера делит локальный путь деформации. Все
' попытки начинают от того же материала. Промежуточные подшаги не
' переходят в принятое состояние до приёмки всего сечения.
' ASD вычисляет выбранное обновление и при нулевом приращении: сохранённое напряжение не заменяет новый пробный отклик.
Private Function UpdateWithSubsteps(ByRef strain() As Double, ByRef committed As TConcreteHistory, _
        ByRef updated As TConcreteHistory, ByRef stress() As Double, ByRef virginElastic As Boolean, _
        Optional ByRef substeps As Long = 0) As Boolean
    Dim i As Long, moved As Boolean
    substeps = 0
    For i = 1 To N_COMPONENTS
        If strain(i) <> committed.strain(i) Then
            moved = True
            Exit For
        End If
    Next i
    If Not moved And mASDFlow Is Nothing Then
        updated = committed
        For i = 1 To N_COMPONENTS: stress(i) = committed.stress(i): Next i
        virginElastic = committed.ElasticTangentExact
        UpdateWithSubsteps = True
        Exit Function
    End If
    If mGuideIntegration Then
        Dim midpoint(1 To 6) As Double, halfway As TConcreteHistory, midStress(1 To 6) As Double
        For i = 1 To 6: midpoint(i) = committed.strain(i) + 0.5 * (strain(i) - committed.strain(i)): Next i
        If Not UpdateASDPoint(midpoint, committed, halfway, midStress) Then Exit Function
        StoreStatePosition halfway, midpoint, midStress
        If Not UpdateASDPoint(strain, halfway, updated, stress) Then Exit Function
        StoreStatePosition updated, strain, stress
        substeps = 2: virginElastic = False: updated.ElasticTangentExact = False
        UpdateWithSubsteps = True: Exit Function
    End If
    If UpdatePoint(strain, committed, updated, stress, virginElastic) Then
        StoreStatePosition updated, strain, stress
        substeps = 1
        updated.ElasticTangentExact = virginElastic
        UpdateWithSubsteps = True
        Exit Function
    End If
    If Not mASDFlow Is Nothing Then Exit Function ' Спектральный шаг замыкается при фиксированной деформации, без скрытой смены пути её приращения.
    Dim divisions As Long, stepIndex As Long, intermediate(1 To N_COMPONENTS) As Double
    Dim history As TConcreteHistory, fraction As Double, succeeded As Boolean
    divisions = 2
    Do
        history = committed
        For stepIndex = 1 To divisions
            fraction = CDbl(stepIndex) / divisions
            For i = 1 To N_COMPONENTS
                If stepIndex = divisions Then
                    intermediate(i) = strain(i)
                Else
                    intermediate(i) = committed.strain(i) + fraction * (strain(i) - committed.strain(i))
                End If
            Next i
            succeeded = UpdatePoint(intermediate, history, updated, stress, virginElastic)
            If Not succeeded Then Exit For
            history = updated
        Next stepIndex
        If succeeded Then
            substeps = divisions
            StoreStatePosition updated, strain, stress
            virginElastic = False
            updated.ElasticTangentExact = False
            UpdateWithSubsteps = True
            Exit Function
        End If
        divisions = divisions * 2
    Loop While divisions <= MAX_LOCAL_DIVISIONS
End Function

' Сохраняет сопряжённые полную деформацию и напряжения данной пробы.
Private Sub StoreStatePosition(ByRef history As TConcreteHistory, ByRef strain() As Double, ByRef stress() As Double)
    Dim i As Long
    For i = 1 To N_COMPONENTS
        history.strain(i) = strain(i)
        history.stress(i) = stress(i)
    Next i
End Sub

' Меняет владение готовыми массивами без покомпонентной записи истории.
Private Sub ICoupledPointResponse_AcceptTrial()
    mCommitted = mTrial: mTrial = 3 - mCommitted
    mTrialEpoch = mTrialEpoch + 1
End Sub

' Выделяет пустые истории всех бетонных, включая замещённые, точек.
Private Sub ICoupledPointResponse_ClearHistory()
    Set mLastFailure = Nothing
    If mASDFlow Is Nothing Then
        Erase mBaseHistory: Erase mBaseEpoch: Erase mBaseSubsteps
        Erase mReadEpoch: Erase mReadMode: Erase mReadStrain: Erase mReadTangent
    Else
        ReDim mBaseHistory(1 To mPointCount), mBaseEpoch(1 To mPointCount), mBaseSubsteps(1 To mPointCount)
        Dim slots As Long: slots = 2 * mPointCount
        ReDim mReadEpoch(1 To slots), mReadMode(1 To slots)
        ReDim mReadStrain(1 To N_COMPONENTS, 1 To slots)
        ReDim mReadTangent(1 To N_COMPONENTS, 1 To N_COMPONENTS, 1 To slots)
    End If
    ReDim mHistory(1 To mPointCount, 1 To 2)
    ReDim mCachedEpoch(1 To mPointCount): ReDim mCachedMode(1 To mPointCount)
    ReDim mCachedTangent(1 To N_COMPONENTS, 1 To N_COMPONENTS, 1 To mPointCount)
    mCommitted = 1: mTrial = 2
    mTrialEpoch = 1
    Dim point As Long, initial As TConcreteHistory, unusedStress As Double
    initial.ElasticTangentExact = (mASDFlow Is Nothing)
    initial.ASDNominalT = -1#: initial.ASDNominalC = -1#
    If mASDFlow Is Nothing Then
        mTension.Evaluate 0#, unusedStress, initial.TensionCohesion, initial.TensionDamage, initial.tensionEnergy
        mCompression.Evaluate 0#, unusedStress, initial.CompressionCohesion, initial.CompressionDamage, initial.compressionEnergy
    End If
    For point = 1 To mPointCount: mHistory(point, mCommitted) = initial: Next point
End Sub

' Читает напряжения принятой точки квадратуры без повторного решения материала.
Friend Sub CopyAcceptedStress(ByVal point As Long, ByRef stress() As Double)
    Dim i As Long
    For i = 1 To N_COMPONENTS: stress(i) = mHistory(point, mCommitted).stress(i): Next i
End Sub

' Снимает одноосную огибающую из фактического закона данного бетона.
' Отрицательная ветвь передаётся от начала к хвосту сжатия.
Friend Sub CopyCalibrationPoints(ByVal compression As Boolean, ByVal modulus As Double, _
        ByRef strain() As Double, ByRef stress() As Double)
    If Not mASDFlow Is Nothing Then
        If modulus <> mASDFlow.modulus Then InvalidInput "Модуль вывода диаграммы не совпадает с фактическим спектральным материалом."
        mASDFlow.CopyCurve compression, strain, stress
        Exit Sub
    End If
    If compression Then
        mCompression.CopyCalibrationPoints modulus, -1#, strain, stress
    Else
        mTension.CopyCalibrationPoints modulus, 1#, strain, stress
    End If
End Sub

' Возвращает меры повреждения принятой точки для диагностики: доли энергии CDP
' или факторы потери жёсткости спектрального закона. Это не критерий разрушения сечения.
Friend Sub AcceptedPointDamage(ByVal point As Long, ByRef tensionEnergy As Double, ByRef compressionEnergy As Double)
    If mASDFlow Is Nothing Then
        tensionEnergy = mHistory(point, mCommitted).tensionEnergy
        compressionEnergy = mHistory(point, mCommitted).compressionEnergy
    Else
        tensionEnergy = mHistory(point, mCommitted).TensionDamage
        compressionEnergy = mHistory(point, mCommitted).CompressionDamage
    End If
End Sub

' Находит совместную пробу пластического возврата, энергий и дилатансии.
' Фиксированная точка чувствительных ветвей проверяется до выхода.
Private Function UpdatePoint(ByRef strain() As Double, ByRef committed As TConcreteHistory, _
        ByRef updated As TConcreteHistory, ByRef apparent() As Double, ByRef virginElastic As Boolean) As Boolean
    If Not mASDFlow Is Nothing Then
        virginElastic = False
        UpdatePoint = UpdateASDPoint(strain, committed, updated, apparent)
        Exit Function
    End If
    Dim elastic(1 To N_COMPONENTS) As Double, effective(1 To N_COMPONENTS) As Double
    Dim increment(1 To N_COMPONENTS) As Double
    Dim i As Long, j As Long, strainX As Double, strainY As Double, strainZ As Double
    strainX = strain(1) - committed.plastic(1)
    strainY = strain(2) - committed.plastic(2)
    strainZ = strain(3) - committed.plastic(3)
    ' Изотропная упругость разделяет нормальный блок и независимые сдвиги. Порядок сложения нормальных вкладов сохранён.
    elastic(1) = mElastic(1, 1) * strainX + mElastic(1, 2) * strainY + mElastic(1, 3) * strainZ
    elastic(2) = mElastic(2, 1) * strainX + mElastic(2, 2) * strainY + mElastic(2, 3) * strainZ
    elastic(3) = mElastic(3, 1) * strainX + mElastic(3, 2) * strainY + mElastic(3, 3) * strainZ
    elastic(4) = mElastic(4, 4) * (strain(4) - committed.plastic(4))
    elastic(5) = mElastic(5, 5) * (strain(5) - committed.plastic(5))
    elastic(6) = mElastic(6, 6) * (strain(6) - committed.plastic(6))
    Dim tension As Double, compression As Double, dilationRate As Double
    Dim nextTension As Double, nextCompression As Double, nextDilation As Double
    Dim plasticMultiplier As Double, multiplierDivisor As Double, trace As Double, q As Double
    Dim high As Double, mid As Double, low As Double
    Dim trialTrace As Double, trialQ As Double, trialHigh As Double, trialMid As Double, trialLow As Double
    Dim ct As Double, cc As Double, dt As Double, dc As Double, kt As Double, kc As Double
    Dim unusedStress As Double, r As Double, residual As Double
    Dim deltaTension As Double, deltaCompression As Double, deltaDilation As Double
    tension = committed.tension: compression = committed.compression
    virginElastic = False
    updated = committed
    ct = committed.TensionCohesion: cc = committed.CompressionCohesion
    dt = committed.TensionDamage: dc = committed.CompressionDamage
    kt = committed.tensionEnergy: kc = committed.compressionEnergy
    CoupledStressInvariants elastic, trialTrace, trialQ, trialHigh, trialMid, trialLow
    r = PositiveStressFraction(trialHigh, trialMid, trialLow)
    residual = CoupledBarcelonaYield(trialTrace, trialQ, trialHigh, cc, ct, mAlpha, mGamma)
    Dim firstReturnReady As Boolean, deviatorFactor As Double
    multiplierDivisor = 1# ' Регулярный возврат отдаёт непосредственно множитель.
    If residual > 0# And residual <= YIELD_TOLERANCE_RATIO * cc Then
        dilationRate = CurrentDilation(kt, kc, r, trialTrace, trialQ)
        firstReturnReady = mReturn.TryRegularNearYield(elastic, trialTrace, trialQ, trialHigh, cc, ct, mFt, _
            dilationRate, residual, effective, increment, plasticMultiplier, deviatorFactor)
    End If
    If residual <= YIELD_TOLERANCE_RATIO * cc And Not firstReturnReady Then
        Dim fraction As Double
        fraction = (1# - r * dt) * (1# - dc)
        For i = 1 To N_COMPONENTS: apparent(i) = fraction * elastic(i): Next i
        virginElastic = (tension = 0# And compression = 0# And residual < -0.0002 * cc)
        UpdatePoint = True
        Exit Function
    End If

    If Not firstReturnReady Then dilationRate = CurrentDilation(kt, kc, r, trialTrace, trialQ)
    Dim trialMean As Double, highDev As Double, midDev As Double, lowDev As Double
    trialMean = trialTrace / 3#
    highDev = trialHigh - trialMean: midDev = trialMid - trialMean: lowDev = trialLow - trialMean
    Dim mean As Double, plasticMean As Double, plasticFactor As Double
    Dim eHigh As Double, eLow As Double
    Dim apexTransition As Boolean
    For j = 1 To MATERIAL_ITERATIONS + 1 ' После штатного цикла допускается один скалярный возврат.
        apexTransition = (j > MATERIAL_ITERATIONS)
        If apexTransition Then
            If Not TryTensileApexTransition(elastic, committed, trialTrace, trialQ, highDev, lowDev, _
                    effective, increment, dilationRate, plasticMultiplier, deviatorFactor) Then Exit Function
            multiplierDivisor = 1#
        ElseIf j > 1 Or Not firstReturnReady Then
            If Not mReturn.Correct(elastic, trialTrace, trialQ, trialHigh, cc, ct, mFt, dilationRate, _
                    effective, increment, plasticMultiplier, deviatorFactor, multiplierDivisor) Then
                If j <> 1 Or dilationRate <> 0# Or mDilationMax = 0# Then Exit Function
                ' Нулевая начальная дилатансия не позволяет уменьшить давление в растягивающей пробе.
                ' Начальное значение можно взять положительным, но принять только корень всех исходных условий ниже.
                dilationRate = Tan(mDilationMax)
                If Not mReturn.Correct(elastic, trialTrace, trialQ, trialHigh, cc, ct, mFt, dilationRate, _
                        effective, increment, plasticMultiplier, deviatorFactor, multiplierDivisor) Then Exit Function
            End If
        End If
        ' Изотропный возврат меняет среднее и масштаб девиатора, сохраняя его главные оси.
        trace = effective(1) + effective(2) + effective(3)
        mean = trace / 3#: q = deviatorFactor * trialQ
        high = mean + deviatorFactor * highDev
        mid = mean + deviatorFactor * midDev
        low = mean + deviatorFactor * lowDev
        r = PositiveStressFraction(high, mid, low)
        plasticMean = (increment(1) + increment(2) + increment(3)) / 3#
        plasticFactor = (1# - deviatorFactor) * mDeviatorCompliance
        eHigh = plasticMean + plasticFactor * highDev: eLow = plasticMean + plasticFactor * lowDev
        nextTension = committed.tension
        nextCompression = committed.compression
        If eHigh > 0# Then nextTension = nextTension + r * eHigh
        If eLow < 0# Then nextCompression = nextCompression - (1# - r) * eLow
        mTension.Evaluate nextTension, unusedStress, ct, dt, kt
        mCompression.Evaluate nextCompression, unusedStress, cc, dc, kc
        nextDilation = CurrentDilation(kt, kc, r, trace, q)
        deltaTension = nextTension - tension
        deltaCompression = nextCompression - compression
        deltaDilation = nextDilation - dilationRate
        residual = CoupledBarcelonaYield(trace, q, high, cc, ct, mAlpha, mGamma)
        If apexTransition Then
            If r <> 1# Or nextCompression <> committed.compression Then Exit Function
            If (1# + MIXED_DAMAGE_WEIGHT) * kt < 1# Then Exit Function
            ' Пластические координаты выведены непосредственно из найденного поля.
            ' Проверяются заново поверхность и закон с обновлённой историей.
            If Abs(residual) > YIELD_TOLERANCE_RATIO * cc Or Abs(deltaDilation) > STATE_TOLERANCE Then Exit Function
            If Not DilationConsistent(Abs(deltaDilation), plasticMultiplier, multiplierDivisor, _
                    YIELD_TOLERANCE_RATIO * cc / mPressureModulus) Then Exit Function
            Exit For
        End If
        If Abs(deltaTension) <= STATE_TOLERANCE * (mFt / mElastic(3, 3) + nextTension) And _
                Abs(deltaCompression) <= STATE_TOLERANCE * (mFc / mElastic(3, 3) + nextCompression) And _
                Abs(deltaDilation) <= STATE_TOLERANCE And Abs(residual) <= YIELD_TOLERANCE_RATIO * cc Then
            ' У вершины даже малое изменение угла может вывести давление за допуск поверхности.
            If DilationConsistent(Abs(deltaDilation), plasticMultiplier, multiplierDivisor, _
                    YIELD_TOLERANCE_RATIO * cc / mPressureModulus) Then Exit For
        End If
        tension = tension + MAXIMUM_DAMPING * deltaTension
        compression = compression + MAXIMUM_DAMPING * deltaCompression
        dilationRate = dilationRate + MAXIMUM_DAMPING * deltaDilation
        mTension.Evaluate tension, unusedStress, ct, dt, kt
        mCompression.Evaluate compression, unusedStress, cc, dc, kc
    Next j

    fraction = (1# - r * dt) * (1# - dc)
    For i = 1 To N_COMPONENTS
        updated.plastic(i) = committed.plastic(i) + increment(i)
        apparent(i) = fraction * effective(i)
    Next i
    updated.tension = nextTension: updated.compression = nextCompression
    updated.TensionCohesion = ct: updated.CompressionCohesion = cc
    updated.TensionDamage = dt: updated.CompressionDamage = dc
    updated.tensionEnergy = kt: updated.compressionEnergy = kc
    UpdatePoint = True
End Function

' Передаёт спектральному закону копии принятого тензора и координат истории.
' Неудачная проба не изменяет ни принятый, ни подготовленный общий материал.
Private Function UpdateASDPoint(ByRef strain() As Double, ByRef committed As TConcreteHistory, _
        ByRef updated As TConcreteHistory, ByRef apparent() As Double) As Boolean
    Dim priorStrain(1 To 6) As Double, priorEffective(1 To 6) As Double
    Dim effective(1 To 6) As Double, plastic(1 To 6) As Double, i As Long
    updated = committed
    For i = 1 To 6: priorStrain(i) = committed.strain(i): priorEffective(i) = committed.effective(i): Next i
    If Not mASDFlow.TryStep(strain, priorStrain, priorEffective, committed.tension, committed.compression, _
            updated.tension, updated.compression, effective, apparent, plastic, updated.TensionDamage, updated.CompressionDamage, _
            committed.ASDNominalT, committed.ASDEffectiveT, committed.ASDNominalC, committed.ASDEffectiveC, _
            updated.ASDNominalT, updated.ASDEffectiveT, updated.ASDNominalC, updated.ASDEffectiveC) Then Exit Function
    For i = 1 To 6: updated.effective(i) = effective(i): updated.plastic(i) = plastic(i): Next i
    UpdateASDPoint = True
End Function

' Сверяет изменение объёмной деформации с тем же допуском поверхности.
' Масштабирует обе части неравенства, если множитель хранится дробью.
Private Function DilationConsistent(ByVal change As Double, ByVal multiplier As Double, _
        ByVal divisor As Double, ByVal tolerance As Double) As Boolean
    If divisor = 1# Then
        DilationConsistent = (change * multiplier <= tolerance)
    Else
        Dim largest As Double: largest = GeomMax(change, divisor)
        DilationConsistent = ((change / largest) * multiplier <= (divisor / largest) * tolerance)
    End If
End Function

' Возвращает долю положительных главных напряжений по абсолютной сумме.
Private Function PositiveStressFraction(ByVal high As Double, ByVal mid As Double, ByVal low As Double) As Double
    If high <= 0# Then Exit Function ' Упорядоченный спектр без растягивающих напряжений.
    If low >= 0# Then
        PositiveStressFraction = 1# ' При полностью растянутом спектре доля задаётся точно.
        Exit Function
    End If
    Dim denominator As Double
    denominator = Abs(high) + Abs(mid) + Abs(low)
    If denominator = 0# Then Exit Function
    If high > 0# Then PositiveStressFraction = high
    If mid > 0# Then PositiveStressFraction = PositiveStressFraction + mid
    If low > 0# Then PositiveStressFraction = PositiveStressFraction + low
    If PositiveStressFraction >= denominator Then
        PositiveStressFraction = 1# ' Округление суммы не создаёт отрицательную долю сжатия.
    Else
        PositiveStressFraction = PositiveStressFraction / denominator
    End If
End Function

' Считает дилатансию по накопленной энергии и напорному состоянию.
' Верхняя граница углов действует при сдвиге и при гидростатическом
' растяжении. После полного повреждения углы достигают своего предела.
Private Function CurrentDilation(ByVal kt As Double, ByVal kc As Double, ByVal r As Double, _
        ByVal trace As Double, ByVal q As Double) As Double
    Dim mixed As Double, confine As Double, exponent As Double
    mixed = 1# - (1# - (1# + MIXED_DAMAGE_WEIGHT * r) * kt) * (1# - (1# - r) * kc)
    If mixed <= 0# Then Exit Function
    If mixed > 1# Then mixed = 1#
    confine = 1#
    If q <= 0# Then
        confine = 1#
    ElseIf trace > 0# And q < TENSILE_AXIS_BAND_RATIO * mFc Then
        confine = TensileApexConfinement(trace, q)
    ElseIf q > TENSILE_AXIS_BAND_RATIO * mFc Or (trace > 0# And q >= TENSILE_AXIS_BAND_RATIO * mFc) Then
        exponent = -(1# + trace / q) * trace / mFc
        If exponent < 0# Then confine = Exp(exponent)
    End If
    Dim sinFriction As Double, sinPeakDilation As Double, sinConstantVolume As Double, sinCurrentFriction As Double
    Dim sinDilation As Double
    sinFriction = Sin(mFrictionMax * confine)
    sinPeakDilation = Sin(mDilationMax * confine)
    sinConstantVolume = (sinFriction - sinPeakDilation) / (1# - sinFriction * sinPeakDilation)
    sinCurrentFriction = 2# * Sqr(mixed) / (1# + mixed) * sinFriction
    If sinCurrentFriction <= sinConstantVolume Then Exit Function
    sinDilation = (sinCurrentFriction - sinConstantVolume) / (1# - sinCurrentFriction * sinConstantVolume)
    CurrentDilation = sinDilation / Sqr((1# - sinDilation) * (1# + sinDilation))
End Function

' Сопрягает гидростатическое значение и направленный закон в узкой полосе q.
' Вес (1-s)^3(1+3s+6s?) имеет нулевые первую и вторую производные на концах.
' Непрерывное сопряжение — численное допущение модели около оси растяжения.
Private Function TensileApexConfinement(ByVal trace As Double, ByVal q As Double) As Double
    Dim s As Double: s = q / (TENSILE_AXIS_BAND_RATIO * mFc)
    Dim remainder As Double: remainder = 1# - s
    Dim weight As Double: weight = GeomMin(1#, remainder * remainder * remainder * (1# + s * (3# + 6# * s))) ' Ограничивает ошибку округления веса около s = 0.
    Dim pressureRatio As Double: pressureRatio = trace / mFc
    Dim directional As Double
    If pressureRatio < 1# Then
        Dim intensityRatio As Double: intensityRatio = q / mFc
        Dim pressureSquared As Double: pressureSquared = pressureRatio * pressureRatio
        If pressureSquared < (745# - pressureRatio) * intensityRatio Then _
            directional = Exp(-pressureRatio - pressureSquared / intensityRatio)
    End If
    TensileApexConfinement = weight + (1# - weight) * directional
End Function

' Ищет локальный возврат внутри полосы после исчерпания обычных итераций.
' Использует только полностью растянутую ветвь с насыщенной энергией.
' Защита нижней оценки следа исключает ненулевой направленный член
' в полосе и сохраняет однозначность скобки для этой ветви.
Private Function TryTensileApexTransition(ByRef elastic() As Double, ByRef committed As TConcreteHistory, _
        ByVal trialTrace As Double, ByVal trialQ As Double, ByVal highDeviator As Double, _
        ByVal lowDeviator As Double, ByRef effective() As Double, ByRef increment() As Double, _
        ByRef dilation As Double, ByRef multiplier As Double, ByRef factor As Double) As Boolean
    If trialTrace <= 0# Or trialQ <= TENSILE_AXIS_BAND_RATIO * mFc Or mDilationMax = 0# Then Exit Function
    If (1# + MIXED_DAMAGE_WEIGHT) * committed.tensionEnergy < 1# Then Exit Function
    Dim cc As Double: cc = committed.CompressionCohesion
    Dim beta As Double: beta = cc / committed.TensionCohesion * (1# - mAlpha) - (1# + mAlpha)
    If beta < 0# Then Exit Function
    Dim pressureSlope As Double: pressureSlope = mAlpha + beta / 3#
    If pressureSlope <= 0# Then Exit Function
    Dim apexTrace As Double: apexTrace = cc * (1# - mAlpha) / pressureSlope
    Dim traceExcess As Double: traceExcess = trialTrace - apexTrace
    Dim deviatorSlope As Double: deviatorSlope = (trialQ + beta * highDeviator) / pressureSlope
    If deviatorSlope <= 0# Then Exit Function
    Dim bandWidth As Double: bandWidth = TENSILE_AXIS_BAND_RATIO * mFc
    Dim bandFactor As Double: bandFactor = bandWidth / trialQ
    If bandFactor <= 0# Or bandFactor >= 1# Then Exit Function
    Dim minTrace As Double: minTrace = apexTrace - deviatorSlope * bandFactor
    If minTrace / 3# + bandFactor * lowDeviator <= 7.105427357601E-15 * apexTrace Then Exit Function
    If minTrace <= mFc * Sqr(746# * TENSILE_AXIS_BAND_RATIO) Then Exit Function ' Направленный множитель должен округляться к нулю во всей скобке.
    Dim lower As Double
    If traceExcess < 0# Then lower = -traceExcess / deviatorSlope ' След возврата не должен превысить пробный след.
    If lower >= bandFactor Then Exit Function
    Dim trace As Double, volume As Double, requiredFlow As Double, potentialFlow As Double
    ApexTransitionFlow committed, trialQ, apexTrace, traceExcess, deviatorSlope, lower, trace, volume, dilation, requiredFlow, potentialFlow
    If requiredFlow >= potentialFlow Then Exit Function
    Dim upper As Double: upper = bandFactor
    ApexTransitionFlow committed, trialQ, apexTrace, traceExcess, deviatorSlope, upper, trace, volume, dilation, requiredFlow, potentialFlow
    If requiredFlow <= potentialFlow Then Exit Function
    Dim iteration As Long
    For iteration = 1 To 52
        factor = lower + (upper - lower) * 0.5
        If factor <= lower Or factor >= upper Then Exit For
        ApexTransitionFlow committed, trialQ, apexTrace, traceExcess, deviatorSlope, factor, trace, volume, dilation, requiredFlow, potentialFlow
        If requiredFlow > potentialFlow Then upper = factor Else lower = factor
    Next iteration
    ApexTransitionFlow committed, trialQ, apexTrace, traceExcess, deviatorSlope, factor, trace, volume, dilation, requiredFlow, potentialFlow
    If factor <= 0# Or factor >= bandFactor Or volume <= 0# Or dilation <= 0# Then Exit Function
    Dim returnedQ As Double: returnedQ = factor * trialQ
    If returnedQ <= 0# Or returnedQ >= bandWidth Then Exit Function
    If dilation < 1# Then
        If volume > 1E+308 * dilation Then Exit Function
    End If
    multiplier = volume / dilation
    ' Контроль объёмного приращения по решённому гиперболическому потоку.
    If Abs(requiredFlow - potentialFlow) * mDeviatorCompliance / factor > YIELD_TOLERANCE_RATIO * cc / mPressureModulus Then Exit Function
    mReturn.AssembleCorrection elastic, trialTrace, trace, factor, effective, increment
    TryTensileApexTransition = True
End Function

' Вычисляет обе стороны уравнения гиперболического потока в масштабе f=q/qtrial.
' След задаётся растянутой ветвью поверхности, объём — потерей следа.
Private Sub ApexTransitionFlow(ByRef committed As TConcreteHistory, ByVal trialQ As Double, ByVal apexTrace As Double, _
        ByVal traceExcess As Double, ByVal deviatorSlope As Double, ByVal factor As Double, ByRef trace As Double, _
        ByRef volume As Double, ByRef dilation As Double, ByRef requiredFlow As Double, ByRef potentialFlow As Double)
    Dim traceLoss As Double: traceLoss = deviatorSlope * factor
    trace = apexTrace - traceLoss
    volume = (traceExcess + traceLoss) / (3# * mPressureModulus)
    Dim q As Double: q = trialQ * factor
    dilation = CurrentDilation(committed.tensionEnergy, committed.compressionEnergy, 1#, trace, q)
    Dim offset As Double: offset = dilation * mApexPotentialOffset
    Dim dev As Double: dev = 0.816496580927726 * q ' Норма девиатора из второго инварианта.
    requiredFlow = volume * factor / mDeviatorCompliance
    potentialFlow = (1# - factor) * dilation * Sqr(offset * offset + dev * dev)
End Sub

' Проверяет диапазон углов до перевода в радианы.
Private Function InvalidDilationAngles(ByVal friction As Double, ByVal dilation As Double) As Boolean
    InvalidDilationAngles = (friction <= 0# Or friction >= 90# Or dilation < 0# Or dilation >= friction)
End Function

' Передаёт причину неверных материальных характеристик вызывающему слою.
Private Sub InvalidInput(ByVal reason As String)
    Err.Raise vbObjectError + 1783, "CCoupledConcreteResponse", reason
End Sub



' Создаёт независимый ненагруженный массив точек с тем же законом и точными исходными параметрами.
' Материальная история, пробные касательные и диагностические буферы не копируются.
Friend Function CreateFreshResponse(ByVal pointCount As Long) As CCoupledConcreteResponse
    If mPointCount < 1 Then InvalidInput "Подготовьте исходный закон бетона перед созданием контрольных точек."
    Dim prepared As New CCoupledConcreteResponse
    If mASDFlow Is Nothing Then
        With mConfiguration
            prepared.Initialize pointCount, .modulus, .poisson, .fc0, .fc, .ft, .peakCompression, _
                .gt, .gc, .localizationLength, .alpha, .gamma, .frictionAngle, .dilationAngle, .eccentricity
        End With
    Else
        prepared.InitializeASD pointCount, mASDFlow
    End If
    Set CreateFreshResponse = prepared
End Function



' Возвращает редакцию параметров владельца; приём очередного материального шага её не меняет.
Friend Property Get ConfigurationRevision() As Long
    ConfigurationRevision = mConfigurationRevision
End Property

' Сохраняет только принятую историю; незавершённая проба и кэш касательной не публикуются.
Friend Function CaptureAcceptedHistory() As CCoupledConcreteStateSnapshot
    If mPointCount < 1 Or mConfigurationRevision < 1 Then InvalidInput "Подготовьте бетон до сохранения его истории."
    Dim values() As Double: ReDim values(1 To mPointCount, 1 To 33)
    Dim point As Long, component As Long
    For point = 1 To mPointCount
        With mHistory(point, mCommitted)
            For component = 1 To 6
                values(point, component) = .strain(component)
                values(point, 6 + component) = .stress(component)
                values(point, 12 + component) = .effective(component)
                values(point, 18 + component) = .plastic(component)
            Next component
            values(point, 25) = .tension: values(point, 26) = .compression
            values(point, 27) = CDbl(.ElasticTangentExact)
            values(point, 28) = .TensionCohesion: values(point, 29) = .CompressionCohesion
            values(point, 30) = .TensionDamage: values(point, 31) = .CompressionDamage
            values(point, 32) = .tensionEnergy: values(point, 33) = .compressionEnergy
        End With
    Next point
    Dim snapshot As New CCoupledConcreteStateSnapshot: snapshot.Initialize Me, mConfigurationRevision, values
    Set CaptureAcceptedHistory = snapshot
End Function

' Не допускает переноса истории даже между равными по значениям, но разными экземплярами материала.
Friend Function CanRestoreAcceptedHistory(ByVal snapshot As CCoupledConcreteStateSnapshot) As Boolean
    If snapshot Is Nothing Then Exit Function
    CanRestoreAcceptedHistory = snapshot.IsFor(Me, mConfigurationRevision, mPointCount)
End Function

' Восстанавливает точные33 значения и сбрасывает все пробные кэши; параметры материала не изменяет.
Friend Sub RestoreAcceptedHistory(ByVal snapshot As CCoupledConcreteStateSnapshot)
    If Not CanRestoreAcceptedHistory(snapshot) Then InvalidInput "Снимок истории относится к другому владельцу, числу точек или редакции параметров."
    Dim values() As Double: snapshot.CopyValues Me, mConfigurationRevision, mPointCount, values
    LoadAcceptedHistory values
End Sub

' Проверяет, что оба массива станций используют один и тот же неизменяемый закон ASD.
Friend Function SharesASDHistoryLaw(ByVal flow As CCoupledASDFlow, ByVal pointCount As Long, ByVal guideIntegration As Boolean) As Boolean
    If mASDFlow Is Nothing Then Exit Function
    SharesASDHistoryLaw = (flow Is mASDFlow) And pointCount = mPointCount And guideIntegration = mGuideIntegration
End Function

' Разрешает перенос уже проверенного состояния между эквивалентными материалами подготовленных станций.
Friend Function CanLoadASDHistory(ByVal source As CCoupledConcreteResponse, ByVal snapshot As CCoupledConcreteStateSnapshot) As Boolean
    If mASDFlow Is Nothing Or source Is Nothing Then Exit Function
    If Not source.SharesASDHistoryLaw(mASDFlow, mPointCount, mGuideIntegration) Then Exit Function
    CanLoadASDHistory = source.CanRestoreAcceptedHistory(snapshot)
End Function

' Загружает только числовую историю источника. Стратегия касательных остаётся прежней.
Friend Sub LoadASDHistory(ByVal source As CCoupledConcreteResponse, ByVal snapshot As CCoupledConcreteStateSnapshot)
    If Not CanLoadASDHistory(source, snapshot) Then InvalidInput "Снимок несовместим с законом или интегрированием станции ASD."
    Dim values() As Double
    snapshot.CopyValues source, source.ConfigurationRevision, mPointCount, values
    LoadAcceptedHistory values
End Sub

' Загружает проверенный числовой снимок и сбрасывает пробные кэши.
Private Sub LoadAcceptedHistory(ByRef values() As Double)
    ICoupledPointResponse_ClearHistory
    Dim point As Long, component As Long
    For point = 1 To mPointCount
        With mHistory(point, mCommitted)
            For component = 1 To 6
                .strain(component) = values(point, component)
                .stress(component) = values(point, 6 + component)
                .effective(component) = values(point, 12 + component)
                .plastic(component) = values(point, 18 + component)
            Next component
            .tension = values(point, 25): .compression = values(point, 26)
            .ElasticTangentExact = CBool(values(point, 27))
            .TensionCohesion = values(point, 28): .CompressionCohesion = values(point, 29)
            .TensionDamage = values(point, 30): .CompressionDamage = values(point, 31)
            .tensionEnergy = values(point, 32): .compressionEnergy = values(point, 33)
        End With
        mHistory(point, mTrial) = mHistory(point, mCommitted)
    Next point
End Sub

' Включает интегрирование в два подшага для отдельного экземпляра построения прогноза.
Friend Sub EnableGuideIntegration()
    If mASDFlow Is Nothing Then Err.Raise 5, , "Для прогноза требуется ASD."
    If Not mGuideIntegration Then mConfigurationRevision = mConfigurationRevision + 1
    mGuideIntegration = True: mTrialEpoch = mTrialEpoch + 1
End Sub

' Предпочитает аналитическую производную для одиночного шага ASD. При отказе остаётся прежняя разностная касательная.
Friend Sub UseRefinedSpectralTangent(Optional ByVal enabled As Boolean = True)
    If mPreferSpectralTangent = enabled Then Exit Sub
    mPreferSpectralTangent = enabled
    If Not mASDFlow Is Nothing Then ReDim mReadEpoch(1 To 2 * mPointCount)
End Sub

' Возвращает текущий выбор касательной для сохранения режима при временной пробе.
Friend Property Get UsesRefinedSpectralTangent() As Boolean
    UsesRefinedSpectralTangent = mPreferSpectralTangent
End Property

' Возвращает базовый отклик только при точном совпадении деформаций и эпохи.
Private Function CopyASDBase(ByVal point As Long, ByRef strain() As Double, ByRef history As TConcreteHistory, _
        ByRef stress() As Double, ByRef virginElastic As Boolean, ByRef substeps As Long) As Boolean
    If mASDFlow Is Nothing Then Exit Function
    If mBaseEpoch(point) <> mTrialEpoch Then Exit Function
    Dim component As Long
    For component = 1 To N_COMPONENTS
        If strain(component) <> mBaseHistory(point).strain(component) Then Exit Function
    Next component
    history = mBaseHistory(point): substeps = mBaseSubsteps(point)
    virginElastic = history.ElasticTangentExact
    For component = 1 To N_COMPONENTS: stress(component) = history.stress(component): Next component
    CopyASDBase = True
End Function

' У центрированных разностей своё место на каждую точку. Повтор требует тот же
' режим столбцов, обе стороны разности при той же деформации и ту же принятую историю.
Private Function CopyReadTangent(ByVal point As Long, ByRef strain() As Double, _
        ByVal mode As ECoupledTangentMode, ByRef tangent() As Double) As Boolean
    Dim slot As Long: slot = point
    If mode = ctmCenteredProbe Then slot = slot + mPointCount
    If mReadEpoch(slot) <> mTrialEpoch Or mReadMode(slot) <> mode Then Exit Function
    Dim i As Long, j As Long
    For i = 1 To N_COMPONENTS
        If strain(i) <> mReadStrain(i, slot) Then Exit Function
    Next i
    For j = 1 To N_COMPONENTS
        If mode <> ctmAxialGradient Or j = 3 Or j >= 5 Then
            For i = 1 To N_COMPONENTS: tangent(i, j) = mReadTangent(i, j, slot): Next i
        End If
    Next j
    CopyReadTangent = True
End Function

Private Sub SaveReadTangent(ByVal point As Long, ByRef strain() As Double, _
        ByVal mode As ECoupledTangentMode, ByRef tangent() As Double)
    Dim slot As Long: slot = point
    If mode = ctmCenteredProbe Then slot = slot + mPointCount
    Dim i As Long, j As Long
    For i = 1 To N_COMPONENTS: mReadStrain(i, slot) = strain(i): Next i
    For j = 1 To N_COMPONENTS
        If mode <> ctmAxialGradient Or j = 3 Or j >= 5 Then
            For i = 1 To N_COMPONENTS: mReadTangent(i, j, slot) = tangent(i, j): Next i
        End If
    Next j
    mReadMode(slot) = mode: mReadEpoch(slot) = mTrialEpoch
End Sub

' Передаёт в интервальную проверку только принятый буфер этой материальной станции.
Friend Function TryCompressionIntervalPrice(ByVal point As Long, ByRef center() As Double, ByVal limit As Double, _
        ByRef covariance() As Double, ByRef weight() As Double, ByRef affine() As Double, ByVal reference As Double, _
        ByVal phaseWeight As Double, ByRef lower As Double, ByRef stressEnvelope As Double) As Boolean
    If mASDFlow Is Nothing Then Exit Function
    If Not mASDFlow.UsesNativeSingleUpdate Then Exit Function
    Dim prior(1 To 6) As Double, effective(1 To 6) As Double, i As Long
    For i = 1 To 6
        prior(i) = mHistory(point, mCommitted).strain(i): effective(i) = mHistory(point, mCommitted).effective(i)
    Next i
    TryCompressionIntervalPrice = mASDFlow.TryCompressionIntervalPrice(center, prior, effective, _
        mHistory(point, mCommitted).tension, mHistory(point, mCommitted).compression, limit, covariance, _
        weight, affine, reference, phaseWeight, lower, stressEnvelope)
End Function
