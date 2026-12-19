VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDFlow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Спектральное пластическое повреждение бетона по подготовленным ветвям ASD
' ==========================================================================
' Математический закон Petracca и соавт. (2023), невязкая изотропная постановка
' ASDConcrete3D с cdf=0 и без фиксированных плоскостей трещин. Интеграция
' задаётся при подготовке: одно обновление внешней библиотеки либо повторное
' замыкание истории при фиксированной деформации. Режим отражён в LawIdentifier.
' Таблицы неизменяемы, состояния принадлежат вызывающему материалу.

Private Const alpha As Double = 4# / 33#
Private Const gamma As Double = 3#
Private Const CLOSURE_TOLERANCE As Double = 0.00001 ' МПа для номинального и эффективного напряжения и E*координат.
Private Const CLOSURE_ITERATIONS As Long = 1024 ' Повреждённая разгрузка допускает медленное замыкание; допуск напряжений неизменен.
Private mTension As CCoupledConcreteBackbone, mCompression As CCoupledConcreteBackbone
Private mModulus As Double, mPoisson As Double, mShear As Double, mLame As Double
Private mStrengthRatio As Double, mBeta As Double, mReady As Boolean
Private mTangent As CCoupledASDTangent
Private mNativeSingleUpdate As Boolean ' Однократное обновление ASDConcrete3D либо замыкание истории при фиксированной деформации.

' Подключает две подготовленные ветви и согласованные упругие параметры один раз.
Friend Sub Initialize(ByVal tension As CCoupledConcreteBackbone, ByVal compression As CCoupledConcreteBackbone, _
        ByVal modulus As Double, ByVal poisson As Double, Optional ByVal nativeSingleUpdate As Boolean = False)
    If mReady Then Err.Raise 5, "CCoupledASDFlow", "Подготовленный спектральный закон неизменяем. Создайте новый материал."
    If tension Is Nothing Or compression Is Nothing Then Err.Raise 5, "CCoupledASDFlow", "Подготовьте обе ветви спектрального бетона."
    If Not tension.IsReady Or Not compression.IsReady Or Not (modulus > 0#) Or poisson <= -1# Or poisson >= 0.5 Then _
        Err.Raise 5, "CCoupledASDFlow", "Проверьте готовность ветвей, модуль и коэффициент Пуассона спектрального бетона."
    If compression.PeakStress <= tension.PeakStress Then Err.Raise 5, "CCoupledASDFlow", "Прочность бетона на сжатие должна превышать прочность на растяжение."
    Set mTension = tension: Set mCompression = compression
    mModulus = modulus: mPoisson = poisson
    mNativeSingleUpdate = nativeSingleUpdate
    mShear = modulus / (2# * (1# + poisson)): mLame = 2# * mShear * poisson / (1# - 2# * poisson)
    mStrengthRatio = GeomMax(5#, compression.PeakStress / tension.PeakStress)
    mBeta = (1# - alpha) * mStrengthRatio - (1# + alpha)
    Set mTangent = New CCoupledASDTangent
    mTangent.Initialize tension, compression, modulus, poisson, alpha, gamma, mStrengthRatio, CLOSURE_TOLERANCE, CLOSURE_ITERATIONS
    mReady = True
End Sub

' Возвращает модуль подготовленного закона, МПа.
Friend Property Get modulus() As Double
    modulus = mModulus
End Property

' Возвращает коэффициент Пуассона тех же подготовленных упругих операторов.
Friend Property Get poisson() As Double
    poisson = mPoisson
End Property

' Возвращает явное обозначение фактически применённого алгоритма интеграции.
Friend Property Get LawIdentifier() As String
    If mNativeSingleUpdate Then LawIdentifier = "ASD-NativeStep-Cdf0" Else LawIdentifier = "ASD-Closed-Cdf0"
End Property

' Сообщает, достаточен ли однократный шаг для получения напряжений пробы.
Friend Property Get UsesNativeSingleUpdate() As Boolean
    UsesNativeSingleUpdate = mNativeSingleUpdate
End Property

' Возвращает номинальную прочность выбранной ветви, МПа.
Friend Function PeakStress(ByVal compression As Boolean) As Double
    If compression Then PeakStress = mCompression.PeakStress Else PeakStress = mTension.PeakStress
End Function

' Возвращает алгоритмическую касательную фактически выбранного обновления без изменения напряжений или истории.
' False сохраняет возможность разностного вычисления при кратных корнях и негладкой границе.
Friend Function TryTangent(ByRef strain() As Double, ByRef oldStrain() As Double, ByRef oldEffective() As Double, _
        ByVal oldT As Double, ByVal oldC As Double, ByRef stress() As Double, ByRef effective() As Double, _
        ByVal newT As Double, ByVal newC As Double, ByRef tangent() As Double) As Boolean
    If mTangent Is Nothing Then Exit Function
    TryTangent = mTangent.TryBuild(strain, oldStrain, oldEffective, oldT, oldC, stress, effective, newT, newC, tangent, nativeSingleUpdate:=mNativeSingleUpdate)
End Function

' Читает знаковую границу главного напряжения упругого прогноза; материал и история остаются неизменными.
Friend Function TryReadPrincipalBoundary(ByRef strain() As Double, ByRef oldStrain() As Double, _
        ByRef oldEffective() As Double, ByVal principalIndex As Long, ByRef value As Double, _
        ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True) As Boolean
    If mTangent Is Nothing Then Exit Function
    TryReadPrincipalBoundary = mTangent.TryReadPrincipalBoundary(strain, oldStrain, oldEffective, principalIndex, value, gradient, needGradient)
End Function

' Передаёт эффективное напряжение до пластического обновления для поиска спектральных переходов.
Friend Function TryReadEffectiveTrialStress(ByRef strain() As Double, ByRef oldStrain() As Double, _
        ByRef oldEffective() As Double, ByRef trial() As Double) As Boolean
    If mTangent Is Nothing Then Exit Function
    mTangent.EffectiveTrialStress strain, oldStrain, oldEffective, trial
    TryReadEffectiveTrialStress = True
End Function

' Показывает доступность текущей меры сжатия для однократного ASD-обновления.
Friend Property Get SupportsCompressionDrive() As Boolean
    SupportsCompressionDrive = mReady And mNativeSingleUpdate
End Property

' Читает текущую меру сжатия до необратимого максимума; история и диаграммы не меняются.
' При кратных главных значениях градиент читается разностями без повторного обновления материала.
Friend Function TryReadCompressionDrive(ByRef strain() As Double, ByRef oldStrain() As Double, _
        ByRef oldEffective() As Double, ByVal oldC As Double, ByRef value As Double, _
        ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True, Optional ByVal tensionActivation As Boolean = False) As Boolean
    If mTangent Is Nothing Or Not mNativeSingleUpdate Then Exit Function
    If mTangent.TryReadCoordinateDrive(strain, oldStrain, oldEffective, oldC, value, gradient, needGradient, Not tensionActivation, tensionActivation) Then
        TryReadCompressionDrive = True: Exit Function
    End If
    If Not needGradient Then Exit Function
    Dim perturbed(1 To 6) As Double, component As Long, i As Long, plus As Double, minus As Double, step As Double
    For i = 1 To 6: perturbed(i) = strain(i): Next i
    For component = 1 To 6
        step = 0.000001 * GeomMax(0.001, Abs(strain(component)))
        perturbed(component) = strain(component) + step
        If Not mTangent.TryReadCoordinateDrive(perturbed, oldStrain, oldEffective, oldC, plus, gradient, False, Not tensionActivation, tensionActivation) Then Exit Function
        perturbed(component) = strain(component) - step
        If Not mTangent.TryReadCoordinateDrive(perturbed, oldStrain, oldEffective, oldC, minus, gradient, False, Not tensionActivation, tensionActivation) Then Exit Function
        gradient(component) = (plus - minus) / (2# * step)
        perturbed(component) = strain(component)
    Next component
    TryReadCompressionDrive = True
End Function


' Читает движущую координату и, при запросе, интервал её текущей ветви.
' До обновления истории допустима область ниже принятого максимума.
Friend Function TryReadBackboneCoordinate(ByRef strain() As Double, ByRef oldStrain() As Double, _
        ByRef oldEffective() As Double, ByVal prior As Double, ByVal compression As Boolean, ByRef value As Double, _
        ByRef gradient() As Double, ByRef lower As Double, ByRef upper As Double, ByRef limits As Long, _
        ByVal needGradient As Boolean, ByVal readLimits As Boolean) As Boolean
    If Not TryReadCompressionDrive(strain, oldStrain, oldEffective, prior, value, gradient, needGradient, Not compression) Then Exit Function
    If Not compression Then value = prior + value
    If readLimits Then
        If value <= prior Then
            lower = 0#: upper = prior: limits = 2
        Else
            Dim backbone As CCoupledConcreteBackbone
            If compression Then Set backbone = mCompression Else Set backbone = mTension
            limits = backbone.ReadSegmentLimits(value, lower, upper)
            lower = GeomMax(prior, lower)
            limits = limits Or 1
        End If
    End If
    TryReadBackboneCoordinate = True
End Function


' Необратимая координата растяжения стандартного однократного обновления от принятого состояния.
Friend Function TryReadTensionMeasure(ByRef strain() As Double, ByRef oldStrain() As Double, ByRef oldEffective() As Double, _
        ByVal oldT As Double, ByRef value As Double, ByRef gradient() As Double, ByVal needGradient As Boolean) As Boolean
    If mTangent Is Nothing Or Not mNativeSingleUpdate Then Exit Function
    TryReadTensionMeasure = mTangent.TryReadCoordinateDrive(strain, oldStrain, oldEffective, oldT, value, gradient, needGradient, False)
End Function

' Выполняет выбранное при подготовке обновление от принятого состояния без его изменения.
' Читающая проба однократного ASD возвращает только номинальный тензор.
' Отказ означает численную неудачу материала, а не физическое разрушение.
Friend Function TryStep(ByRef strain() As Double, ByRef oldStrain() As Double, ByRef oldEffective() As Double, _
        ByVal oldT As Double, ByVal oldC As Double, ByRef newT As Double, ByRef newC As Double, _
        ByRef effective() As Double, ByRef nominal() As Double, ByRef plastic() As Double, _
        ByRef damageT As Double, ByRef damageC As Double, _
        Optional ByVal oldNominalT As Double = -1#, Optional ByVal oldEffectiveT As Double = 0#, _
        Optional ByVal oldNominalC As Double = -1#, Optional ByVal oldEffectiveC As Double = 0#, _
        Optional ByRef nextNominalT As Double = 0#, Optional ByRef nextEffectiveT As Double = 0#, _
        Optional ByRef nextNominalC As Double = 0#, Optional ByRef nextEffectiveC As Double = 0#, _
        Optional ByVal probeOnly As Boolean = False) As Boolean
    On Error GoTo ArithmeticFailed
    SingleStep strain, oldStrain, oldEffective, oldT, oldC, newT, newC, effective, nominal, plastic, damageT, damageC, _
        oldNominalT, oldEffectiveT, oldNominalC, oldEffectiveC, nextNominalT, nextEffectiveT, nextNominalC, nextEffectiveC, _
        probeOnly And mNativeSingleUpdate
    If mNativeSingleUpdate Then TryStep = True: Exit Function
    nextNominalT = -1#: nextNominalC = -1# ' Замыкание меняет координаты, возвращённые первым спектральным шагом.
    TryStep = TryCloseFixedStrain(strain, newT, newC, effective, nominal, plastic, damageT, damageC)
    Exit Function
ArithmeticFailed:
    If Err.number <> 6 And Err.number <> 11 Then Err.Raise Err.number, Err.source, Err.description
End Function

' Обновляет один спектральный прогноз; все координаты и напряжения относятся к одной пробе.
Private Sub SingleStep(ByRef strain() As Double, ByRef oldStrain() As Double, ByRef oldEffective() As Double, _
        ByVal oldT As Double, ByVal oldC As Double, ByRef newT As Double, ByRef newC As Double, _
        ByRef effective() As Double, ByRef nominal() As Double, ByRef plastic() As Double, _
        ByRef damageT As Double, ByRef damageC As Double, _
        ByVal oldNominalT As Double, ByVal oldEffectiveT As Double, _
        ByVal oldNominalC As Double, ByVal oldEffectiveC As Double, _
        ByRef nextNominalT As Double, ByRef nextEffectiveT As Double, _
        ByRef nextNominalC As Double, ByRef nextEffectiveC As Double, ByVal probeOnly As Boolean)
    Dim trial(1 To 6) As Double, increment(1 To 6) As Double, volume As Double, i As Long
    For i = 1 To 6: increment(i) = strain(i) - oldStrain(i): Next i
    volume = mLame * (increment(1) + increment(2) + increment(3))
    For i = 1 To 3: trial(i) = oldEffective(i) + 2# * mShear * increment(i) + volume: Next i
    For i = 4 To 6: trial(i) = oldEffective(i) + mShear * increment(i): Next i
    Dim trace As Double, q As Double, high As Double, middle As Double, low As Double
    CoupledStressInvariants trial, trace, q, high, middle, low
    Dim excursionT As Double, excursionC As Double
    If high >= mTension.StressFloor Then _
        excursionT = (alpha * trace + q + mBeta * high) / ((1# - alpha) * mModulus * mStrengthRatio)
    If low < 0# Then
        Dim a As Double, b As Double, negativeTrace As Double, negativeQ As Double
        a = GeomMin(0#, high): b = GeomMin(0#, middle): negativeTrace = a + b + low
        negativeQ = Sqr(0.5 * ((a - b) ^ 2 + (b - low) ^ 2 + (low - a) ^ 2))
        excursionC = (alpha * negativeTrace + negativeQ + gamma * a) / ((1# - alpha) * mModulus)
    End If
    Dim scaleT As Double, scaleC As Double, nominalT As Double, nominalC As Double
    StateBranchStep mTension, oldT, excursionT, oldNominalT, oldEffectiveT, newT, nominalT, scaleT, damageT, _
        nextNominalT, nextEffectiveT, probeOnly
    StateBranchStep mCompression, oldC, excursionC, oldNominalC, oldEffectiveC, newC, nominalC, scaleC, damageC, _
        nextNominalC, nextEffectiveC, probeOnly
    ScaleSignPair trial, high, middle, low, scaleT, scaleC, effective, nominalT, nominalC, nominal, probeOnly
    If probeOnly Then Exit Sub
    volume = mPoisson * (effective(1) + effective(2) + effective(3))
    For i = 1 To 3: plastic(i) = strain(i) - ((1# + mPoisson) * effective(i) - volume) / mModulus: Next i
    For i = 4 To 6: plastic(i) = strain(i) - effective(i) / mShear: Next i
End Sub

' Продвигает необратимую координату и вычисляет номинальное и эффективное масштабирование знаковой части.
Private Sub BranchStep(ByVal branch As CCoupledConcreteBackbone, ByVal previous As Double, ByVal excursion As Double, _
        ByRef current As Double, ByRef nominalScale As Double, ByRef effectiveScale As Double, ByRef damage As Double, _
        Optional ByVal priorEffective As Double = -1#, Optional ByRef currentEffective As Double = 0#)
    Dim nominal As Double, effective As Double, priorPlastic As Double, denominator As Double
    If priorEffective < 0# Then
        branch.Stresses previous, nominal, effective
    Else
        effective = priorEffective ' Кэш допустим только для точной координаты предыдущего обновления этой же ветви.
    End If
    priorPlastic = previous - effective / mModulus
    current = GeomMax(previous, excursion + priorPlastic)
    If current <> previous Or priorEffective >= 0# Then
        branch.Stresses current, nominal, effective
    End If
    currentEffective = effective
    denominator = mModulus * (current - priorPlastic)
    nominalScale = nominal / denominator: effectiveScale = effective / denominator
    damage = 1# - nominal / effective
End Sub

' Собирает знаковые части без собственных векторов; проектор отдельного знака допускает кратность двух остальных значений.
Private Sub ScaleSigns(ByRef source() As Double, ByVal high As Double, ByVal middle As Double, ByVal low As Double, _
        ByVal positiveScale As Double, ByVal negativeScale As Double, ByRef result() As Double)
    Dim common As Double, i As Long
    If low >= 0# Or high <= 0# Or positiveScale = negativeScale Then
        If high <= 0# Then common = negativeScale Else common = positiveScale
        For i = 1 To 6: result(i) = common * source(i): Next i
        Exit Sub
    End If
    Dim isolated As Double, paired As Double, factor As Double
    If middle >= 0# Then
        isolated = low: paired = high: common = positiveScale: factor = negativeScale - positiveScale
    Else
        isolated = high: paired = low: common = negativeScale: factor = positiveScale - negativeScale
    End If
    factor = factor * (isolated / (isolated - middle)) / (isolated - paired)
    Dim x As Double, y As Double, z As Double, h As Double, g As Double, f As Double, sum As Double
    x = source(1): y = source(2): z = source(3): h = source(4): g = source(5): f = source(6): sum = middle + paired
    result(1) = common * x + factor * ((x - middle) * (x - paired) + h * h + g * g)
    result(2) = common * y + factor * ((y - middle) * (y - paired) + h * h + f * f)
    result(3) = common * z + factor * ((z - middle) * (z - paired) + g * g + f * f)
    result(4) = common * h + factor * (h * (x + y - sum) + g * f)
    result(5) = common * g + factor * (g * (x + z - sum) + h * f)
    result(6) = common * f + factor * (f * (y + z - sum) + h * g)
End Sub

' Копирует фактически заданную номинальную диаграмму без преобразования её к другой модели.
Friend Sub CopyCurve(ByVal compression As Boolean, ByRef strain() As Double, ByRef stress() As Double)
    If compression Then mCompression.CopyCurve -1#, strain, stress Else mTension.CopyCurve 1#, strain, stress
End Sub



' Замыкает нулевое приращение в неизменных главных направлениях уже выполненного первого обновления.
' Положительные масштабы ветвей сохраняют направления и порядок главных значений; история обновляется последовательно с исходным допуском.
Private Function TryCloseFixedStrain(ByRef strain() As Double, ByRef newT As Double, ByRef newC As Double, _
        ByRef effective() As Double, ByRef nominal() As Double, ByRef plastic() As Double, _
        ByRef damageT As Double, ByRef damageC As Double) As Boolean
    On Error GoTo Failed
    Dim trace As Double, q As Double, baseHigh As Double, baseMiddle As Double, baseLow As Double
    CoupledStressInvariants effective, trace, q, baseHigh, baseMiddle, baseLow
    Dim positive(1 To 6) As Double, negative(1 To 6) As Double, i As Long
    ScaleSigns effective, baseHigh, baseMiddle, baseLow, 1#, 0#, positive
    For i = 1 To 6: negative(i) = effective(i) - positive(i): Next i
    Dim factorT As Double, factorC As Double: factorT = 1#: factorC = 1#
    Dim high As Double, middle As Double, low As Double, a As Double, b As Double
    Dim excursionT As Double, excursionC As Double, priorT As Double, priorC As Double
    Dim scaleT As Double, scaleC As Double, nominalT As Double, nominalC As Double
    Dim effectiveT As Double, effectiveC As Double, actual As Double, maximum As Double, iteration As Long
    Dim cachedEffectiveT As Double, cachedEffectiveC As Double
    Dim previousNominalT As Double, previousNominalC As Double ' Коэффициенты предыдущего тензора в неизменных знаковых проекторах.
    Dim priorNominalValue As Double, priorEffectiveValue As Double
    mTension.Stresses newT, nominalT, cachedEffectiveT
    mCompression.Stresses newC, nominalC, cachedEffectiveC
    For iteration = 1 To CLOSURE_ITERATIONS
        If baseHigh > 0# Then high = baseHigh * factorT Else high = baseHigh * factorC
        If baseMiddle > 0# Then middle = baseMiddle * factorT Else middle = baseMiddle * factorC
        If baseLow > 0# Then low = baseLow * factorT Else low = baseLow * factorC
        trace = high + middle + low
        q = Sqr(0.5 * ((high - middle) ^ 2 + (middle - low) ^ 2 + (low - high) ^ 2))
        excursionT = 0#: excursionC = 0#
        If high >= mTension.StressFloor Then _
            excursionT = (alpha * trace + q + mBeta * high) / ((1# - alpha) * mModulus * mStrengthRatio)
        If low < 0# Then
            a = GeomMin(0#, high): b = GeomMin(0#, middle)
            excursionC = (alpha * (a + b + low) + Sqr(0.5 * ((a - b) ^ 2 + (b - low) ^ 2 + (low - a) ^ 2)) + gamma * a) / ((1# - alpha) * mModulus)
        End If
        priorT = newT: priorC = newC
        BranchStep mTension, priorT, excursionT, newT, nominalT, scaleT, damageT, cachedEffectiveT, cachedEffectiveT
        BranchStep mCompression, priorC, excursionC, newC, nominalC, scaleC, damageC, cachedEffectiveC, cachedEffectiveC
        maximum = mModulus * GeomMax(Abs(newT - priorT), Abs(newC - priorC))
        nominalT = factorT * nominalT: nominalC = factorC * nominalC
        effectiveT = factorT * scaleT: effectiveC = factorC * scaleC
        ' Пока координаты превышают допуск, тензорная проверка не может завершить итерацию.
        ' Предыдущий тензор восстанавливается из тех же коэффициентов и теми же операциями Double.
        If maximum <= CLOSURE_TOLERANCE Then
            For i = 1 To 6
                If iteration = 1 Then
                    priorNominalValue = nominal(i): priorEffectiveValue = effective(i)
                Else
                    priorNominalValue = positive(i) * previousNominalT + negative(i) * previousNominalC
                    priorEffectiveValue = positive(i) * factorT + negative(i) * factorC
                End If
                actual = positive(i) * nominalT + negative(i) * nominalC
                maximum = GeomMax(maximum, Abs(actual - priorNominalValue)): nominal(i) = actual
                actual = positive(i) * effectiveT + negative(i) * effectiveC
                maximum = GeomMax(maximum, Abs(actual - priorEffectiveValue)): effective(i) = actual
            Next i
        End If
        previousNominalT = nominalT: previousNominalC = nominalC
        factorT = effectiveT: factorC = effectiveC
        If maximum <= CLOSURE_TOLERANCE Then
            Dim volume As Double: volume = mPoisson * (effective(1) + effective(2) + effective(3))
            For i = 1 To 3: plastic(i) = strain(i) - ((1# + mPoisson) * effective(i) - volume) / mModulus: Next i
            For i = 4 To 6: plastic(i) = strain(i) - effective(i) / mShear: Next i
            TryCloseFixedStrain = True: Exit Function
        End If
    Next iteration
    For i = 1 To 6 ' При исчерпании бюджета возвращаются те же последние напряжения, что и при полной сборке каждой итерации.
        nominal(i) = positive(i) * previousNominalT + negative(i) * previousNominalC
        effective(i) = positive(i) * factorT + negative(i) * factorC
    Next i
    Exit Function
Failed:
    Err.Raise Err.number, "CCoupledASDFlow.TryCloseFixedStrain", Err.description & "; iteration=" & CStr(iteration)
End Function

' Возвращает эффективные и номинальные напряжения через общий спектральный проектор.
Private Sub ScaleSignPair(ByRef source() As Double, ByVal high As Double, ByVal middle As Double, ByVal low As Double, _
        ByVal positiveScale As Double, ByVal negativeScale As Double, ByRef effective() As Double, _
        ByVal positiveNominal As Double, ByVal negativeNominal As Double, ByRef nominal() As Double, _
        Optional ByVal nominalOnly As Boolean = False)
    If low >= 0# Or high <= 0# Or positiveScale = negativeScale Or positiveNominal = negativeNominal Then
        If Not nominalOnly Then ScaleSigns source, high, middle, low, positiveScale, negativeScale, effective
        ScaleSigns source, high, middle, low, positiveNominal, negativeNominal, nominal
        Exit Sub
    End If
    Dim isolated As Double, paired As Double, scaleCommon As Double, scaleFactor As Double
    Dim nominalCommon As Double, nominalFactor As Double, fraction As Double
    If middle >= 0# Then
        isolated = low: paired = high
        If Not nominalOnly Then scaleCommon = positiveScale: scaleFactor = negativeScale - positiveScale
        nominalCommon = positiveNominal: nominalFactor = negativeNominal - positiveNominal
    Else
        isolated = high: paired = low
        If Not nominalOnly Then scaleCommon = negativeScale: scaleFactor = positiveScale - negativeScale
        nominalCommon = negativeNominal: nominalFactor = positiveNominal - negativeNominal
    End If
    fraction = isolated / (isolated - middle)
    If Not nominalOnly Then scaleFactor = scaleFactor * fraction / (isolated - paired)
    nominalFactor = nominalFactor * fraction / (isolated - paired)
    Dim x As Double, y As Double, z As Double, h As Double, g As Double, f As Double, sum As Double
    x = source(1): y = source(2): z = source(3): h = source(4): g = source(5): f = source(6): sum = middle + paired
    Dim projection(1 To 6) As Double
    projection(1) = ((x - middle) * (x - paired) + h * h + g * g)
    projection(2) = ((y - middle) * (y - paired) + h * h + f * f)
    projection(3) = ((z - middle) * (z - paired) + g * g + f * f)
    projection(4) = (h * (x + y - sum) + g * f)
    projection(5) = (g * (x + z - sum) + h * f)
    projection(6) = (f * (y + z - sum) + h * g)
    Dim i As Long
    If nominalOnly Then ' Пробный номинальный отклик использует тот же проектор.
        For i = 1 To 6: nominal(i) = nominalCommon * source(i) + nominalFactor * projection(i): Next i
        Exit Sub
    End If
    For i = 1 To 6
        effective(i) = scaleCommon * source(i) + scaleFactor * projection(i)
        nominal(i) = nominalCommon * source(i) + nominalFactor * projection(i)
    Next i
End Sub

' Использует ординаты этой диаграммы при точно той координате, которая хранится в истории.
Private Sub StateBranchStep(ByVal branch As CCoupledConcreteBackbone, ByVal previous As Double, ByVal excursion As Double, _
        ByVal oldNominal As Double, ByVal oldEffective As Double, ByRef current As Double, _
        ByRef nominalScale As Double, ByRef effectiveScale As Double, ByRef damage As Double, _
        ByRef nominal As Double, ByRef effective As Double, ByVal probeOnly As Boolean)
    If oldNominal < 0# Then
        branch.Stresses previous, oldNominal, oldEffective
    End If
    Dim priorPlastic As Double: priorPlastic = previous - oldEffective / mModulus
    current = GeomMax(previous, excursion + priorPlastic)
    If current = previous Then
        nominal = oldNominal: effective = oldEffective
    Else
        branch.Stresses current, nominal, effective
    End If
    Dim denominator As Double: denominator = mModulus * (current - priorPlastic)
    nominalScale = nominal / denominator: effectiveScale = effective / denominator
    If Not probeOnly Then damage = 1# - nominal / effective
End Sub
