VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDTangent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Алгоритмическая производная выбранного спектрального обновления ASD
' ==========================================================================
' Дифференцирует первое однократное обновление либо все обновления замыкания двух необратимых координат.
' Спектральные проекторы вычисляются один раз из упругого прогноза; вращение
' главных направлений входит через разделённые разности. Напряжения и история
' вызывающего материала не изменяются. При близких корнях, знаковой границе
' или несогласовании с фактическим шагом возвращает False для разностного пути.

Private Type TBranchGradient
    coordinate As Double
    gradient(1 To 3) As Double
    NominalFactor As Double
    EffectiveFactor As Double
    NominalGradient(1 To 3) As Double
    EffectiveGradient(1 To 3) As Double
End Type

Private Const PRINCIPAL_GAP_RATIO As Double = 0.00001 ' Ограничивает обусловленность полиномиальных проекторов.
Private Const SIGN_GAP_RATIO As Double = 0.0000000001 ' На знаковой границе производная выбирается разностным алгоритмом.
Private Const PROJECTOR_TOLERANCE As Double = 0.0000001
Private mTension As CCoupledConcreteBackbone, mCompression As CCoupledConcreteBackbone
Private mModulus As Double, mG As Double, mLame As Double, mAlpha As Double, mGamma As Double, mRatio As Double, mBeta As Double
Private mClosureTolerance As Double, mClosureIterations As Long, mReady As Boolean
Private mElastic(1 To 3, 1 To 3, 1 To 6) As Double
Private mKernel As CCoupledFlatAssemblyKernel

' Подключает те же неизменяемые ветви и численные параметры замыкания, что использует основной закон.
Friend Sub Initialize(ByVal tension As CCoupledConcreteBackbone, ByVal compression As CCoupledConcreteBackbone, _
        ByVal modulus As Double, ByVal poisson As Double, ByVal alpha As Double, ByVal gamma As Double, _
        ByVal strengthRatio As Double, ByVal closureTolerance As Double, ByVal closureIterations As Long, _
        Optional ByVal kernel As CCoupledFlatAssemblyKernel = Nothing)
    If mReady Then Err.Raise 5, "CCoupledASDTangent", "Подготовленная касательная неизменяема. Создайте новый объект."
    If tension Is Nothing Or compression Is Nothing Or modulus <= 0# Or closureTolerance <= 0# Or closureIterations < 1 Then _
        Err.Raise 5, "CCoupledASDTangent", "Передайте готовые ветви, положительный модуль и параметры замыкания."
    Set mTension = tension: Set mCompression = compression
    mModulus = modulus: mG = modulus / (2# * (1# + poisson)): mLame = 2# * mG * poisson / (1# - 2# * poisson)
    mAlpha = alpha: mGamma = gamma: mRatio = strengthRatio: mBeta = (1# - alpha) * strengthRatio - (1# + alpha)
    mClosureTolerance = closureTolerance: mClosureIterations = closureIterations
    Dim i As Long, j As Long
    For j = 1 To 3
        For i = 1 To 3: mElastic(i, i, j) = mLame: Next i
        mElastic(j, j, j) = mLame + 2# * mG
    Next j
    mElastic(1, 2, 4) = mG: mElastic(2, 1, 4) = mG
    mElastic(1, 3, 5) = mG: mElastic(3, 1, 5) = mG
    mElastic(2, 3, 6) = mG: mElastic(3, 2, 6) = mG
    If Not kernel Is Nothing Then
        If kernel.SpectralTangentAvailable Then Set mKernel = kernel
    End If
    mReady = True
End Sub

' Читает выбранное главное напряжение упругого прогноза и его градиент по инженерным деформациям.
' Положительные множители ASD сохраняют его знак при замыкании; ноль является численной границей, не разрушением.
Friend Function TryReadPrincipalBoundary(ByRef strain() As Double, ByRef oldStrain() As Double, _
        ByRef oldEffective() As Double, ByVal principalIndex As Long, ByRef value As Double, _
        ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True) As Boolean
    If Not mReady Or principalIndex < 1 Or principalIndex > 3 Then Exit Function
    Dim trial(1 To 6) As Double, i As Long, j As Long, k As Long
    EffectiveTrialStress strain, oldStrain, oldEffective, trial
    Dim trace As Double, q As Double, values(1 To 3) As Double, magnitude As Double
    CoupledStressInvariants trial, trace, q, values(1), values(2), values(3)
    value = values(principalIndex)
    If Not needGradient Then TryReadPrincipalBoundary = True: Exit Function
    magnitude = GeomMax(1#, GeomMax(Abs(values(1)), Abs(values(3))))
    j = principalIndex Mod 3 + 1: k = j Mod 3 + 1
    If Abs(value - values(j)) <= PRINCIPAL_GAP_RATIO * magnitude Or _
            Abs(value - values(k)) <= PRINCIPAL_GAP_RATIO * magnitude Then Exit Function
    Dim tensor(1 To 3, 1 To 3) As Double, projector(1 To 3, 1 To 3) As Double
    Dim a As Long, b As Long, c As Long, column As Long, denominator As Double, entry As Double
    For i = 1 To 3: tensor(i, i) = trial(i): Next i
    tensor(1, 2) = trial(4): tensor(2, 1) = trial(4)
    tensor(1, 3) = trial(5): tensor(3, 1) = trial(5)
    tensor(2, 3) = trial(6): tensor(3, 2) = trial(6)
    denominator = (value - values(j)) * (value - values(k))
    For a = 1 To 3
        For b = 1 To 3
            entry = -(values(j) + values(k)) * tensor(a, b)
            For c = 1 To 3: entry = entry + tensor(a, c) * tensor(c, b): Next c
            If a = b Then entry = entry + values(j) * values(k)
            projector(a, b) = entry / denominator
        Next b
    Next a
    For column = 1 To 6
        gradient(column) = 0#
        For a = 1 To 3
            For b = 1 To 3: gradient(column) = gradient(column) + projector(a, b) * mElastic(a, b, column): Next b
        Next a
    Next column
    TryReadPrincipalBoundary = True
End Function

' Вычисляет эффективный упругий прогноз от одной принятой истории в инженерных компонентах.
Friend Sub EffectiveTrialStress(ByRef strain() As Double, ByRef oldStrain() As Double, _
        ByRef oldEffective() As Double, ByRef trial() As Double)
    Dim volume As Double, i As Long
    volume = mLame * ((strain(1) - oldStrain(1)) + (strain(2) - oldStrain(2)) + (strain(3) - oldStrain(3)))
    For i = 1 To 3: trial(i) = oldEffective(i) + 2# * mG * (strain(i) - oldStrain(i)) + volume: Next i
    For i = 4 To 6: trial(i) = oldEffective(i) + mG * (strain(i) - oldStrain(i)): Next i
End Sub

' Читает текущую движущую меру сжатия либо необратимую координату растяжения и её градиент.
Friend Function TryReadCoordinateDrive(ByRef strain() As Double, ByRef oldStrain() As Double, _
        ByRef oldEffective() As Double, ByVal priorCoordinate As Double, ByRef value As Double, _
        ByRef gradient() As Double, Optional ByVal needGradient As Boolean = True, Optional ByVal compression As Boolean = True, Optional ByVal tensionActivation As Boolean = False) As Boolean
    If Not mReady Then Exit Function
    Dim trial(1 To 6) As Double, volume As Double, i As Long, j As Long, column As Long, a As Long, b As Long
    volume = mLame * ((strain(1) - oldStrain(1)) + (strain(2) - oldStrain(2)) + (strain(3) - oldStrain(3)))
    For i = 1 To 3: trial(i) = oldEffective(i) + 2# * mG * (strain(i) - oldStrain(i)) + volume: Next i
    For i = 4 To 6: trial(i) = oldEffective(i) + mG * (strain(i) - oldStrain(i)): Next i
    Dim trace As Double, q As Double, values(1 To 3) As Double, identity(1 To 3, 1 To 3) As Double
    Dim equivalent As Double, principalGradient(1 To 3) As Double, nominal As Double, effective As Double
    CoupledStressInvariants trial, trace, q, values(1), values(2), values(3)
    For i = 1 To 3: identity(i, i) = 1#: Next i
    EquivalentCoordinate values, identity, compression, equivalent, principalGradient
    If compression Then
        mCompression.Stresses priorCoordinate, nominal, effective
        value = equivalent + priorCoordinate - effective / mModulus
    ElseIf tensionActivation Then
        mTension.Stresses priorCoordinate, nominal, effective
        value = equivalent - effective / mModulus
    Else
        mTension.Stresses priorCoordinate, nominal, effective
        Dim drive As Double: drive = equivalent + (priorCoordinate - effective / mModulus)
        value = GeomMax(priorCoordinate, drive)
        If needGradient Then
            ' В окрестности переключения максимума используется разностная производная фактического закона.
            If Abs(drive - priorCoordinate) <= 0.000000001 Then Exit Function
            If drive < priorCoordinate Then
                For column = 1 To 6: gradient(column) = 0#: Next column
                TryReadCoordinateDrive = True: Exit Function
            End If
        End If
    End If
    If Not needGradient Then TryReadCoordinateDrive = True: Exit Function
    Dim projectors(1 To 3, 1 To 3, 1 To 3) As Double
    If Not PrepareProjectors(trial, values, projectors) Then Exit Function
    For column = 1 To 6
        gradient(column) = 0#
        For i = 1 To 3
            For a = 1 To 3
                For b = 1 To 3
                    gradient(column) = gradient(column) + principalGradient(i) * projectors(a, b, i) * mElastic(a, b, column)
                Next b
            Next a
        Next i
    Next column
    TryReadCoordinateDrive = True
End Function

' Строит производную по инженерным деформациям при согласовании с фактическим однократным или замкнутым шагом.
' Отказ не означает отказ материала: вызывающий слой может собрать его разностную касательную.
Friend Function TryBuild(ByRef strain() As Double, ByRef oldStrain() As Double, ByRef oldEffective() As Double, _
        ByVal oldT As Double, ByVal oldC As Double, ByRef expectedStress() As Double, ByRef expectedEffective() As Double, _
        ByVal expectedT As Double, ByVal expectedC As Double, ByRef tangent() As Double, _
        ByRef lastTrial() As Double, ByRef lastSpectrum() As Double, ByVal lastReady As Boolean, _
        Optional ByVal nativeSingleUpdate As Boolean = False) As Boolean
    If Not mReady Then Exit Function
    On Error GoTo ArithmeticFailed
    Dim trial(1 To 6) As Double, increment(1 To 6) As Double, volume As Double, moved As Boolean, i As Long, j As Long
    For i = 1 To 6
        increment(i) = strain(i) - oldStrain(i)
        If increment(i) <> 0# Then moved = True
    Next i
    If Not moved Then Exit Function ' Точная принятая точка может иметь разные односторонние касательные.
    volume = mLame * (increment(1) + increment(2) + increment(3))
    For i = 1 To 3: trial(i) = oldEffective(i) + 2# * mG * increment(i) + volume: Next i
    For i = 4 To 6: trial(i) = oldEffective(i) + mG * increment(i): Next i
    Dim trace As Double, q As Double, initial(1 To 3) As Double, values(1 To 3) As Double, jacobian(1 To 3, 1 To 3) As Double
    ' Главные напряжения зависят только от шести компонент пробного тензора.
    ' Нулевые компоненты пересчитываются, чтобы сохранить различие знаковых нулей x87.
    Dim reuseSpectrum As Boolean: reuseSpectrum = lastReady
    If reuseSpectrum Then
        For i = 1 To 6
            If trial(i) = 0# Or trial(i) <> lastTrial(i) Then reuseSpectrum = False: Exit For
        Next i
    End If
    If reuseSpectrum Then
        For i = 1 To 3: initial(i) = lastSpectrum(i): Next i
    Else
        CoupledStressInvariants trial, trace, q, initial(1), initial(2), initial(3)
    End If
    Dim projectors(1 To 3, 1 To 3, 1 To 3) As Double
    If Not PrepareProjectors(trial, initial, projectors) Then Exit Function
    For i = 1 To 3: values(i) = initial(i): jacobian(i, i) = 1#: Next i
    Dim priorT As TBranchGradient, priorC As TBranchGradient, nextT As TBranchGradient, nextC As TBranchGradient, selected As TBranchGradient
    priorT.coordinate = oldT: priorC.coordinate = oldC
    Dim equivalent As Double, equivalentGradient(1 To 3) As Double
    Dim nominal(1 To 3) As Double, effective(1 To 3) As Double
    Dim nominalJacobian(1 To 3, 1 To 3) As Double
    Dim stress(1 To 6) As Double, elasticStress(1 To 6) As Double, lastStress(1 To 6) As Double, lastEffective(1 To 6) As Double
    Dim iteration As Long, maximum As Double, error As Double
    For iteration = 0 To mClosureIterations
        EquivalentCoordinate values, jacobian, False, equivalent, equivalentGradient, nativeSingleUpdate
        AdvanceBranch mTension, priorT, equivalent, equivalentGradient, nextT, Not nativeSingleUpdate
        EquivalentCoordinate values, jacobian, True, equivalent, equivalentGradient, nativeSingleUpdate
        AdvanceBranch mCompression, priorC, equivalent, equivalentGradient, nextC, Not nativeSingleUpdate
        For i = 1 To 3
            If values(i) < 0# Then selected = nextC Else selected = nextT
            nominal(i) = values(i) * selected.NominalFactor
            effective(i) = values(i) * selected.EffectiveFactor
            For j = 1 To 3
                nominalJacobian(i, j) = jacobian(i, j) * selected.NominalFactor + values(i) * selected.NominalGradient(j)
            Next j
        Next i
        Reconstruct projectors, nominal, stress: Reconstruct projectors, effective, elasticStress
        If nativeSingleUpdate Then
            error = mModulus * GeomMax(Abs(nextT.coordinate - expectedT), Abs(nextC.coordinate - expectedC))
            For i = 1 To 6
                error = GeomMax(error, Abs(stress(i) - expectedStress(i)))
                error = GeomMax(error, Abs(elasticStress(i) - expectedEffective(i)))
            Next i
            If error > 8# * mClosureTolerance Then Exit Function ' Производная допускается только для фактически вычисленного первого обновления.
            AssembleTangent initial, nominal, nominalJacobian, projectors, tangent
            TryBuild = True: Exit Function
        End If
        If iteration > 0 Then
            maximum = mModulus * GeomMax(Abs(nextT.coordinate - priorT.coordinate), Abs(nextC.coordinate - priorC.coordinate))
            For i = 1 To 6
                maximum = GeomMax(maximum, Abs(stress(i) - lastStress(i)))
                maximum = GeomMax(maximum, Abs(elasticStress(i) - lastEffective(i)))
            Next i
            If maximum <= mClosureTolerance Then
                error = mModulus * GeomMax(Abs(nextT.coordinate - expectedT), Abs(nextC.coordinate - expectedC))
                For i = 1 To 6
                    error = GeomMax(error, Abs(stress(i) - expectedStress(i)))
                    error = GeomMax(error, Abs(elasticStress(i) - expectedEffective(i)))
                Next i
                If error > 8# * mClosureTolerance Then Exit Function
                AssembleTangent initial, nominal, nominalJacobian, projectors, tangent
                TryBuild = True: Exit Function
            End If
        End If
        priorT = nextT: priorC = nextC
        ' Производная эффективных напряжений нужна только для следующего прохода замыкания.
        For i = 1 To 3
            If values(i) < 0# Then selected = nextC Else selected = nextT
            For j = 1 To 3
                jacobian(i, j) = jacobian(i, j) * selected.EffectiveFactor + values(i) * selected.EffectiveGradient(j)
            Next j
            values(i) = effective(i)
        Next i
        For i = 1 To 6: lastStress(i) = stress(i): lastEffective(i) = elasticStress(i): Next i
    Next iteration
    Exit Function
ArithmeticFailed:
    If Err.number <> 6 And Err.number <> 11 Then Err.Raise Err.number, Err.source, Err.description
End Function

' Вычисляет полиномиальные проекторы простых корней и проверяет их полноту и идемпотентность.
' Близкие корни и знаковая граница требуют другого вычисления производной.
Private Function PrepareProjectors(ByRef stress() As Double, ByRef values() As Double, ByRef projectors() As Double) As Boolean
    If Not mKernel Is Nothing Then
        If mKernel.TryPrepareProjectors(VarPtr(stress(1)), VarPtr(values(1)), VarPtr(projectors(1, 1, 1)), _
                SIGN_GAP_RATIO, PRINCIPAL_GAP_RATIO, PROJECTOR_TOLERANCE) Then
            PrepareProjectors = True
            Exit Function
        End If
    End If
    Dim magnitude As Double, i As Long, j As Long, k As Long, a As Long, b As Long
    magnitude = 1#
    For i = 1 To 3: magnitude = GeomMax(magnitude, Abs(values(i))): Next i
    For i = 1 To 3
        If Abs(values(i)) <= SIGN_GAP_RATIO * magnitude Then Exit Function
        For j = i + 1 To 3
            If Abs(values(i) - values(j)) <= PRINCIPAL_GAP_RATIO * magnitude Then Exit Function
        Next j
    Next i
    Dim tensor(1 To 3, 1 To 3) As Double, squared(1 To 3, 1 To 3) As Double, denominator As Double, value As Double, error As Double
    For i = 1 To 3: tensor(i, i) = stress(i): Next i
    tensor(1, 2) = stress(4): tensor(2, 1) = stress(4)
    tensor(1, 3) = stress(5): tensor(3, 1) = stress(5)
    tensor(2, 3) = stress(6): tensor(3, 2) = stress(6)
    For a = 1 To 3
        For b = a To 3
            For k = 1 To 3: squared(a, b) = squared(a, b) + tensor(a, k) * tensor(k, b): Next k
        Next b
    Next a
    For i = 1 To 3
        j = i Mod 3 + 1: k = j Mod 3 + 1
        denominator = (values(i) - values(j)) * (values(i) - values(k))
        Dim sumRoots As Double, productRoots As Double
        sumRoots = values(j) + values(k): productRoots = values(j) * values(k)
        For a = 1 To 3
            For b = a To 3
                value = squared(a, b) - sumRoots * tensor(a, b)
                If a = b Then value = value + productRoots
                projectors(a, b, i) = value / denominator
                projectors(b, a, i) = projectors(a, b, i)
            Next b
        Next a
    Next i
    ' Симметричные элементы дают одинаковый остаток в проверках.
    For a = 1 To 3
        For b = a To 3
            value = 0#
            For i = 1 To 3: value = value + projectors(a, b, i): Next i
            If a = b Then value = value - 1#
            error = GeomMax(error, Abs(value))
            For i = 1 To 3
                value = -projectors(a, b, i)
                For k = 1 To 3: value = value + projectors(a, k, i) * projectors(k, b, i): Next k
                error = GeomMax(error, Abs(value))
            Next i
        Next b
    Next a
    PrepareProjectors = (error <= PROJECTOR_TOLERANCE)
End Function

' Дифференцирует эквивалентную координату выбранной знаковой части по трём исходным главным напряжениям.
Private Sub EquivalentCoordinate(ByRef values() As Double, ByRef jacobian() As Double, ByVal compression As Boolean, _
        ByRef equivalent As Double, ByRef gradient() As Double, Optional ByVal identityJacobian As Boolean = False)
    Dim selected(1 To 3) As Double, active(1 To 3) As Boolean, trace As Double, mean As Double, q As Double
    Dim i As Long, j As Long, factor As Double, derivative As Double, high As Double
    equivalent = 0#: For j = 1 To 3: gradient(j) = 0#: Next j
    For i = 1 To 3
        active(i) = (Not compression Or values(i) < 0#)
        If active(i) Then selected(i) = values(i)
        trace = trace + selected(i)
    Next i
    high = selected(1): mean = trace / 3#
    q = Sqr(0.5 * ((selected(1) - selected(2)) ^ 2 + (selected(2) - selected(3)) ^ 2 + (selected(3) - selected(1)) ^ 2))
    factor = (1# - mAlpha) * mModulus
    If compression Then
        equivalent = (mAlpha * trace + q + mGamma * high) / factor
    Else
        If high < mTension.StressFloor Then Exit Sub
        factor = factor * mRatio: equivalent = (mAlpha * trace + q + mBeta * high) / factor
    End If
    For i = 1 To 3
        If active(i) Then
            derivative = mAlpha
            If q > 0# Then derivative = derivative + 1.5 * (selected(i) - mean) / q
            If i = 1 Then
                If compression Then derivative = derivative + mGamma Else derivative = derivative + mBeta
            End If
            If identityJacobian Then ' Однократный шаг дифференцируется прямо по главным напряжениям прогноза.
                gradient(i) = derivative / factor
            Else
                For j = 1 To 3: gradient(j) = gradient(j) + derivative * jacobian(i, j) / factor: Next j
            End If
        End If
    Next i
End Sub

' Применяет правило цепочки к необратимой координате, обеим таблицам и знаменателю масштабирования.
Private Sub AdvanceBranch(ByVal branch As CCoupledConcreteBackbone, ByRef prior As TBranchGradient, _
        ByVal equivalent As Double, ByRef equivalentGradient() As Double, ByRef updated As TBranchGradient, _
        ByVal carryEffectiveGradient As Boolean)
    Dim nominal As Double, effective As Double, nominalSlope As Double, effectiveSlope As Double
    Dim plastic As Double, plasticGradient(1 To 3) As Double, reference As Double, referenceGradient As Double, j As Long
    branch.StressesAndSlopes prior.coordinate, nominal, effective, nominalSlope, effectiveSlope
    plastic = prior.coordinate - effective / mModulus
    For j = 1 To 3: plasticGradient(j) = (1# - effectiveSlope / mModulus) * prior.gradient(j): Next j
    updated.coordinate = GeomMax(prior.coordinate, equivalent + plastic)
    For j = 1 To 3
        If equivalent + plastic > prior.coordinate Then
            updated.gradient(j) = equivalentGradient(j) + plasticGradient(j)
        Else
            updated.gradient(j) = prior.gradient(j)
        End If
    Next j
    branch.StressesAndSlopes updated.coordinate, nominal, effective, nominalSlope, effectiveSlope
    reference = mModulus * (updated.coordinate - plastic)
    updated.NominalFactor = nominal / reference: updated.EffectiveFactor = effective / reference
    For j = 1 To 3
        referenceGradient = mModulus * (updated.gradient(j) - plasticGradient(j))
        updated.NominalGradient(j) = (nominalSlope * updated.gradient(j) - updated.NominalFactor * referenceGradient) / reference
        If carryEffectiveGradient Then _
            updated.EffectiveGradient(j) = (effectiveSlope * updated.gradient(j) - updated.EffectiveFactor * referenceGradient) / reference
    Next j
End Sub

' Восстанавливает шесть компонент тензора из неизменных проекторов и текущих главных значений.
Private Sub Reconstruct(ByRef projectors() As Double, ByRef principal() As Double, ByRef tensor() As Double)
    Dim i As Long, j As Long
    For i = 1 To 6: tensor(i) = 0#: Next i
    For j = 1 To 3
        For i = 1 To 3: tensor(i) = tensor(i) + principal(j) * projectors(i, i, j): Next i
        tensor(4) = tensor(4) + principal(j) * projectors(1, 2, j)
        tensor(5) = tensor(5) + principal(j) * projectors(1, 3, j)
        tensor(6) = tensor(6) + principal(j) * projectors(2, 3, j)
    Next j
End Sub

' Собирает касательную для различных главных напряжений из проекторов 3 на 3.
' Коэффициенты изотропной упругости общие для всех компонент.
' Сохраняет порядок суммирования в каждом элементе касательной.
Private Sub AssembleTangent(ByRef initial() As Double, ByRef nominal() As Double, ByRef jacobian() As Double, _
        ByRef projectors() As Double, ByRef tangent() As Double)
    If Not mKernel Is Nothing Then
        If mKernel.TryAssembleSpectral(VarPtr(mElastic(1, 1, 1)), VarPtr(initial(1)), VarPtr(nominal(1)), _
                VarPtr(jacobian(1, 1)), VarPtr(projectors(1, 1, 1)), VarPtr(tangent(1, 1))) Then Exit Sub
        Set mKernel = Nothing
    End If
    Dim column As Long, a As Long, b As Long, i As Long, j As Long, first As Long, second As Long
    Dim projection(1 To 9, 1 To 3) As Double, scaledShear(1 To 9, 1 To 3) As Double
    Dim scaledLame(1 To 9, 1 To 3) As Double, scaledLongitudinal(1 To 9, 1 To 3) As Double
    Dim mixed(1 To 9, 1 To 6) As Double, principalIncrement(1 To 3) As Double
    Dim ratio As Double, value As Double, entry As Double
    Dim element As Long, start As Long, shearStart As Long, shearEnd As Long
    Dim dxx As Double, dyy As Double, dzz As Double, dxy As Double, dxz As Double, dyz As Double
    Dim firstTerm As Double, secondTerm As Double, thirdTerm As Double
    Dim firstDirection As Double, secondDirection As Double, thirdDirection As Double
    For i = 1 To 3
        element = 0
        For b = 1 To 3
            For a = 1 To 3
                element = element + 1
                entry = projectors(a, b, i)
                projection(element, i) = entry ' Индекс меняется сначала по строке проектора 3 на 3.
                scaledLame(element, i) = entry * mLame
                scaledLongitudinal(element, i) = entry * mElastic(1, 1, 1)
                scaledShear(element, i) = entry * mG
            Next a
        Next b
    Next i
    For column = 1 To 6
        Select Case column
            Case 1
                For i = 1 To 3
                    principalIncrement(i) = scaledLongitudinal(1, i) + scaledLame(5, i) + scaledLame(9, i)
                Next i
            Case 2
                For i = 1 To 3
                    principalIncrement(i) = scaledLame(1, i) + scaledLongitudinal(5, i) + scaledLame(9, i)
                Next i
            Case 3
                For i = 1 To 3
                    principalIncrement(i) = scaledLame(1, i) + scaledLame(5, i) + scaledLongitudinal(9, i)
                Next i
            Case Else
                first = 1: second = column - 2
                If column = 6 Then first = 2: second = 3
                shearStart = 3 * (second - 1): shearEnd = 3 * (first - 1)
                For i = 1 To 3
                    principalIncrement(i) = scaledShear(shearStart + first, i) + scaledShear(shearEnd + second, i)
                Next i
        End Select
        dxx = 0#: dyy = 0#: dzz = 0#: dxy = 0#: dxz = 0#: dyz = 0#
        For i = 1 To 3
            value = 0#
            For j = 1 To 3: value = value + jacobian(i, j) * principalIncrement(j): Next j
            dxx = dxx + value * projection(1, i): dyy = dyy + value * projection(5, i)
            dzz = dzz + value * projection(9, i): dxy = dxy + value * projection(4, i)
            dxz = dxz + value * projection(7, i): dyz = dyz + value * projection(8, i)
        Next i
        tangent(1, column) = dxx: tangent(2, column) = dyy: tangent(3, column) = dzz
        tangent(4, column) = dxy: tangent(5, column) = dxz: tangent(6, column) = dyz
    Next column
    For i = 1 To 2
        For j = i + 1 To 3
            ratio = (nominal(i) - nominal(j)) / (initial(i) - initial(j))
            For start = 0 To 6 Step 3 ' Общие операнды для трёх нормальных компонент.
                firstDirection = projection(start + 1, j)
                secondDirection = projection(start + 2, j)
                thirdDirection = projection(start + 3, j)
                For a = 1 To 3
                    firstTerm = scaledLame(a, i)
                    secondTerm = scaledLame(a + 3, i)
                    thirdTerm = scaledLame(a + 6, i)
                    element = start + a
                    mixed(element, 1) = scaledLongitudinal(a, i) * firstDirection _
                                      + secondTerm * secondDirection + thirdTerm * thirdDirection
                    mixed(element, 2) = firstTerm * firstDirection _
                                      + scaledLongitudinal(a + 3, i) * secondDirection + thirdTerm * thirdDirection
                    mixed(element, 3) = firstTerm * firstDirection _
                                      + secondTerm * secondDirection + scaledLongitudinal(a + 6, i) * thirdDirection
                Next a
            Next start
            For column = 4 To 6
                first = 1: second = column - 2
                If column = 6 Then first = 2: second = 3
                shearStart = 3 * (second - 1): shearEnd = 3 * (first - 1)
                For start = 0 To 6 Step 3
                    firstDirection = projection(start + first, j)
                    secondDirection = projection(start + second, j)
                    For a = 1 To 3
                        mixed(start + a, column) = scaledShear(shearStart + a, i) * firstDirection _
                                                     + scaledShear(shearEnd + a, i) * secondDirection
                    Next a
                Next start
            Next column
            For column = 1 To 6
                tangent(1, column) = tangent(1, column) + ratio * (mixed(1, column) + mixed(1, column))
                tangent(2, column) = tangent(2, column) + ratio * (mixed(5, column) + mixed(5, column))
                tangent(3, column) = tangent(3, column) + ratio * (mixed(9, column) + mixed(9, column))
                tangent(4, column) = tangent(4, column) + ratio * (mixed(4, column) + mixed(2, column))
                tangent(5, column) = tangent(5, column) + ratio * (mixed(7, column) + mixed(3, column))
                tangent(6, column) = tangent(6, column) + ratio * (mixed(8, column) + mixed(6, column))
            Next column
        Next j
    Next i
End Sub
