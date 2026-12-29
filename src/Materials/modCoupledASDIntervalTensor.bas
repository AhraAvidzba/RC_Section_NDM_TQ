Attribute VB_Name = "modCoupledASDIntervalTensor"
Option Explicit

' ====================================================================
' Интервальная оценка взвешенного отклика одной станции ASD.
' Единицы ядра: деформация безразмерная, напряжения в МПа.
' ====================================================================

Private Const ALPHA_ASD As Double = 4# / 33#

' Ограничивает запас отклика по эллипсоиду с заданной ковариацией деформации.
Public Function TryCoupledASDConcretePrice(ByVal tension As CCoupledConcreteBackbone, ByVal compression As CCoupledConcreteBackbone, _
        ByVal modulus As Double, ByVal ratio As Double, ByVal limit As Double, ByVal oldT As Double, ByVal oldC As Double, _
        ByRef stress() As Double, ByRef elastic() As Double, ByRef covariance() As Double, ByRef weight() As Double, _
        ByRef affine() As Double, ByVal constant As Double, ByVal phaseWeight As Double, _
        ByRef lower As Double, Optional ByRef stressEnvelope As Double = 0#) As Boolean
    Dim high As Double, middle As Double, low As Double, trace As Double, q As Double
    Dim positive(1 To 6) As Double, elasticCovariance() As Double, weightedElastic(1 To 6) As Double
    TransformCovariance elastic, covariance, elasticCovariance
    Dim i As Long, j As Long, beta As Double, spread As Double
    spread = FrobeniusBound(elasticCovariance)
    beta = (1# - ALPHA_ASD) * ratio - (1# + ALPHA_ASD)
    CoupledStressInvariants stress, trace, q, high, middle, low
    CoupledScaleStressSigns stress, high, middle, low, 1#, 0#, positive
    Dim tLo As Double, tHi As Double, cLo As Double, cHi As Double, unusedLow As Double, unusedHigh As Double
    Dim cUseLo As Double, cUseHi As Double, center As Double, support As Double, loDrive As Double, hiDrive As Double
    center = (ALPHA_ASD * trace + q + beta * GeomMax(0#, high) + 3# * GeomMin(0#, high)) / ((1# - ALPHA_ASD) * modulus * ratio)
    support = (Sqr(3#) * ALPHA_ASD + Sqr(1.5) + GeomMax(Abs(beta), 3#)) * spread / ((1# - ALPHA_ASD) * modulus * ratio)
    loDrive = center - support: hiDrive = center + support
    If high - spread < tension.StressFloor Then
        If high + spread < tension.StressFloor Then
            loDrive = 0#: hiDrive = 0#
        Else
            loDrive = GeomMin(loDrive, 0#): hiDrive = GeomMax(hiDrive, 0#)
        End If
    End If
    If Not tension.TryReadScaleInterval(modulus, oldT, loDrive, hiDrive, tLo, tHi, unusedLow, unusedHigh) Then Exit Function
    high = GeomMin(0#, high): middle = GeomMin(0#, middle): low = GeomMin(0#, low)
    trace = high + middle + low
    q = Sqr(0.5 * ((high - middle) ^ 2 + (middle - low) ^ 2 + (low - high) ^ 2))
    center = (ALPHA_ASD * trace + q + 3# * high) / ((1# - ALPHA_ASD) * modulus)
    support = (Sqr(3#) * ALPHA_ASD + Sqr(1.5) + GeomMax(Abs(beta), 3#)) * spread / ((1# - ALPHA_ASD) * modulus)
    If Not compression.TryReadScaleInterval(modulus, oldC, center - support, center + support, _
            cLo, cHi, cUseLo, cUseHi) Then Exit Function
    Dim middleScale As Double, stressDot As Double, posDot As Double, posNorm As Double
    Dim stressSupport As Double, posSupport As Double, localLinear(1 To 6) As Double
    middleScale = 0.5 * (cLo + cHi)
    For i = 1 To 6
        stressDot = stressDot + weight(i) * stress(i)
        posDot = posDot + weight(i) * positive(i)
        If i <= 3 Then posNorm = posNorm + weight(i) ^ 2 Else posNorm = posNorm + 0.5 * weight(i) ^ 2
        For j = 1 To 6: weightedElastic(i) = weightedElastic(i) + elastic(j, i) * weight(j): Next j
        localLinear(i) = affine(i) + middleScale * weightedElastic(i)
    Next i
    stressSupport = CoupledCovarianceSupport(elasticCovariance, weight)
    posSupport = Sqr(posNorm) * spread
    lower = constant + middleScale * stressDot - CoupledCovarianceSupport(covariance, localLinear)
    lower = lower + LowerProduct(tLo - cHi, tHi - cLo, posDot - posSupport, posDot + posSupport)
    lower = lower + LowerProduct(cLo - middleScale, cHi - middleScale, stressDot - stressSupport, stressDot + stressSupport)
    lower = lower + GeomMin(phaseWeight * cUseLo, phaseWeight * cUseHi) / limit
    stressEnvelope = (Sqr(stress(1) ^ 2 + stress(2) ^ 2 + stress(3) ^ 2 + _
                          2# * (stress(4) ^ 2 + stress(5) ^ 2 + stress(6) ^ 2)) + spread) * GeomMax(tHi, cHi)
    TryCoupledASDConcretePrice = IsFiniteDouble(lower)
End Function

' Переносит эллипсоид деформаций в пространство упругих прогнозов.
Private Sub TransformCovariance(ByRef elastic() As Double, ByRef strainCovariance() As Double, ByRef stressCovariance() As Double)
    Dim left(1 To 6, 1 To 6) As Double, i As Long, j As Long, k As Long
    ReDim stressCovariance(1 To 6, 1 To 6)
    For i = 1 To 6
        For j = 1 To 6
            For k = 1 To 6: left(i, j) = left(i, j) + elastic(i, k) * strainCovariance(k, j): Next k
        Next j
    Next i
    For i = 1 To 6
        For j = 1 To 6
            For k = 1 To 6: stressCovariance(i, j) = stressCovariance(i, j) + left(i, k) * elastic(j, k): Next k
        Next j
    Next i
End Sub

' Оценивает максимальное изменение нормы Фробениуса через степень матрицы Грама.
Private Function FrobeniusBound(ByRef covariance() As Double) As Double
    Dim gram(1 To 6, 1 To 6) As Double, square(1 To 6, 1 To 6) As Double
    Dim i As Long, j As Long, k As Long, factor As Double, norm As Double, current As Double, entry As Double, power As Double
    For i = 1 To 6
        current = 0#
        For j = 1 To 6
            factor = 1#
            If i > 3 Then factor = Sqr(2#)
            If j > 3 Then factor = factor * Sqr(2#)
            gram(i, j) = covariance(i, j) * factor
            current = current + Abs(gram(i, j))
        Next j
        norm = GeomMax(norm, current)
    Next i
    If norm <= 0# Then Exit Function
    For i = 1 To 6
        For j = 1 To 6: gram(i, j) = gram(i, j) / norm: Next j
    Next i
    For i = 1 To 6
        For j = 1 To 6
            For k = 1 To 6: square(i, j) = square(i, j) + gram(i, k) * gram(k, j): Next k
        Next j
    Next i
    For i = 1 To 6
        current = 0#
        For j = 1 To 6
            entry = 0#
            For k = 1 To 6: entry = entry + square(i, k) * square(k, j): Next k
            current = current + Abs(entry)
        Next j
        power = GeomMax(power, current)
    Next i
    FrobeniusBound = Sqr(norm * Sqr(Sqr(power))) * (1# + 0.00000000000002)
End Function

' Возвращает опорную функцию эллипсоида в заданном направлении.
Public Function CoupledCovarianceSupport(ByRef covariance() As Double, ByRef weight() As Double) As Double
    Dim i As Long, j As Long, value As Double, magnitude As Double
    For i = 1 To 6
        For j = 1 To 6
            value = weight(i) * covariance(i, j) * weight(j)
            magnitude = magnitude + Abs(value)
            CoupledCovarianceSupport = CoupledCovarianceSupport + value
        Next j
    Next i
    CoupledCovarianceSupport = Sqr(GeomMax(0#, CoupledCovarianceSupport + magnitude * 0.000000000000008))
End Function

Private Function LowerProduct(ByVal a As Double, ByVal b As Double, ByVal c As Double, ByVal d As Double) As Double
    LowerProduct = GeomMin(GeomMin(a * c, a * d), GeomMin(b * c, b * d))
End Function
