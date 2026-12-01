' Переводит намеченное приращение использования предела стали в длину нормированной проекции.
' Нормировка выбранной точки совпадает с длиной секущей на предыдущем принятом шаге.
Private Function PostpeakMaterialStep(ByVal spacing As Double, ByVal utilization As Double, ByVal increment As Double) As Double
    If spacing <= 0# Or increment <= 0# Or utilization > 1# Then Exit Function
    Dim advance As Double, tolerance As Double, target As Double
    advance = GeomMin(1.6 * increment, 0.03)
    tolerance = mSearchAccuracy.MaterialStrainRelativeTolerance
    If tolerance > 0# Then
        If utilization < 1# - tolerance Then
            target = 1# - 0.1 * tolerance
        Else
            target = 1# + 0.1 * tolerance
        End If
        advance = GeomMin(advance, target - utilization)
    End If
    If advance > 0# Then PostpeakMaterialStep = spacing * (advance / increment)
End Function
