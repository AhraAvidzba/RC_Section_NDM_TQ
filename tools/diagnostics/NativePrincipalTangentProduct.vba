' В собственном базисе недиагональные коэффициенты имеют вид a(i)+a(j).
' AD+DA воспроизводит эти коэффициенты; их диагональный вклад вычитается ниже.
Private Sub AssembleTangent(ByRef initial() As Double, ByRef nominal() As Double, ByRef jacobian() As Double, _
        ByRef projectors() As Double, ByRef tangent() As Double)
    Dim ratio12 As Double, ratio13 As Double, ratio23 As Double
    ratio12 = (nominal(1) - nominal(2)) / (initial(1) - initial(2))
    ratio13 = (nominal(1) - nominal(3)) / (initial(1) - initial(3))
    ratio23 = (nominal(2) - nominal(3)) / (initial(2) - initial(3))
    Dim coefficient(1 To 3) As Double
    coefficient(1) = 0.5 * (ratio12 + ratio13 - ratio23)
    coefficient(2) = ratio12 - coefficient(1)
    coefficient(3) = ratio13 - coefficient(1)
    Dim p(1 To 3, 1 To 6) As Double, rotation(1 To 3, 1 To 3) As Double
    Dim i As Long, j As Long, a As Long, b As Long, component As Long, column As Long, k As Long
    For component = 1 To 6
        a = mTensorFirst(component): b = mTensorSecond(component)
        For i = 1 To 3
            p(i, component) = projectors(a, b, i)
            rotation(a, b) = rotation(a, b) + coefficient(i) * p(i, component)
        Next i
        rotation(b, a) = rotation(a, b)
    Next component
    Dim stretch(1 To 3) As Double, response(1 To 3) As Double, volume As Double, value As Double
    For column = 1 To 6
        volume = 0#
        If column <= 3 Then volume = mLame
        For j = 1 To 3: stretch(j) = volume + 2# * mG * p(j, column): Next j
        For i = 1 To 3
            value = -2# * coefficient(i) * stretch(i)
            For j = 1 To 3: value = value + jacobian(i, j) * stretch(j): Next j
            response(i) = value
        Next i
        For component = 1 To 6
            a = mTensorFirst(component): b = mTensorSecond(component)
            value = p(1, component) * response(1) + p(2, component) * response(2) + p(3, component) * response(3)
            k = mElasticRow(b, column)
            If k > 0 Then value = value + rotation(a, k) * mElastic(k, b, column)
            k = mElasticRow(a, column)
            If k > 0 Then value = value + rotation(b, k) * mElastic(k, a, column)
            tangent(component, column) = value
        Next component
    Next column
End Sub
