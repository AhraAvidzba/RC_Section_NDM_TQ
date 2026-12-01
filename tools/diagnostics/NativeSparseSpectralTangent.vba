' Собирает спектральную производную. В каждом столбце матрицы упругого приращения
' для одного инженерного компонента ненулевым может быть только один элемент.
' Произведение каждого проектора на эту матрицу используется и в следе, и в смешанной производной.
Private Sub AssembleTangent(ByRef initial() As Double, ByRef nominal() As Double, ByRef jacobian() As Double, _
        ByRef projectors() As Double, ByRef tangent() As Double)
    Dim column As Long, a As Long, b As Long, i As Long, j As Long, component As Long
    Dim principalIncrement(1 To 3) As Double, derivative(1 To 3, 1 To 3) As Double
    Dim projected(1 To 3, 1 To 3, 1 To 3) As Double, mixed(1 To 3, 1 To 3) As Double
    Dim ratios(1 To 3, 1 To 3) As Double, value As Double, coefficient As Double, ratio As Double
    For i = 1 To 2
        For j = i + 1 To 3: ratios(i, j) = (nominal(i) - nominal(j)) / (initial(i) - initial(j)): Next j
    Next i
    For column = 1 To 6
        Erase projected
        For b = 1 To 3
            component = mElasticRow(b, column)
            If component > 0 Then
                coefficient = mElastic(component, b, column)
                For i = 1 To 3
                    For a = 1 To 3: projected(a, b, i) = projectors(a, component, i) * coefficient: Next a
                Next i
            End If
        Next b
        For i = 1 To 3
            principalIncrement(i) = projected(1, 1, i) + projected(2, 2, i) + projected(3, 3, i)
        Next i
        Erase derivative
        For i = 1 To 3
            value = 0#
            For j = 1 To 3: value = value + jacobian(i, j) * principalIncrement(j): Next j
            For a = 1 To 3
                For b = a To 3: derivative(a, b) = derivative(a, b) + value * projectors(a, b, i): Next b
            Next a
        Next i
        For i = 1 To 2
            For j = i + 1 To 3
                ratio = ratios(i, j)
                For b = 1 To 3
                    For a = 1 To 3
                        mixed(a, b) = projected(a, 1, i) * projectors(1, b, j) + projected(a, 2, i) * projectors(2, b, j) _
                                + projected(a, 3, i) * projectors(3, b, j)
                    Next a
                Next b
                For a = 1 To 3
                    For b = a To 3: derivative(a, b) = derivative(a, b) + ratio * (mixed(a, b) + mixed(b, a)): Next b
                Next a
            Next j
        Next i
        For i = 1 To 3: tangent(i, column) = derivative(i, i): Next i
        tangent(4, column) = derivative(1, 2): tangent(5, column) = derivative(1, 3): tangent(6, column) = derivative(2, 3)
    Next column
End Sub
