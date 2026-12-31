VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledSignedTerminalBound"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Двусторонняя линейная оценка нагрузки по слабым уравнениям и шести усилиям.
' Начало интервала отсчитывается от фактической силовой невязки. Кинематические
' связи считаются точными. Материальная строка имеет собственную ширину в её единицах.
' ==========================================================================

Private Const RESULTANT_COUNT As Long = 6
Private Const DUAL_CHECK_MARGIN As Double = 0.00000002 ' Допуск согласования прямой и двойственной задач CCoupledMinimaxStep.
Private Const SUPPORT_ROUNDING As Double = 3.552713678800501E-15 ' Запас арифметики при нормировке линейной цели.

' Ограничивает модуль поправки lambda внутри симметричных полос слабых уравнений и шести усилий.
' Связи и управляющая строка сохраняют собственные покомпонентные полосы.
Friend Function TryCenteredUpper(ByVal floor As Double, ByRef residual() As Double, ByRef weights() As Double, _
        ByRef resultants() As Double, ByRef projection() As Double, ByRef upper As Double) As Boolean
    If Not IsFiniteDouble(floor) Or floor <= 0# Then Exit Function
    On Error GoTo FailedArithmetic
    Dim weakCount As Long, count As Long, i As Long, forceIndex As Long
    weakCount = UBound(projection, 1): count = UBound(residual)
    If weakCount < 1 Or count <= weakCount Or LBound(projection, 1) <> 1 Or LBound(projection, 2) <> 1 Or _
        UBound(projection, 2) <> RESULTANT_COUNT Or LBound(resultants) <> 1 Or UBound(resultants) <> RESULTANT_COUNT Or _
        LBound(residual) <> 1 Or LBound(weights) <> 1 Or UBound(weights) <> count Then Exit Function

    Dim rowWidth() As Double, objective() As Double, widths() As Double, planes() As Double, bounds() As Double
    Dim objectiveScale As Double, projected As Double, gap As Double, coefficient As Double, forceWidth As Double
    ReDim rowWidth(1 To weakCount), objective(1 To weakCount, 1 To 1), widths(1 To weakCount)
    ReDim planes(1 To weakCount, 1 To 2 * RESULTANT_COUNT), bounds(1 To 2 * RESULTANT_COUNT)
    Dim remainder As Double, support As Double
    For i = 1 To count
        If Not IsFiniteDouble(residual(i)) Or Not IsFiniteDouble(weights(i)) Then Exit Function
        If i <= weakCount Then
            rowWidth(i) = GeomMax(floor, Abs(residual(i))): widths(i) = 1#
            objectiveScale = objectiveScale + Abs(weights(i)) * rowWidth(i)
        Else
            remainder = remainder + Abs(weights(i)) * GeomMax(floor, Abs(residual(i)))
        End If
    Next i
    For forceIndex = 1 To RESULTANT_COUNT
        If Not IsFiniteDouble(resultants(forceIndex)) Then Exit Function
        projected = 0#
        For i = 1 To weakCount
            coefficient = projection(i, forceIndex)
            If Not IsFiniteDouble(coefficient) Then Exit Function
            projected = projected + coefficient * residual(i)
            planes(i, forceIndex) = coefficient * rowWidth(i) / floor
            planes(i, forceIndex + RESULTANT_COUNT) = -planes(i, forceIndex)
        Next i
        gap = Abs(projected - resultants(forceIndex))
        If gap > 0.00001 * floor Then Exit Function ' Полосы должны описывать одну и ту же силовую сборку.
        forceWidth = (GeomMax(floor, Abs(resultants(forceIndex))) + gap) / floor
        bounds(forceIndex) = forceWidth: bounds(forceIndex + RESULTANT_COUNT) = forceWidth
    Next forceIndex
    If objectiveScale > 0# Then
        If Not TrySupport(1#, 2# * objectiveScale, weights, rowWidth, objective, widths, planes, bounds, support) Then Exit Function
    End If
    upper = support + remainder
    TryCenteredUpper = IsFiniteDouble(upper)
    Exit Function
FailedArithmetic:
    If Err.Number <> 6 And Err.Number <> 11 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

' Возвращает границы поправки к текущему lambda по проверенной сопряжённой строке.
' Граница учитывает проверяемый вклад остатка сопряжённого уравнения.
Friend Function TryEvaluate(ByVal floor As Double, ByRef residual() As Double, ByRef weights() As Double, _
        ByRef resultants() As Double, ByRef projection() As Double, ByVal materialWidth As Double, _
        ByRef lower As Double, ByRef upper As Double) As Boolean
    lower = 0#: upper = 0#
    On Error GoTo FailedArithmetic
    If Not IsFiniteDouble(floor) Or Not IsFiniteDouble(materialWidth) Then Exit Function
    If floor <= 0# Or materialWidth < 0# Then Exit Function
    Dim weakCount As Long, count As Long, i As Long, forceIndex As Long
    weakCount = UBound(projection, 1): count = UBound(residual)
    If LBound(projection, 1) <> 1 Or LBound(projection, 2) <> 1 Or UBound(projection, 2) <> RESULTANT_COUNT Or _
            LBound(resultants) <> 1 Or UBound(resultants) <> RESULTANT_COUNT Or _
            LBound(residual) <> 1 Or LBound(weights) <> 1 Or UBound(weights) <> count Then Exit Function
    If weakCount < 1 Or count <= weakCount Then Exit Function

    Dim rowWidth() As Double, objective() As Double, widths() As Double, planes() As Double, bounds() As Double
    Dim center As Double, objectiveScale As Double, coefficient As Double, shift As Double, forceWidth As Double
    ReDim rowWidth(1 To weakCount), objective(1 To weakCount, 1 To 1), widths(1 To weakCount)
    ReDim planes(1 To weakCount, 1 To 2 * RESULTANT_COUNT), bounds(1 To 2 * RESULTANT_COUNT)
    For i = 1 To count
        If Not IsFiniteDouble(residual(i)) Or Not IsFiniteDouble(weights(i)) Then Exit Function
        center = center - weights(i) * residual(i) ' Центр поправки смещён от lambda, найденного при конечной невязке.
        If i <= weakCount Then
            rowWidth(i) = GeomMax(floor, Abs(residual(i)))
            widths(i) = 1#
            objectiveScale = objectiveScale + Abs(weights(i)) * rowWidth(i)
        End If
    Next i
    For forceIndex = 1 To RESULTANT_COUNT
        If Not IsFiniteDouble(resultants(forceIndex)) Then Exit Function
        shift = resultants(forceIndex)
        For i = 1 To weakCount
            coefficient = projection(i, forceIndex)
            If Not IsFiniteDouble(coefficient) Then Exit Function
            shift = shift - coefficient * residual(i)
            planes(i, forceIndex) = coefficient * (rowWidth(i) / floor)
            planes(i, forceIndex + RESULTANT_COUNT) = -planes(i, forceIndex)
        Next i
        If Abs(shift) > 0.00001 * floor Then Exit Function ' Интегралы должны быть проекцией тех же слабых уравнений.
        forceWidth = GeomMax(floor, Abs(resultants(forceIndex)))
        bounds(forceIndex) = (forceWidth - shift) / floor
        bounds(forceIndex + RESULTANT_COUNT) = (forceWidth + shift) / floor
    Next forceIndex

    Dim material As Double, negativeSupport As Double, positiveSupport As Double
    material = Abs(weights(count)) * materialWidth
    If objectiveScale > 0# Then
        objectiveScale = 2# * objectiveScale ' Положительная базовая невязка превращает максимум в проверяемый минимакс одной строки.
        If Not TrySupport(-1#, objectiveScale, weights, rowWidth, objective, widths, planes, bounds, negativeSupport) Then Exit Function
        If Not TrySupport(1#, objectiveScale, weights, rowWidth, objective, widths, planes, bounds, positiveSupport) Then Exit Function
    End If
    lower = center - negativeSupport - material
    upper = center + positiveSupport + material
    TryEvaluate = True
    Exit Function
FailedArithmetic:
    If Err.Number <> 6 And Err.Number <> 11 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

' Ограничивает чувствительность lambda на той же касательной при нулевой невязке и закреплённой деформации стали.
' Нижняя граница вычисляется на допустимом векторе остатков. Она пригодна для выбора следующей пробы.
Friend Function TryResolutionFloor(ByVal floor As Double, ByRef weights() As Double, ByRef projection() As Double, _
        ByRef lower As Double, ByRef upper As Double) As Boolean
    lower = 0#: upper = 0#
    On Error GoTo FailedArithmetic
    If Not IsFiniteDouble(floor) Or floor <= 0# Then Exit Function
    Dim weakCount As Long, i As Long, forceIndex As Long
    weakCount = UBound(projection, 1)
    If weakCount < 1 Or UBound(weights) <= weakCount Or LBound(weights) <> 1 Then Exit Function
    If LBound(projection, 1) <> 1 Or LBound(projection, 2) <> 1 Or UBound(projection, 2) <> RESULTANT_COUNT Then Exit Function

    Dim rowWidth() As Double, objective() As Double, widths() As Double, planes() As Double, bounds() As Double
    Dim objectiveScale As Double, coefficient As Double, witness As Variant
    ReDim rowWidth(1 To weakCount), objective(1 To weakCount, 1 To 1), widths(1 To weakCount)
    ReDim planes(1 To weakCount, 1 To 2 * RESULTANT_COUNT), bounds(1 To 2 * RESULTANT_COUNT)
    For i = 1 To weakCount
        If Not IsFiniteDouble(weights(i)) Then Exit Function
        rowWidth(i) = floor: widths(i) = 1#
        objectiveScale = objectiveScale + Abs(weights(i)) * floor
    Next i
    For forceIndex = 1 To RESULTANT_COUNT
        bounds(forceIndex) = 1#: bounds(forceIndex + RESULTANT_COUNT) = 1#
        For i = 1 To weakCount
            coefficient = projection(i, forceIndex)
            If Not IsFiniteDouble(coefficient) Then Exit Function
            planes(i, forceIndex) = coefficient
            planes(i, forceIndex + RESULTANT_COUNT) = -coefficient
        Next i
    Next forceIndex
    If objectiveScale > 0# Then
        objectiveScale = 2# * objectiveScale
        If Not TrySupport(1#, objectiveScale, weights, rowWidth, objective, widths, planes, bounds, upper, witness) Then Exit Function
        Dim normalization As Double, projectionValue As Double, value As Double
        normalization = 1#
        For i = 1 To weakCount
            normalization = GeomMax(normalization, Abs(witness(i)))
            value = value + weights(i) * rowWidth(i) * witness(i)
        Next i
        For forceIndex = 1 To RESULTANT_COUNT
            projectionValue = 0#
            For i = 1 To weakCount: projectionValue = projectionValue + projection(i, forceIndex) * witness(i): Next i
            normalization = GeomMax(normalization, Abs(projectionValue))
        Next forceIndex
        lower = GeomMax(0#, value / normalization - DUAL_CHECK_MARGIN * objectiveScale)
        If lower > upper Then Exit Function
    End If
    TryResolutionFloor = True
    Exit Function
FailedArithmetic:
    If Err.Number <> 6 And Err.Number <> 11 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

' Ограничивает одну сторону lambda. Для нижней оценки дополнительно нужен допустимый вектор остатков.
Private Function TrySupport(ByVal direction As Double, ByVal objectiveScale As Double, ByRef weights() As Double, _
        ByRef rowWidth() As Double, ByRef objective() As Double, ByRef widths() As Double, ByRef planes() As Double, _
        ByRef bounds() As Double, ByRef support As Double, Optional ByRef witness As Variant) As Boolean
    Dim origin(1 To 1) As Double, correction() As Double, predicted As Double, i As Long
    Dim simplex As New CCoupledMinimaxStep
    origin(1) = 1#
    For i = 1 To UBound(rowWidth)
        objective(i, 1) = -direction * weights(i) * rowWidth(i) / objectiveScale
    Next i
    If IsMissing(witness) Then
        If Not simplex.TryBoundedSupportUpper(objective, widths, planes, bounds, support) Then Exit Function
        support = objectiveScale * (support + SUPPORT_ROUNDING)
    Else
        If Not simplex.TryMinimizeConstrained(objective, origin, widths, planes, bounds, UBound(bounds), correction, predicted) Then Exit Function
        support = objectiveScale * GeomMax(0#, 1# - predicted + DUAL_CHECK_MARGIN)
        witness = correction
    End If
    TrySupport = True
End Function
