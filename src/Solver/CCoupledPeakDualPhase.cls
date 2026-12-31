VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledPeakDualPhase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =======================================================================
' Фазовая плоскость для оценки погрешности принятого максимума нагрузки
' =======================================================================
' Столбцы касательной заданы в ортонормированных координатах поля, затем идут реакции связей и lambda.
' Первые строки относятся к слабым уравнениям. Последние соответствуют шести усилиям.
Private Const CONE_CLEARANCE As Double = 0.999 ' Запас до 45 градусов при поиске параметра регуляризации.
Private Const MIN_LOAD_TANGENT As Double = 0.000000000001

' Находит единственное направление ядра слабых уравнений. Реакции и lambda масштабируются по нормам столбцов.
Friend Function TryTangent(ByRef jacobian() As Double, ByVal weakCount As Long, ByVal fieldCount As Long, _
        ByRef heading() As Double, ByRef orientation As Double) As Boolean
    Dim variables As Long, i As Long, j As Long, square As Double, length As Double, typical As Double
    Dim equations() As Double, tangent() As Double, scales() As Double, space As New CCoupledNullSpace
    variables = UBound(jacobian, 2)
    ReDim equations(1 To weakCount, 1 To variables), scales(1 To variables), heading(1 To fieldCount)
    For j = 1 To variables
        square = 0#
        For i = 1 To weakCount: square = square + jacobian(i, j) ^ 2: Next i
        If square <= 0# Then Exit Function
        scales(j) = Sqr(square)
        If j <= fieldCount Then typical = typical + square
    Next j
    typical = Sqr(typical / fieldCount)
    For j = 1 To variables
        If j <= fieldCount Then scales(j) = 1# Else scales(j) = typical / scales(j)
        For i = 1 To weakCount: equations(i, j) = jacobian(i, j) * scales(j): Next i
    Next j
    If Not space.Prepare(equations, variables, weakCount) Then Exit Function
    space.CopyNullBasis tangent
    For j = 1 To fieldCount: length = length + tangent(1, j) ^ 2: Next j
    length = Sqr(length)
    If length <= 0# Or Abs(tangent(1, variables)) <= MIN_LOAD_TANGENT Then Exit Function
    orientation = -Sgn(tangent(1, variables))
    For j = 1 To fieldCount: heading(j) = tangent(1, j) / length: Next j
    TryTangent = True
End Function

' Находит сопряжённые веса единичного отклика по lambda и нулевого отклика по реакциям.
' Если плоскость выходит из конуса, добавляет поправку из ядра этих равенств.
Friend Function TryNormal(ByRef jacobian() As Double, ByRef bands() As Double, ByRef weights() As Double, _
        ByRef heading() As Double, ByVal orientation As Double, ByVal budget As CCoupledWallBudget, _
        ByRef weightedDual() As Double, ByRef normal() As Double) As Boolean
    Dim fieldCount As Long, rows As Long, support As Long, i As Long, j As Long, k As Long
    Dim constraints() As Double, rhs() As Double, minimum() As Double, transverse() As Double, image() As Double
    Dim outOfAxis() As Double, space As New CCoupledNullSpace
    Dim along As Double, multiplier As Double, bound As Double, square As Double
    fieldCount = UBound(heading): rows = UBound(bands): support = UBound(jacobian, 2) - fieldCount
    ReDim constraints(1 To support, 1 To rows), rhs(1 To support), transverse(1 To fieldCount, 1 To rows)
    ReDim image(1 To rows), outOfAxis(1 To fieldCount), normal(1 To fieldCount)
    rhs(support) = 1#
    For k = 1 To rows
        multiplier = weights(k) / bands(k)
        For j = 1 To support: constraints(j, k) = jacobian(k, fieldCount + j) * multiplier: Next j
        For i = 1 To fieldCount
            transverse(i, k) = orientation * jacobian(k, i) * multiplier
            image(k) = image(k) + heading(i) * transverse(i, k)
        Next i
    Next k
    If Not space.Prepare(constraints, rows, support) Then Exit Function
    space.SolveTranspose rhs, minimum
    For k = 1 To rows
        along = along + image(k) * minimum(k)
        For i = 1 To fieldCount
            normal(i) = normal(i) + transverse(i, k) * minimum(k)
            transverse(i, k) = transverse(i, k) - heading(i) * image(k)
        Next i
    Next k
    If along <= 0# Then Exit Function
    bound = (CONE_CLEARANCE * along) ^ 2 ' При 45 градусах поперечная норма не превосходит продольной проекции.
    For i = 1 To fieldCount
        outOfAxis(i) = normal(i) - heading(i) * along
        square = square + outOfAxis(i) ^ 2
    Next i
    If square > bound Then
        If Not FitInsideCone(space, transverse, outOfAxis, bound, budget, minimum) Then Exit Function
        ' Повторно измеряет и продольную часть. В точном ядре выбранных равенств она постоянна.
        along = 0#
        For k = 1 To rows: along = along + image(k) * minimum(k): Next k
        For i = 1 To fieldCount
            normal(i) = 0#
            For k = 1 To rows: normal(i) = normal(i) + transverse(i, k) * minimum(k): Next k
            normal(i) = normal(i) + heading(i) * along
        Next i
    End If
    square = 0#: along = 0#
    For i = 1 To fieldCount: square = square + normal(i) ^ 2: along = along + heading(i) * normal(i): Next i
    If square <= 0# Or along < Sqr(0.5 * square) Then Exit Function
    ReDim weightedDual(1 To rows)
    For k = 1 To rows: weightedDual(k) = minimum(k) * weights(k): Next k
    TryNormal = True
End Function

' Ограничивает поперечную норму регуляризованным QR. Из допустимых проб сохраняет наибольшую регуляризацию.
Private Function FitInsideCone(ByVal space As CCoupledNullSpace, ByRef transverse() As Double, ByRef phaseBase() As Double, _
        ByVal bound As Double, ByVal budget As CCoupledWallBudget, ByRef minimum() As Double) As Boolean
    Const LOG_STRIDE As Double = 16#
    Dim fieldCount As Long, variables As Long, rows As Long, equations As Long, i As Long, j As Long, k As Long
    Dim kernel() As Double, matrix() As Double, residual() As Double, trial() As Double
    Dim factor As New CCoupledHybridFactorization, matrixScale As Double, derivative As Double
    Dim low As Double, high As Double, penalty As Double, attempt As Long
    fieldCount = UBound(transverse, 1): rows = UBound(transverse, 2): variables = space.Count
    equations = CLng(GeomMax(fieldCount, variables)) ' При неполном ранге добавляет нулевые строки только для QR.
    space.CopyNullBasis kernel
    ReDim matrix(1 To variables, 1 To equations), residual(1 To equations)
    For i = 1 To fieldCount
        For j = 1 To variables
            For k = 1 To rows: matrix(j, i) = matrix(j, i) + transverse(i, k) * kernel(j, k): Next k
            matrixScale = GeomMax(matrixScale, Abs(matrix(j, i)))
        Next j
    Next i
    If matrixScale <= 0# Then Exit Function
    For i = 1 To fieldCount
        residual(i) = phaseBase(i) / matrixScale
        For j = 1 To variables: matrix(j, i) = matrix(j, i) / matrixScale: Next j
    Next i
    bound = bound / matrixScale ^ 2
    factor.Factor matrix, residual, variables, pivotColumns:=True, equationCount:=equations
    high = 1#
    For attempt = 1 To 15
        If Not budget Is Nothing Then budget.RequireAvailable
        If Not factor.TryDampedStep(high, trial, derivative) Then Exit Function
        If TransverseSquare(matrix, residual, trial, fieldCount) <= bound Then Exit For
        high = high / LOG_STRIDE
    Next attempt
    If attempt > 15 Then Exit Function
    low = high: high = high * LOG_STRIDE
    For attempt = 1 To 11
        If Not budget Is Nothing Then budget.RequireAvailable
        penalty = Sqr(low * high)
        If Not factor.TryDampedStep(penalty, trial, derivative) Then Exit Function
        If TransverseSquare(matrix, residual, trial, fieldCount) <= bound Then
            low = penalty
        Else
            high = penalty
        End If
    Next attempt
    If Not factor.TryDampedStep(low, trial, derivative) Then Exit Function
    For k = 1 To rows
        For j = 1 To variables: minimum(k) = minimum(k) + kernel(j, k) * trial(j): Next j
    Next k
    FitInsideCone = True
End Function

' Измеряет фактическую поперечную норму в QR-координатах без добавочных строк регуляризации.
Private Function TransverseSquare(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef trial() As Double, ByVal fieldCount As Long) As Double
    Dim i As Long, j As Long, value As Double
    For i = 1 To fieldCount
        value = residual(i)
        For j = 1 To UBound(trial): value = value + matrix(j, i) * trial(j): Next j
        TransverseSquare = TransverseSquare + value ^ 2
    Next i
End Function
