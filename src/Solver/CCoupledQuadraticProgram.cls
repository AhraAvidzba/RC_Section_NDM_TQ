VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledQuadraticProgram"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Решает min 0,5*x'*H*x + c'*x при A*x <= b методом внутренних точек.
' Первым индексом матриц служит переменная. Для двух направлений Ньютона сохраняется один LU.
Private Const NUMERICAL_TOLERANCE As Double = 0.00000005
Private Const INTERIOR_FRACTION As Double = 0.995
Private Const MAX_ITERATIONS As Long = 38
Private mIterations As Long, mPrimalError As Double, mDualError As Double, mComplementarity As Double
Private mAugmented As Boolean, mFastNormal As Boolean
Private mPairs As Long, mCholesky() As Double

Friend Function TrySolve(ByRef hessian() As Double, ByRef objective() As Double, ByRef inequalities() As Double, _
        ByRef limits() As Double, ByVal budget As CCoupledWallBudget, ByRef answer() As Double, ByRef multipliers() As Double, _
        Optional ByVal fastNormal As Boolean = False, Optional ByVal startAugmented As Boolean = False, _
        Optional ByVal directionTolerance As Double = NUMERICAL_TOLERANCE) As Boolean
    Dim variables As Long, rows As Long, i As Long, order As Long
    variables = UBound(objective): rows = UBound(limits)
    If variables <= 0 Or rows <= 0 Then Exit Function
    If UBound(inequalities, 1) <> variables Or UBound(inequalities, 2) <> rows Then Exit Function
    Dim point() As Double, slack() As Double, dual() As Double, primalError() As Double, dualError() As Double
    Dim dx() As Double, ds() As Double, dz() As Double, second() As Double, cross() As Double
    Dim matrix() As Double, scales() As Double, merit As Double, meanAffine As Double, central As Double
    Dim primalStep As Double, dualStep As Double, scaleP As Double, scaleD As Double
    Dim factored As Boolean
    ReDim point(1 To variables), slack(1 To rows), dual(1 To rows), cross(1 To rows)
    For i = 1 To rows: slack(i) = GeomMax(1#, limits(i)): dual(i) = 1# / slack(i): Next i
    Dim factor As New CCoupledLinearSystem
    scaleP = GeomMax(1#, LargestAbsolute(limits)): scaleD = GeomMax(1#, LargestAbsolute(objective))
    mAugmented = startAugmented: mFastNormal = fastNormal: mPairs = 0
    If mFastNormal Then mPairs = CountEpigraphPairs(inequalities)
    For order = 0 To MAX_ITERATIONS
        If budget.IsExpired Then Exit Function
        mIterations = order
        Residuals hessian, objective, inequalities, limits, point, slack, dual, primalError, dualError
        mPrimalError = LargestAbsolute(primalError) / scaleP
        mDualError = LargestAbsolute(dualError) / scaleD
        merit = MeanProduct(slack, dual): mComplementarity = merit
        If GeomMax(mPrimalError, GeomMax(mDualError, merit)) <= NUMERICAL_TOLERANCE Then
            answer = point: multipliers = dual: TrySolve = True: Exit Function
        End If
        ' Дополнительный порог действует только для направления. Нелинейную проверку выполняет владелец.
        If order >= 10 Then
            If GeomMax(mPrimalError, GeomMax(mDualError, merit)) <= directionTolerance Then
                answer = point: multipliers = dual: TrySolve = True: Exit Function
            End If
        End If
        If Not mAugmented Then
            If Not ScaleNewtonMatrix(hessian, inequalities, slack, dual, matrix, scales) Then Exit Function
            If mFastNormal Then
                factored = FactorPositive(matrix)
            Else
                factored = factor.Factor(matrix, variables)
            End If
            mAugmented = Not factored
        End If
        If mAugmented Then
            ScaleAugmentedMatrix hessian, inequalities, slack, dual, matrix, scales
            If Not factor.Factor(matrix, variables + rows) Then Exit Function
        End If
        ReDim cross(1 To rows)
        If Not Direction(factor, scales, inequalities, slack, dual, primalError, dualError, cross, 0#, dx, ds, dz) Then Exit Function
        primalStep = AvailableStep(slack, ds, 1#): dualStep = AvailableStep(dual, dz, 1#)
        meanAffine = 0#
        For i = 1 To rows
            meanAffine = meanAffine + (slack(i) + primalStep * ds(i)) * (dual(i) + dualStep * dz(i))
            cross(i) = ds(i) * dz(i)
        Next i
        meanAffine = GeomMax(0#, meanAffine / rows)
        central = merit * GeomMin(1#, (meanAffine / merit) ^ 3)
        If Not Direction(factor, scales, inequalities, slack, dual, primalError, dualError, cross, central, dx, ds, dz) Then Exit Function
        primalStep = AvailableStep(slack, ds, INTERIOR_FRACTION): dualStep = AvailableStep(dual, dz, INTERIOR_FRACTION)
        For i = 1 To variables: point(i) = point(i) + primalStep * dx(i): Next i
        For i = 1 To rows
            slack(i) = slack(i) + primalStep * ds(i): dual(i) = dual(i) + dualStep * dz(i)
        Next i
    Next order
End Function

' Проверяет структуру пар строк эпиграфа. Любая другая структура оставляет общий оператор.
Private Function CountEpigraphPairs(ByRef a() As Double) As Long
    Dim rows As Long, count As Long, last As Long, i As Long, row As Long
    rows = UBound(a, 2): last = UBound(a, 1)
    If rows < 4 Or rows Mod 2 <> 0 Or last < 2 Then Exit Function
    count = (rows - 2) \ 2
    For row = 1 To count
        If a(last, row) <> -1# Or a(last, row + count) <> -1# Then Exit Function
        For i = 1 To last - 1
            If a(i, row) <> -a(i, row + count) Then Exit Function
        Next i
    Next row
    CountEpigraphPairs = count
End Function

' Факторизует положительную нормальную матрицу после уравнивания её диагоналей.
' При малом ведущем квадрате применяется тот же резерв полной системы.
Private Function FactorPositive(ByRef matrix() As Double) As Boolean
    Dim i As Long, j As Long, k As Long, count As Long, pivot As Double, value As Double, inverse As Double
    count = UBound(matrix, 1): mCholesky = matrix
    For i = 1 To count
        pivot = mCholesky(i, i)
        For k = 1 To i - 1: pivot = pivot - mCholesky(k, i) ^ 2: Next k
        If pivot <= 0.000000000001 Then Exit Function
        mCholesky(i, i) = Sqr(pivot): inverse = 1# / mCholesky(i, i)
        For j = i + 1 To count
            value = mCholesky(i, j)
            For k = 1 To i - 1: value = value - mCholesky(k, i) * mCholesky(k, j): Next k
            mCholesky(i, j) = value * inverse
        Next j
    Next i
    FactorPositive = True
End Function

Private Sub SolvePositive(ByRef rhs() As Double)
    Dim i As Long, j As Long, value As Double
    For i = 1 To UBound(rhs)
        value = rhs(i)
        For j = 1 To i - 1: value = value - mCholesky(j, i) * rhs(j): Next j
        rhs(i) = value / mCholesky(i, i)
    Next i
    For i = UBound(rhs) To 1 Step -1
        value = rhs(i)
        For j = i + 1 To UBound(rhs): value = value - mCholesky(i, j) * rhs(j): Next j
        rhs(i) = value / mCholesky(i, i)
    Next i
End Sub

' При потере ранга нормальной матрицы решает исходную систему по переменным и двойственным поправкам.
Private Sub ScaleAugmentedMatrix(ByRef hessian() As Double, ByRef a() As Double, ByRef slack() As Double, _
        ByRef dual() As Double, ByRef matrix() As Double, ByRef scales() As Double)
    Dim i As Long, j As Long, n As Long, m As Long, size As Long, largest As Double, element As Double
    n = UBound(hessian, 1): m = UBound(slack): size = n + m
    ReDim matrix(1 To size, 1 To size), scales(1 To size)
    For i = 1 To n
        For j = 1 To n: matrix(j, i) = hessian(j, i): Next j
    Next i
    For j = 1 To m
        For i = 1 To n
            matrix(i, n + j) = a(i, j): matrix(n + j, i) = a(i, j)
        Next i
        matrix(n + j, n + j) = -slack(j) / dual(j)
    Next j
    For i = 1 To size
        largest = 0.0000000000000001
        For j = 1 To size: largest = GeomMax(largest, Abs(matrix(j, i))): Next j
        scales(i) = 1# / Sqr(largest)
    Next i
    For i = 1 To size
        For j = 1 To i
            element = matrix(j, i) * scales(i) * scales(j)
            matrix(j, i) = element: matrix(i, j) = element
        Next j
    Next i
End Sub

Private Function Direction(ByVal factor As CCoupledLinearSystem, ByRef scales() As Double, ByRef a() As Double, _
        ByRef slack() As Double, ByRef dual() As Double, ByRef primalError() As Double, ByRef dualError() As Double, _
        ByRef cross() As Double, ByVal central As Double, ByRef dx() As Double, ByRef ds() As Double, ByRef dz() As Double) As Boolean
    If Not mAugmented Then
        Direction = SolveDirection(factor, scales, a, slack, dual, primalError, dualError, cross, central, dx, ds, dz)
        Exit Function
    End If
    Dim n As Long, m As Long, i As Long, row As Long, rhs() As Double, along As Double
    n = UBound(dualError): m = UBound(slack)
    ReDim rhs(1 To n + m), dx(1 To n), ds(1 To m), dz(1 To m)
    For i = 1 To n: rhs(i) = -dualError(i) * scales(i): Next i
    For row = 1 To m
        rhs(n + row) = (slack(row) + (cross(row) - central) / dual(row) - primalError(row)) * scales(n + row)
    Next row
    If Not factor.SolveFactored(rhs) Then Exit Function
    For i = 1 To n: dx(i) = rhs(i) * scales(i): Next i
    For row = 1 To m
        along = 0#
        For i = 1 To n: along = along + a(i, row) * dx(i): Next i
        ds(row) = -primalError(row) - along: dz(row) = rhs(n + row) * scales(n + row)
    Next row
    Direction = True
End Function

Private Sub Residuals(ByRef hessian() As Double, ByRef objective() As Double, ByRef inequalities() As Double, _
        ByRef limits() As Double, ByRef point() As Double, ByRef slack() As Double, ByRef dual() As Double, _
        ByRef primalError() As Double, ByRef dualError() As Double)
    Dim i As Long, j As Long, row As Long, variables As Long
    variables = UBound(point): dualError = objective
    For i = 1 To variables
        For j = 1 To variables: dualError(i) = dualError(i) + hessian(i, j) * point(j): Next j
    Next i
    ReDim primalError(1 To UBound(slack))
    For row = 1 To UBound(slack)
        primalError(row) = slack(row) - limits(row)
        For i = 1 To variables
            primalError(row) = primalError(row) + inequalities(i, row) * point(i)
            dualError(i) = dualError(i) + inequalities(i, row) * dual(row)
        Next i
    Next row
End Sub

' Исключает диагональные блоки запасов и множителей, уравнивая диагонали системы.
Private Function ScaleNewtonMatrix(ByRef hessian() As Double, ByRef a() As Double, ByRef slack() As Double, _
        ByRef dual() As Double, ByRef matrix() As Double, ByRef scales() As Double) As Boolean
    Dim i As Long, j As Long, row As Long, variables As Long, weight As Double, value As Double
    Dim plus As Double, minus As Double
    variables = UBound(hessian, 1): matrix = hessian
    For row = 1 To mPairs
        If GeomMin(slack(row), dual(row)) <= 0# Or GeomMin(slack(row + mPairs), dual(row + mPairs)) <= 0# Then Exit Function
        plus = dual(row) / slack(row): minus = dual(row + mPairs) / slack(row + mPairs)
        weight = plus + minus
        For i = 1 To variables - 1
            If a(i, row) <> 0# Then
                value = weight * a(i, row)
                For j = 1 To i: matrix(j, i) = matrix(j, i) + value * a(j, row): Next j
                matrix(i, variables) = matrix(i, variables) + (minus - plus) * a(i, row)
            End If
        Next i
        matrix(variables, variables) = matrix(variables, variables) + weight
    Next row
    For row = 2 * mPairs + 1 To UBound(slack)
        If GeomMin(slack(row), dual(row)) <= 0# Then Exit Function
        weight = dual(row) / slack(row)
        For i = 1 To variables
            If a(i, row) <> 0# Then
                value = weight * a(i, row)
                For j = 1 To i: matrix(j, i) = matrix(j, i) + value * a(j, row): Next j
            End If
        Next i
    Next row
    ReDim scales(1 To variables)
    For i = 1 To variables
        If matrix(i, i) <= 0# Then Exit Function
        scales(i) = 1# / Sqr(matrix(i, i))
    Next i
    For i = 1 To variables
        For j = 1 To i
            value = scales(j) * matrix(j, i) * scales(i)
            matrix(j, i) = value: matrix(i, j) = value
        Next j
    Next i
    ScaleNewtonMatrix = True
End Function

Private Function SolveDirection(ByVal factor As CCoupledLinearSystem, ByRef scales() As Double, ByRef a() As Double, _
        ByRef slack() As Double, ByRef dual() As Double, ByRef primalError() As Double, ByRef dualError() As Double, _
        ByRef cross() As Double, ByVal central As Double, ByRef dx() As Double, ByRef ds() As Double, ByRef dz() As Double) As Boolean
    Dim i As Long, row As Long, variables As Long, rows As Long, choice As Double, along As Double
    Dim reduced() As Double
    variables = UBound(scales): rows = UBound(slack)
    ReDim dx(1 To variables), ds(1 To rows), dz(1 To rows), reduced(1 To rows)
    For i = 1 To variables: dx(i) = -dualError(i): Next i
    For row = 1 To rows
        reduced(row) = slack(row) * dual(row) + cross(row) - central - dual(row) * primalError(row)
        choice = reduced(row) / slack(row)
        For i = 1 To variables: dx(i) = dx(i) + a(i, row) * choice: Next i
    Next row
    For i = 1 To variables: dx(i) = dx(i) * scales(i): Next i
    If mFastNormal Then
        SolvePositive dx
    Else
        If Not factor.SolveFactored(dx) Then Exit Function
    End If
    For i = 1 To variables: dx(i) = dx(i) * scales(i): Next i
    For row = 1 To rows
        along = 0#
        For i = 1 To variables: along = along + a(i, row) * dx(i): Next i
        ds(row) = -primalError(row) - along
        dz(row) = (dual(row) * along - reduced(row)) / slack(row)
    Next row
    SolveDirection = True
End Function

Private Function AvailableStep(ByRef point() As Double, ByRef change() As Double, ByVal fraction As Double) As Double
    Dim i As Long, length As Double: length = 1#
    For i = 1 To UBound(point)
        If change(i) < 0# Then length = GeomMin(length, -fraction * point(i) / change(i))
    Next i
    AvailableStep = length
End Function

Private Function MeanProduct(ByRef first() As Double, ByRef second() As Double) As Double
    Dim i As Long, total As Double
    For i = 1 To UBound(first): total = total + first(i) * second(i): Next i
    MeanProduct = total / UBound(first)
End Function

Private Function LargestAbsolute(ByRef values() As Double) As Double
    Dim i As Long
    For i = 1 To UBound(values): LargestAbsolute = GeomMax(LargestAbsolute, Abs(values(i))): Next i
End Function

Friend Property Get Iterations() As Long
    Iterations = mIterations
End Property

Friend Property Get ErrorUse() As Double
    ErrorUse = GeomMax(mPrimalError, GeomMax(mDualError, mComplementarity))
End Property

Friend Property Get UsedAugmentedSystem() As Boolean
    UsedAugmentedSystem = mAugmented
End Property
