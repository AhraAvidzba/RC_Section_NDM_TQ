VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledBoundedTrust"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Масштабирует подзадачу по расстоянию до границы и оставляет пробу внутри допустимого окна.
Private Const INTERIOR As Double = 0.99999999999999
Private Const MINIMUM_WALL_DISTANCE As Double = 0.00000000000001
Private mReads As Long, mMatrices As Long, mHits As Long
Private mInitialCost As Double, mBestCost As Double

' Считает поправки в одном доверительном радиусе на каждом неизменном поле.
Friend Function TrySolve(ByVal equations As ICoupledEquationSystem, ByVal acceptance As ICoupledEquationAcceptance, _
        ByRef initial() As Double, ByVal maximumReads As Long, ByVal budget As CCoupledWallBudget, _
        ByRef solution() As Double) As Boolean
    Dim x() As Double, f() As Double, jacobian() As Double, trial() As Double, candidate() As Double, unused() As Double
    Dim columns As Long, rows As Long, i As Long, penalty As Double, radius As Double, length As Double, nextRadius As Double
    Dim gradient() As Double, wallScale() As Double, diagonal() As Double, augmented() As Double, augmentedResidual() As Double
    Dim stepHat() As Double, move() As Double, predicted As Double, actual As Double, cost As Double, nextCost As Double, ratio As Double
    Dim iterations As Long, changed As Boolean, ready As Boolean
    x = initial: columns = UBound(x): mReads = 1: mMatrices = 0: mHits = 0
    If Not equations.TryEvaluate(x, False, f, unused) Then Exit Function
    rows = UBound(f)
    mInitialCost = 0.5 * Inner(f, f): mBestCost = mInitialCost: cost = mInitialCost
    If acceptance.IsConverged(x) Then solution = x: TrySolve = True: Exit Function
    Dim factor As New CCoupledHybridFactorization
    radius = Sqr(2#) ' Длины прогнозов поля и нагрузки нормированы на их собственные полуширины.
    changed = True
    Do While mReads < maximumReads And Not budget.IsExpired
        If changed Then
            If Not equations.TryEvaluate(x, True, f, jacobian) Then Exit Do
            mMatrices = mMatrices + 1
            BuildModel x, f, jacobian, gradient, wallScale, diagonal, augmented, augmentedResidual
            factor.Factor augmented, augmentedResidual, columns, True, rows + columns
        End If
        If Not factor.TryLeastSquaresRadius(radius, penalty, stepHat, iterations) Then Exit Do
        ToActual stepHat, wallScale, move
        Dim boundaryFraction As Double: boundaryFraction = FirstWall(x, move)
        If boundaryFraction < 1# Then
            mHits = mHits + 1
            For i = 1 To columns: stepHat(i) = 0.995 * boundaryFraction * stepHat(i): Next i
            ToActual stepHat, wallScale, move
        End If
        predicted = -Quadratic(augmented, gradient, stepHat)
        length = Sqr(Inner(stepHat, stepHat))
        If predicted <= 0# Or length <= 0.0000000001 Then Exit Do
        trial = x
        For i = 1 To columns: trial(i) = GeomMax(-INTERIOR, GeomMin(INTERIOR, x(i) + move(i))): Next i
        mReads = mReads + 1
        ready = equations.TryEvaluate(trial, False, candidate, unused)
        ratio = 0#: changed = False
        If ready Then
            nextCost = 0.5 * Inner(candidate, candidate): actual = cost - nextCost
            If acceptance.IsConverged(trial) Then
                solution = trial: mBestCost = GeomMin(mBestCost, nextCost): TrySolve = True: Exit Function
            End If
            ratio = actual / predicted
            If actual > 0# Then
                x = trial: f = candidate: cost = nextCost: mBestCost = cost: changed = True
            End If
        End If
        nextRadius = radius
        If ratio < 0.25 Then
            nextRadius = 0.25 * length
        ElseIf ratio > 0.75 And length > 0.95 * radius Then
            nextRadius = 2# * radius
        End If
        If nextRadius <= 0.000000001 Then Exit Do
        penalty = penalty * (radius / nextRadius): radius = nextRadius
    Loop
    solution = x
End Function

' Собирает расширенный QR-оператор с диагональным членом, возникающим у границ.
Private Sub BuildModel(ByRef x() As Double, ByRef f() As Double, ByRef jac() As Double, ByRef gradient() As Double, _
        ByRef wallScale() As Double, ByRef diagonal() As Double, ByRef matrix() As Double, ByRef residual() As Double)
    Dim n As Long, m As Long, i As Long, j As Long, direction As Double, spacing As Double
    n = UBound(x): m = UBound(f)
    ReDim gradient(1 To n), wallScale(1 To n), diagonal(1 To n)
    ReDim matrix(1 To n, 1 To m + n), residual(1 To m + n)
    For j = 1 To m: residual(j) = f(j): Next j
    For i = 1 To n
        direction = 0#
        For j = 1 To m: direction = direction + jac(i, j) * f(j): Next j
        spacing = 1#
        If direction > 0# Then spacing = 1# + x(i)
        If direction < 0# Then spacing = 1# - x(i)
        diagonal(i) = Sqr(Abs(direction))
        wallScale(i) = Sqr(GeomMax(MINIMUM_WALL_DISTANCE, spacing))
        gradient(i) = direction * wallScale(i)
        For j = 1 To m: matrix(i, j) = jac(i, j) * wallScale(i): Next j
        matrix(i, m + i) = diagonal(i)
    Next i
End Sub

' Возвращает допустимую длину прямолинейного шага до ближайшей границы.
Private Function FirstWall(ByRef x() As Double, ByRef direction() As Double) As Double
    Dim i As Long, candidate As Double
    FirstWall = 1E+50
    For i = 1 To UBound(x)
        If direction(i) <> 0# Then
            candidate = (Sgn(direction(i)) - x(i)) / direction(i)
            FirstWall = GeomMin(FirstWall, GeomMax(0#, candidate))
        End If
    Next i
End Function

' Вычисляет приращение квадратичной модели с учётом диагонального члена.
Private Function Quadratic(ByRef matrix() As Double, ByRef gradient() As Double, ByRef direction() As Double) As Double
    Dim i As Long, row As Long, product As Double
    Quadratic = Inner(gradient, direction)
    For row = 1 To UBound(matrix, 2)
        product = 0#
        For i = 1 To UBound(direction): product = product + matrix(i, row) * direction(i): Next i
        Quadratic = Quadratic + 0.5 * product * product
    Next row
End Function

' Возвращает скалярное произведение координат одной доверительной системы.
Private Function Inner(ByRef first() As Double, ByRef second() As Double) As Double
    Dim i As Long
    For i = 1 To UBound(first): Inner = Inner + first(i) * second(i): Next i
End Function

' Переводит шаг из эллипсоидальных координат в нормированные координаты поля и нагрузки.
Private Sub ToActual(ByRef normalized() As Double, ByRef stepScale() As Double, ByRef actual() As Double)
    Dim i As Long: ReDim actual(1 To UBound(normalized))
    For i = 1 To UBound(normalized): actual(i) = normalized(i) * stepScale(i): Next i
End Sub

' Сохраняет численные показатели для сопоставления двух способов построения поправки.
Friend Property Get Details() As String
    Details = "проб " & CStr(mReads) & "; касательных " & CStr(mMatrices) & _
        "; границ " & CStr(mHits) & _
        "; цель " & CStr(mInitialCost) & " -> " & CStr(mBestCost)
End Property
