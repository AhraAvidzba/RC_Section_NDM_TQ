VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledBoundedMinimax"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Минимизирует наибольшую невязку в подвижной доверительной области и неподвижных границах прогноза.
Private Const BOX_EDGE As Double = 0.999999999
Private mReads As Long, mMatrices As Long, mAccepted As Long
Private mStart As Double, mBest As Double

' Решает линейную подзадачу с односторонними границами уже при построении каждой поправки.
' Состояние материала проверяется только исходным оператором принятия.
Friend Function TrySolve(ByVal equations As ICoupledEquationSystem, ByVal acceptance As ICoupledEquationAcceptance, _
        ByRef initial() As Double, ByVal maximumReads As Long, ByVal budget As CCoupledWallBudget, _
        ByRef solution() As Double) As Boolean
    Dim x() As Double, residual() As Double, matrix() As Double, trial() As Double, nextResidual() As Double, unused() As Double
    Dim n As Long, i As Long, active As Long, widths() As Double, planes() As Double, bounds() As Double
    Dim movement() As Double, radius As Double, best As Double, measured As Double, predicted As Double, quality As Double
    Dim lp As New CCoupledMinimaxStep, changed As Boolean
    x = initial: n = UBound(x)
    mReads = 1: mMatrices = 0: mAccepted = 0
    If Not equations.TryEvaluate(x, False, residual, unused) Then Exit Function
    best = Maximum(residual): mStart = best: mBest = best
    If acceptance.IsConverged(x) Then solution = x: TrySolve = True: Exit Function
    ReDim widths(1 To n)
    radius = 0.5: changed = True
    Do While mReads < maximumReads And Not budget.IsExpired
        If changed Then
            If Not equations.TryEvaluate(x, True, residual, matrix) Then Exit Do
            mMatrices = mMatrices + 1
        End If
        active = 0
        ReDim planes(1 To n, 1 To 2 * n), bounds(1 To 2 * n)
        For i = 1 To n: widths(i) = radius: Next i
        For i = 1 To n
            If BOX_EDGE - x(i) < radius Then
                active = active + 1: planes(i, active) = 1#: bounds(active) = GeomMax(0#, BOX_EDGE - x(i))
            End If
            If BOX_EDGE + x(i) < radius Then
                active = active + 1: planes(i, active) = -1#: bounds(active) = GeomMax(0#, BOX_EDGE + x(i))
            End If
        Next i
        If Not lp.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, active, movement, predicted) Then Exit Do
        If best - predicted <= 0.00000000001 Then Exit Do
        trial = x
        For i = 1 To n: trial(i) = x(i) + movement(i): Next i
        mReads = mReads + 1: quality = 0#: changed = False
        If equations.TryEvaluate(trial, False, nextResidual, unused) Then
            measured = Maximum(nextResidual)
            If acceptance.IsConverged(trial) Then
                solution = trial: mBest = GeomMin(mBest, measured): TrySolve = True: Exit Function
            End If
            quality = (best - measured) / (best - predicted)
            If measured < best Then
                x = trial: residual = nextResidual: best = measured: mBest = best
                changed = True: mAccepted = mAccepted + 1
            End If
        End If
        If quality < 0.2 Then
            radius = 0.3 * radius
        ElseIf quality > 0.7 Then
            radius = GeomMin(1#, 1.8 * radius)
        End If
        If radius < 0.0000001 Then Exit Do
    Loop
    solution = x
End Function

' Измеряет норму L-infinity по исходным линейным строкам поправки.
Private Function Maximum(ByRef values() As Double) As Double
    Dim i As Long
    For i = 1 To UBound(values): Maximum = GeomMax(Maximum, Abs(values(i))): Next i
End Function

' Сохраняет наблюдаемые затраты и снижение целевой невязки.
Friend Property Get Details() As String
    Details = "проб " & CStr(mReads) & "; касательных " & CStr(mMatrices) & _
        "; принятых поправок " & CStr(mAccepted) & "; максимум " & CStr(mStart) & " -> " & CStr(mBest)
End Property
