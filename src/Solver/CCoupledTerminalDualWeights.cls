VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledTerminalDualWeights"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ====================================================================
' Подбор сопряжённых весов для оценки нагрузки в окрестности материальной границы.
' Равновесие проверяется отдельно с непрерывной оценкой нелинейного отклика.
' ====================================================================

Private mRows As Long, mFields As Long, mFree As Long
Private mOrigin() As Double, mChart() As Double
Private mDesign() As Double, mBase() As Double, mShift() As Double, mGram() As Double
Private mPosition() As Double, mInitialPosition() As Double

' Устраняет свободные реакции и нормирует физические колонки ортогональным QR.
' Матрица поля уже умножена на радиус, центр включает перенос центра шара.
Friend Function Initialize(ByRef field() As Double, ByRef linear() As Double, ByRef width() As Double, _
        ByRef center() As Double, ByVal direction As Long) As Boolean
    mRows = UBound(width): mFields = UBound(field, 1)
    Dim target() As Double
    ReDim target(1 To UBound(linear, 1)): target(1) = direction
    Dim space As New CCoupledNullSpace, normSpace As New CCoupledNullSpace
    Dim original() As Double, normalizer() As Double, unscaled() As Double
    Dim i As Long, j As Long, k As Long, row As Long, value As Double, total As Long
    If Not space.Prepare(linear, mRows, UBound(linear, 1)) Then Exit Function
    space.SolveTranspose target, mOrigin
    space.CopyNullBasis original
    mFree = space.Count: total = mRows + mFields
    ReDim unscaled(1 To mFree, 1 To total), mBase(1 To total)
    For i = 1 To mRows
        mBase(i) = width(i) * mOrigin(i)
        For j = 1 To mFree: unscaled(j, i) = width(i) * original(j, i): Next j
    Next i
    For i = 1 To mFields
        row = mRows + i
        For k = 1 To mRows
            mBase(row) = mBase(row) + field(i, k) * mOrigin(k)
            For j = 1 To mFree: unscaled(j, row) = unscaled(j, row) + field(i, k) * original(j, k): Next j
        Next k
    Next i
    If Not normSpace.Prepare(unscaled, total, mFree) Then Exit Function
    normSpace.CopyWhiteningTransform normalizer
    ReDim mChart(1 To mFree, 1 To mRows), mDesign(1 To mFree, 1 To total)
    ReDim mShift(1 To mFree), mGram(1 To mFree, 1 To mFree), mPosition(1 To mFree)
    For j = 1 To mFree
        For i = 1 To mRows
            value = 0#
            For k = 1 To mFree: value = value + original(k, i) * normalizer(j, k): Next k
            mChart(j, i) = value
            mShift(j) = mShift(j) + center(i) * value
        Next i
        For i = 1 To total
            value = 0#
            For k = 1 To mFree: value = value + unscaled(k, i) * normalizer(j, k): Next k
            mDesign(j, i) = value
            mPosition(j) = mPosition(j) - value * mBase(i)
        Next i
    Next j
    For i = mRows + 1 To total
        For j = 1 To mFree
            value = mDesign(j, i)
            For k = j To mFree: mGram(k, j) = mGram(k, j) + value * mDesign(k, i): Next k
        Next j
    Next i
    mInitialPosition = mPosition
    Initialize = True
End Function

' Меняет знак линейной цели, сохраняя базис ядра, его нормировку и центр области.
' Сопряжённые веса каждой стороны оптимизируются заново из исходной точки этой стороны.
Friend Sub UseOppositeDirection()
    Dim i As Long
    For i = 1 To mRows: mOrigin(i) = -mOrigin(i): Next i
    For i = 1 To mRows + mFields: mBase(i) = -mBase(i): Next i
    For i = 1 To mFree: mInitialPosition(i) = -mInitialPosition(i): Next i
    mPosition = mInitialPosition
End Sub

' Минимизирует гладкую функцию. Проверяемая оценка строится из найденных весов без сглаживания.
Friend Sub Fit(Optional ByVal maximumSeconds As Double = 60#)
    Dim level As Variant, smoothing As Double, pass As Long, fraction As Long, i As Long
    Dim hessian() As Double, gradient() As Double, correction() As Double, trial() As Double
    Dim prior As Double, nextValue As Double, slope As Double, fractionScale As Double, maximum As Double
    Dim started As Double, elapsed As Double: started = Timer
    Dim solver As New CCoupledLinearSystem
    ReDim trial(1 To mFree)
    For Each level In Array(0.02, 0.005, 0.001, 0.0002, 0.00005)
        smoothing = CDbl(level)
        For pass = 1 To 48
            elapsed = Timer - started
            If elapsed < 0# Then elapsed = elapsed + 86400#
            If elapsed >= maximumSeconds Then Exit Sub
            prior = Objective(mPosition, smoothing, True, gradient, hessian)
            correction = gradient: maximum = 0#
            For i = 1 To mFree
                maximum = GeomMax(maximum, Abs(gradient(i)))
                correction(i) = -correction(i)
                hessian(i, i) = hessian(i, i) + 0.0000001 ' Регуляризация только системы Ньютона.
            Next i
            If maximum < 0.0000001 Then Exit For
            If Not solver.Solve(hessian, correction, mFree) Then Exit For
            slope = 0#: fractionScale = 1#
            For i = 1 To mFree: slope = slope + gradient(i) * correction(i): Next i
            If slope >= 0# Then Exit For
            For fraction = 1 To 18
                For i = 1 To mFree: trial(i) = mPosition(i) + fractionScale * correction(i): Next i
                nextValue = Objective(trial, smoothing, False, gradient, hessian)
                If nextValue <= prior + 0.0001 * fractionScale * slope Then Exit For
                fractionScale = fractionScale * 0.5
            Next fraction
            If fraction > 18 Then Exit For
            mPosition = trial
        Next pass
    Next level
End Sub

' Собирает значение гладкой оценки, при необходимости — её градиент и матрицу Ньютона.
Private Function Objective(ByRef position() As Double, ByVal smoothing As Double, ByVal differentiate As Boolean, _
        ByRef gradient() As Double, ByRef hessian() As Double) As Double
    Dim mapped() As Double, forceDirection() As Double
    Dim i As Long, j As Long, k As Long, total As Long, square As Double, fieldNorm As Double, radius As Double
    Dim value As Double, ratio As Double, curvature As Double, scalar As Double
    total = mRows + mFields
    ReDim mapped(1 To total)
    Objective = 0#: square = smoothing * smoothing
    For i = 1 To mFree: Objective = Objective + mShift(i) * position(i): Next i
    If differentiate Then
        gradient = mShift
        ReDim hessian(1 To mFree, 1 To mFree), forceDirection(1 To mFree)
    End If
    For i = 1 To total
        value = mBase(i)
        For j = 1 To mFree: value = value + mDesign(j, i) * position(j): Next j
        mapped(i) = value
        If i <= mRows Then
            fieldNorm = Sqr(value * value + square)
            Objective = Objective + fieldNorm
            If differentiate Then
                ratio = value / fieldNorm: curvature = square / (fieldNorm * fieldNorm * fieldNorm)
                For j = 1 To mFree
                    gradient(j) = gradient(j) + ratio * mDesign(j, i)
                    scalar = curvature * mDesign(j, i)
                    For k = j To mFree: hessian(k, j) = hessian(k, j) + scalar * mDesign(k, i): Next k
                Next j
            End If
        End If
    Next i
    radius = square
    For i = mRows + 1 To total: radius = radius + mapped(i) * mapped(i): Next i
    radius = Sqr(radius): Objective = Objective + radius
    If differentiate Then
        For i = mRows + 1 To total
            ratio = mapped(i) / radius
            For j = 1 To mFree: forceDirection(j) = forceDirection(j) + ratio * mDesign(j, i): Next j
        Next i
        For j = 1 To mFree
            gradient(j) = gradient(j) + forceDirection(j)
            For k = j To mFree: hessian(k, j) = hessian(k, j) + (mGram(k, j) - forceDirection(j) * forceDirection(k)) / radius: Next k
        Next j
    End If
    If Not differentiate Then Exit Function
    For j = 1 To mFree
        For k = j + 1 To mFree: hessian(j, k) = hessian(k, j): Next k
    Next j
End Function

' Возвращает веса в исходном порядке уравнений.
Friend Sub CopyWeights(ByRef weights() As Double)
    Dim i As Long, j As Long
    weights = mOrigin
    For i = 1 To mRows
        For j = 1 To mFree: weights(i) = weights(i) + mChart(j, i) * mPosition(j): Next j
    Next i
End Sub
