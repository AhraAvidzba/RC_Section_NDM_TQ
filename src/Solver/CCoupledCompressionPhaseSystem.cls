VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledCompressionPhaseSystem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICoupledEquationSystem
Implements ICoupledEquationAcceptance

' Исключает одну деформационную координату из поправки при заданной мере сжатия.
' Множитель нагрузки свободен, история материалов принадлежит исходной полной системе.
Private mSource As CCoupledProjectedEquations, mBudget As CCoupledWallBudget
Private mOrigin() As Double, mNormal() As Double, mBasis() As Double
Private mField As Long, mRows As Long
Private mCached As Boolean, mCoordinates() As Double, mFull() As Double, mGradient() As Double

' Выбирает направление локального восстановления из градиента сжатия в прогнозе.
Friend Function Initialize(ByVal source As CCoupledProjectedEquations, ByRef seed() As Double, _
        ByVal budget As CCoupledWallBudget, ByRef reduced() As Double, ByRef residualCount As Long) As Boolean
    Set mSource = source: Set mBudget = budget
    mField = UBound(seed) - 1
    If mField < 2 Then Exit Function
    Dim residual() As Double, matrix() As Double, length As Double, normal() As Double, i As Long
    If Not mSource.TryEvaluate(seed, True, residual, matrix) Then Exit Function
    mRows = UBound(residual) - 1
    If matrix(mField + 1, mRows + 1) <> 0# Then Exit Function
    ReDim mNormal(1 To mField), normal(1 To 1, 1 To mField)
    For i = 1 To mField: length = length + matrix(i, mRows + 1) ^ 2: Next i
    If length <= 0# Then Exit Function
    length = Sqr(length)
    For i = 1 To mField
        mNormal(i) = matrix(i, mRows + 1) / length
        normal(1, i) = mNormal(i)
    Next i
    Dim space As New CCoupledNullSpace
    If Not space.Prepare(normal, mField, 1) Then Exit Function
    space.CopyNullBasis mBasis
    mOrigin = seed: ReDim reduced(1 To mField)
    Dim full() As Double
    If Not TryUnpack(reduced, full) Then Exit Function
    residualCount = mRows: Initialize = True
End Function

' Достраивает поле вдоль нормали и решает только читающее скалярное условие.
' Малое локальное расхождение при восстановлении не изменяет штатный критерий приёмки.
Friend Function TryUnpack(ByRef coordinates() As Double, ByRef full() As Double) As Boolean
    Dim i As Long, j As Long, same As Boolean
    If mCached Then
        same = True
        For i = 1 To mField
            If coordinates(i) <> mCoordinates(i) Then same = False: Exit For
        Next i
        If same Then full = mFull: TryUnpack = True: Exit Function
    End If
    full = mOrigin
    For j = 1 To mField - 1
        For i = 1 To mField: full(i) = full(i) + mBasis(j, i) * coordinates(j): Next i
    Next j
    full(mField + 1) = full(mField + 1) + coordinates(mField)
    Dim iteration As Long, attempted As Long, value As Double, slope As Double, change As Double, sum As Double
    Dim trial() As Double, measured As Double, row() As Double, unused() As Double
    For iteration = 1 To 8
        mBudget.RequireAvailable
        If Not mSource.TryReadFieldConstraint(full, True, value, row) Then Exit Function
        If Abs(value) <= 0.00001 Then
            mGradient = row: mFull = full: mCoordinates = coordinates: mCached = True
            TryUnpack = True: Exit Function
        End If
        slope = 0#
        For i = 1 To mField: slope = slope + row(i) * mNormal(i): Next i
        If slope <= 0.00000001 Then Exit Function
        change = -value / slope
        For attempted = 1 To 6
            If Abs(sum + change) <= 0.6 Then
                trial = full
                For i = 1 To mField: trial(i) = full(i) + change * mNormal(i): Next i
                If mSource.TryReadFieldConstraint(trial, False, measured, unused) Then
                    If Abs(measured) < Abs(value) Then Exit For
                End If
            End If
            change = 0.5 * change
        Next attempted
        If attempted > 6 Then Exit Function
        full = trial: sum = sum + change
    Next iteration
End Function

' Применяет неявную производную скалярного условия к каждой механической строке.
Private Function ICoupledEquationSystem_TryEvaluate(ByRef coordinates() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    Dim full() As Double, matrix() As Double
    If Not TryUnpack(coordinates, full) Then Exit Function
    mBudget.RequireAvailable
    If Not mSource.TryEvaluate(full, withMatrix, residual, matrix) Then Exit Function
    ReDim Preserve residual(1 To mRows)
    If withMatrix Then
        Dim i As Long, j As Long, k As Long, slope As Double, along() As Double, value As Double, derivative As Double
        For i = 1 To mField: slope = slope + mGradient(i) * mNormal(i): Next i
        If slope <= 0.00000001 Then Exit Function
        ReDim along(1 To mField - 1), jacobian(1 To mField, 1 To mRows)
        For j = 1 To mField - 1
            For i = 1 To mField: along(j) = along(j) + mGradient(i) * mBasis(j, i): Next i
            along(j) = along(j) / slope
        Next j
        For k = 1 To mRows
            derivative = 0#
            For i = 1 To mField: derivative = derivative + matrix(i, k) * mNormal(i): Next i
            For j = 1 To mField - 1
                value = 0#
                For i = 1 To mField: value = value + matrix(i, k) * mBasis(j, i): Next i
                jacobian(j, k) = value - along(j) * derivative
            Next j
            jacobian(mField, k) = matrix(mField + 1, k)
        Next k
    End If
    ICoupledEquationSystem_TryEvaluate = True
End Function

' Оставляет физическую приёмку исходной прямоугольной системе.
Private Function ICoupledEquationAcceptance_IsConverged(ByRef coordinates() As Double) As Boolean
    Dim full() As Double, acceptance As ICoupledEquationAcceptance
    If Not TryUnpack(coordinates, full) Then Exit Function
    Set acceptance = mSource
    ICoupledEquationAcceptance_IsConverged = acceptance.IsConverged(full)
End Function
