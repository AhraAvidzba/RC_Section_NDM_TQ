VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledGaugeEquations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Точное исключение линейных связей и их множителей из управляемого равновесия
' ==========================================================================
' Порядок исходной системы: физические координаты, множители, необязательная свободная координата нагрузки.
' При линейном управлении нагрузку можно включить в исключаемые множители.
' Материал и принятая история принадлежат исходному ICoupledEquationSystem.
' Поддерживаются постоянные связи полного ранга с нулевым блоком множителей;
' управление не зависит от множителей, служебные строки не зависят от нагрузки.
' Окончательная физическая приёмка всегда выполняется по восстановленной полной системе.
Implements ICoupledEquationSystem
Implements ICoupledEquationAcceptance

Private mEquations As ICoupledEquationSystem
Private mAcceptance As ICoupledEquationAcceptance
Private mRight As CCoupledNullSpace, mLeft As CCoupledNullSpace
Private mFree As Long, mKeepLoad As Boolean
Private mFullCount As Long, mPhysical As Long, mGauges As Long, mReduced As Long
Private mOrigin() As Double, mRightBasis() As Double, mLeftBasis() As Double, mCoupling() As Double

' Подготавливает отображения по одной читающей матрице; повторная подготовка и непригодная структура отклоняются явно.
Friend Function Prepare(ByVal equations As ICoupledEquationSystem, ByRef origin() As Double, ByVal gaugeCount As Long, _
        Optional ByVal retainLoadCoordinate As Boolean = True) As Boolean
    If Not mEquations Is Nothing Then Err.Raise 5, "CCoupledGaugeEquations", "Контекст сокращённых уравнений уже подготовлен."
    If equations Is Nothing Or gaugeCount < 1 Then _
        Err.Raise 5, "CCoupledGaugeEquations", "Не заданы исходная система или число служебных связей."
    Dim retained As Long: If retainLoadCoordinate Then retained = 1
    If LBound(origin) <> 1 Or UBound(origin) <= 2 * gaugeCount + retained Then _
        Err.Raise 5, "CCoupledGaugeEquations", "Недостаточно физических координат для исключения служебных связей."
    Dim residual() As Double, matrix() As Double
    If Not equations.TryEvaluate(origin, True, residual, matrix) Then Exit Function
    mFullCount = UBound(origin): mGauges = gaugeCount: mPhysical = mFullCount - mGauges - retained
    mFree = mPhysical - mGauges: mReduced = mFree + retained: mKeepLoad = retainLoadCoordinate
    ValidateResponse residual, matrix, True
    Dim constraints() As Double, rightHandSide() As Double, correction() As Double
    Dim i As Long, j As Long
    ReDim constraints(1 To mGauges, 1 To mPhysical): ReDim mCoupling(1 To mGauges, 1 To mPhysical)
    ReDim rightHandSide(1 To mGauges)
    For j = 1 To mGauges
        For i = 1 To mGauges
            If matrix(mPhysical + i, mPhysical + j) <> 0# Then Exit Function
        Next i
        If mKeepLoad Then
            If matrix(mFullCount, mPhysical + j) <> 0# Or matrix(mPhysical + j, mFullCount) <> 0# Then Exit Function
        End If
        rightHandSide(j) = -residual(mPhysical + j)
        For i = 1 To mPhysical
            constraints(j, i) = matrix(i, mPhysical + j)
            mCoupling(j, i) = matrix(mPhysical + j, i)
        Next i
    Next j
    Set mRight = New CCoupledNullSpace: Set mLeft = New CCoupledNullSpace
    If Not mRight.Prepare(constraints, mPhysical, mGauges) Then Exit Function
    If Not mLeft.Prepare(mCoupling, mPhysical, mGauges) Then Exit Function
    mRight.CopyNullBasis mRightBasis: mLeft.CopyNullBasis mLeftBasis
    mRight.SolveTranspose rightHandSide, correction
    mOrigin = origin
    For i = 1 To mPhysical: mOrigin(i) = mOrigin(i) + correction(i): Next i
    For i = 1 To mGauges: mOrigin(mPhysical + i) = 0#: Next i
    Set mEquations = equations
    If TypeOf equations Is ICoupledEquationAcceptance Then Set mAcceptance = equations
    Prepare = True
End Function

' Возвращает число независимых координат после точного исключения связей.
Friend Property Get Count() As Long
    If Not mEquations Is Nothing Then Count = mReduced
End Property

' Строит координаты полной системы и восстанавливает множители из всех физических строк.
Friend Function TryMap(ByRef coordinates() As Double, ByRef full() As Double) As Boolean
    MapPhysical coordinates, full
    Dim residual() As Double, unused() As Double, physical() As Double, multipliers() As Double
    If Not mEquations.TryEvaluate(full, False, residual, unused) Then Erase full: Exit Function
    ValidateResponse residual, unused, False
    ReDim physical(1 To mPhysical)
    Dim i As Long
    For i = 1 To mPhysical: physical(i) = residual(i): Next i
    mLeft.FitColumns physical, multipliers
    For i = 1 To mGauges: full(mPhysical + i) = -multipliers(i): Next i
    TryMap = True
End Function

' Собирает W-transpose H и его точную производную; исходная касательная может быть неспряжённой.
Private Function ICoupledEquationSystem_TryEvaluate(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    Erase residual
    If withJacobian Then Erase jacobian
    Dim full() As Double, original() As Double, matrix() As Double
    MapPhysical coordinates, full
    If Not mEquations.TryEvaluate(full, withJacobian, original, matrix) Then Exit Function
    ValidateResponse original, matrix, withJacobian
    ReDim residual(1 To mReduced)
    Dim i As Long, j As Long, row As Long, column As Long, value As Double
    For i = 1 To mFree
        For row = 1 To mPhysical: residual(i) = residual(i) + mLeftBasis(i, row) * original(row): Next row
    Next i
    If mKeepLoad Then residual(mReduced) = original(mFullCount)
    If withJacobian Then
        Dim intermediate() As Double
        ReDim intermediate(1 To mReduced, 1 To mPhysical): ReDim jacobian(1 To mReduced, 1 To mReduced)
        For column = 1 To mPhysical
            For j = 1 To mFree
                value = mRightBasis(j, column)
                If value <> 0# Then
                    For row = 1 To mPhysical
                        intermediate(j, row) = intermediate(j, row) + matrix(column, row) * value
                    Next row
                    If mKeepLoad Then jacobian(j, mReduced) = jacobian(j, mReduced) + matrix(column, mFullCount) * value
                End If
            Next j
        Next column
        For row = 1 To mPhysical
            If mKeepLoad Then intermediate(mReduced, row) = matrix(mFullCount, row)
            For i = 1 To mFree
                value = mLeftBasis(i, row)
                For j = 1 To mReduced: jacobian(j, i) = jacobian(j, i) + value * intermediate(j, row): Next j
            Next i
        Next row
        If mKeepLoad Then jacobian(mReduced, mReduced) = matrix(mFullCount, mFullCount)
    End If
    ICoupledEquationSystem_TryEvaluate = True
End Function

' Передаёт исходному владельцу полную пробу с восстановленными множителями; сокращённый допуск не заменяет силовую приёмку.
Private Function ICoupledEquationAcceptance_IsConverged(ByRef coordinates() As Double) As Boolean
    If mAcceptance Is Nothing Then Err.Raise 5, "CCoupledGaugeEquations", "Исходная система не предоставляет проверку полного физического равновесия."
    Dim full() As Double, residual() As Double, unused() As Double
    If Not TryMap(coordinates, full) Then Exit Function
    If Not mEquations.TryEvaluate(full, False, residual, unused) Then Exit Function
    ValidateResponse residual, unused, False
    ICoupledEquationAcceptance_IsConverged = mAcceptance.IsConverged(full)
End Function

' Восстанавливает физическую часть и нагрузку без материальной пробы; множители сначала равны нулю.
Private Sub MapPhysical(ByRef coordinates() As Double, ByRef full() As Double)
    If mEquations Is Nothing Then Err.Raise 5, "CCoupledGaugeEquations", "Контекст сокращённых уравнений не подготовлен."
    If LBound(coordinates) <> 1 Or UBound(coordinates) <> mReduced Then _
        Err.Raise 5, "CCoupledGaugeEquations", "Размер сокращённой координаты не совпадает с подготовленной системой."
    full = mOrigin
    Dim i As Long, j As Long
    For j = 1 To mFree
        For i = 1 To mPhysical: full(i) = full(i) + mRightBasis(j, i) * coordinates(j): Next i
    Next j
    If mKeepLoad Then full(mFullCount) = mOrigin(mFullCount) + coordinates(mReduced)
End Sub

' Проверяет контракт размеров исходного отклика; неверный массив является ошибкой кода, а не отказом прочности.
Private Sub ValidateResponse(ByRef residual() As Double, ByRef matrix() As Double, ByVal withJacobian As Boolean)
    If LBound(residual) <> 1 Or UBound(residual) <> mFullCount Then _
        Err.Raise 5, "CCoupledGaugeEquations", "Исходная система вернула невязку неверного размера."
    If withJacobian Then
        If LBound(matrix, 1) <> 1 Or UBound(matrix, 1) <> mFullCount Or _
                LBound(matrix, 2) <> 1 Or UBound(matrix, 2) <> mFullCount Then _
            Err.Raise 5, "CCoupledGaugeEquations", "Исходная система вернула матрицу неверного размера."
    End If
End Sub
