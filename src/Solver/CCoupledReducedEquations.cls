VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "CCoupledReducedEquations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICoupledEquationSystem
Implements ICoupledEquationAcceptance
Implements ICoupledScalarConstraint

' ==========================================================================
' Независимые уравнения в МПа для штатного гибридного корректора
' ==========================================================================
Private mSource As CCoupledProjectedEquations, mBudget As CCoupledWallBudget
Private mLeft() As Double, mScales() As Double, mForceScale As Double, mControlScale As Double
Private mCount As Long, mPhysical As Long, mFree As Long
Private mFixedPlaneBasis() As Double, mFixedPlaneOrigin() As Double, mFixedResidualCount As Long

' Сохраняет постоянную проекцию; единый масштаб полевых координат не зависит от ортогонального поворота их базиса.
Friend Sub Initialize(ByVal source As CCoupledProjectedEquations, ByRef left() As Double, _
        ByVal forceScale As Double, ByVal controlScale As Double, ByRef initial() As Double, ByVal budget As CCoupledWallBudget)
    If source Is Nothing Or budget Is Nothing Or forceScale <= 0# Or controlScale <= 0# Then _
        Err.Raise 5, "CCoupledReducedEquations", "Для независимых уравнений нужны отклик, общий бюджет и положительные масштабы."
    Set mSource = source: Set mBudget = budget
    mFixedResidualCount = 0
    mLeft = left: mFree = UBound(left, 1): mPhysical = UBound(left, 2): mCount = mFree + 1
    mForceScale = forceScale: mControlScale = controlScale
    Dim residual() As Double, matrix() As Double, i As Long, j As Long, value As Double
    If Not ReadRaw(initial, True, residual, matrix) Then Err.Raise 5, "CCoupledReducedEquations", "Не прочитана исходная квадратная задача."
    ReDim mScales(1 To mCount)
    For j = 1 To mCount
        value = 0#
        For i = 1 To mCount: value = value + matrix(j, i) ^ 2: Next i
        If value <= 0# Then Err.Raise 5, "CCoupledReducedEquations", "Нулевой столбец квадратной касательной."
        mScales(j) = 1# / Sqr(value)
    Next j
    value = 0#
    For j = 1 To mFree: value = value + 1# / (mScales(j) * mScales(j)): Next j
    value = Sqr(value / mFree)
    For j = 1 To mFree: mScales(j) = 1# / value: Next j
End Sub

' Параметризует точную линейную фазу и оставляет множитель нагрузки свободным.
' Перенос начала координат снимает фазовую невязку начального прогноза.
Friend Function InitializeFixedPhase(ByVal source As CCoupledProjectedEquations, ByRef initial() As Double, _
        ByVal budget As CCoupledWallBudget, ByRef reduced() As Double, ByRef residualCount As Long) As Boolean
    Set mSource = source: Set mBudget = budget
    mFixedResidualCount = 0: mCount = UBound(initial): mFree = mCount - 1
    Dim residual() As Double, jacobian() As Double, normal() As Double, square As Double, i As Long
    If mFree < 2 Then Exit Function
    If Not mSource.TryEvaluate(initial, True, residual, jacobian) Then Exit Function
    residualCount = UBound(residual) - 1
    If jacobian(mCount, residualCount + 1) <> 0# Then Exit Function
    ReDim normal(1 To 1, 1 To mFree)
    For i = 1 To mFree
        normal(1, i) = jacobian(i, residualCount + 1)
        square = square + normal(1, i) ^ 2
    Next i
    If square <= 0# Then Exit Function
    Dim space As New CCoupledNullSpace
    If Not space.Prepare(normal, mFree, 1) Then Exit Function
    space.CopyNullBasis mFixedPlaneBasis
    mFixedPlaneOrigin = initial
    For i = 1 To mFree
        mFixedPlaneOrigin(i) = initial(i) - normal(1, i) * residual(residualCount + 1) / square
    Next i
    ReDim reduced(1 To mFree)
    mFixedResidualCount = residualCount: InitializeFixedPhase = True
End Function

' Переводит исходные координаты в постоянный нормированный масштаб столбцов.
Friend Sub Pack(ByRef original() As Double, ByRef normalized() As Double)
    Dim i As Long: ReDim normalized(1 To mCount)
    For i = 1 To mCount: normalized(i) = original(i) / mScales(i): Next i
End Sub

' Восстанавливает исходные координаты перед вызовом физического оператора.
Friend Sub Unpack(ByRef normalized() As Double, ByRef original() As Double)
    Dim i As Long, j As Long
    If mFixedResidualCount > 0 Then
        original = mFixedPlaneOrigin
        For j = 1 To mFree - 1
            For i = 1 To mFree: original(i) = original(i) + mFixedPlaneBasis(j, i) * normalized(j): Next i
        Next j
        original(mCount) = original(mCount) + normalized(mFree)
        Exit Sub
    End If
    ReDim original(1 To mCount)
    For i = 1 To mCount: original(i) = normalized(i) * mScales(i): Next i
End Sub

' Уравнения имеют единицы МПа. Шесть сил остаются в окончательной физической приёмке владельца.
Private Function ReadRaw(ByRef coordinates() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef matrix() As Double) As Boolean
    mBudget.RequireAvailable
    Dim raw() As Double, sourceMatrix() As Double, rows As Long, i As Long, j As Long, k As Long, weight As Double
    If Not mSource.TryEvaluate(coordinates, withMatrix, raw, sourceMatrix) Then Exit Function
    rows = UBound(raw)
    If rows <> mPhysical + 7 Or UBound(coordinates) <> mCount Then Err.Raise 5, "CCoupledReducedEquations", "Размеры квадратного адаптера не согласованы."
    ReDim residual(1 To mCount)
    For i = 1 To mFree
        For k = 1 To mPhysical: residual(i) = residual(i) + mLeft(i, k) * raw(k) * mForceScale: Next k
    Next i
    residual(mCount) = raw(rows) * mControlScale
    If withMatrix Then
        ReDim matrix(1 To mCount, 1 To mCount)
        For i = 1 To mFree
            For k = 1 To mPhysical
                weight = mLeft(i, k)
                If weight <> 0# Then
                    For j = 1 To mCount: matrix(j, i) = matrix(j, i) + weight * sourceMatrix(j, k) * mForceScale: Next j
                End If
            Next k
        Next i
        For j = 1 To mCount: matrix(j, mCount) = sourceMatrix(j, rows) * mControlScale: Next j
    End If
    ReadRaw = True
End Function

' Передаёт штатному HYBRJ квадратный остаток и согласованную касательную.
Private Function ICoupledEquationSystem_TryEvaluate(ByRef coordinates() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    Dim original() As Double, i As Long, j As Long
    Unpack coordinates, original
    If mFixedResidualCount > 0 Then
        ICoupledEquationSystem_TryEvaluate = EvaluateFixedPhase(original, withJacobian, residual, jacobian)
        Exit Function
    End If
    If Not ReadRaw(original, withJacobian, residual, jacobian) Then Exit Function
    If withJacobian Then
        For j = 1 To mCount
            For i = 1 To mCount: jacobian(j, i) = jacobian(j, i) * mScales(j): Next i
        Next j
    End If
    ICoupledEquationSystem_TryEvaluate = True
End Function

' Проецирует касательную на фазовую плоскость. В доверительной задаче остаются слабые и силовые строки.
Private Function EvaluateFixedPhase(ByRef full() As Double, ByVal withJacobian As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    Dim matrix() As Double, i As Long, j As Long, k As Long
    mBudget.RequireAvailable
    If Not mSource.TryEvaluate(full, withJacobian, residual, matrix) Then Exit Function
    ReDim Preserve residual(1 To mFixedResidualCount)
    If withJacobian Then
        ReDim jacobian(1 To mFree, 1 To mFixedResidualCount)
        For i = 1 To mFixedResidualCount
            For j = 1 To mFree - 1
                For k = 1 To mFree
                    jacobian(j, i) = jacobian(j, i) + matrix(k, i) * mFixedPlaneBasis(j, k)
                Next k
            Next j
            jacobian(mFree, i) = matrix(mCount, i)
        Next i
    End If
    EvaluateFixedPhase = True
End Function


' Проверяет последнюю точную пробу по всем физическим уравнениям и ограничениям владельца.
Private Function ICoupledEquationAcceptance_IsConverged(ByRef coordinates() As Double) As Boolean
    Dim physical() As Double, acceptance As ICoupledEquationAcceptance
    Unpack coordinates, physical: Set acceptance = mSource
    ICoupledEquationAcceptance_IsConverged = acceptance.IsConverged(physical)
End Function

' Передаёт ту же скалярную строку в нормированных координатах квадратной системы.
Private Function ICoupledScalarConstraint_TryEvaluate(ByRef coordinates() As Double, ByVal withGradient As Boolean, _
        ByRef value As Double, ByRef gradient() As Double) As Boolean
    mBudget.RequireAvailable
    Dim original() As Double, row() As Double, raw As Double, i As Long
    Unpack coordinates, original
    If Not mSource.TryReadFieldConstraint(original, withGradient, raw, row) Then Exit Function
    value = raw * mControlScale
    If withGradient Then
        ReDim gradient(1 To mCount)
        For i = 1 To mCount: gradient(i) = row(i) * mControlScale * mScales(i): Next i
    Else
        Erase gradient
    End If
    ICoupledScalarConstraint_TryEvaluate = True
End Function
