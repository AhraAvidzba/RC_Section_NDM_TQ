VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledMinimaxStep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Линейная минимакс-поправка с симметричными ограничениями координат.
' После деления невязок на исходный максимум задача имеет допустимое начало:
' при x = 0 величина z = 0 удовлетворяет ±(r + A x) + z <= 1.
' Максимизация z ограниченным прямым симплекс-методом уменьшает наибольшую
' невязку. Изменяемый базис состоит из координат и запасов неравенств.
Private Const UNBOUNDED As Double = 1E+100
Private Const PIVOT_TOL As Double = 1E-11
Private Const CHECK_TOL As Double = 0.00000002
Private Const MAX_PIVOTS As Long = 4000

Private mVariables As Long, mRows As Long
Private mTable() As Double, mCost() As Double, mScale() As Double
Private mValue() As Double, mLower() As Double, mUpper() As Double
Private mBasic() As Long, mNonbasic() As Long, mColumn() As Double
Private mPivotCount As Long

' matrix(переменная, уравнение). Отрицательная ширина освобождает координату,
' нулевая закрепляет. Результат возвращается в исходных единицах.
Friend Function TryMinimize(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean
    On Error GoTo ArithmeticFailure
    Erase correction: predictedNorm = 0#: mPivotCount = 0
    If LBound(matrix, 1) <> 1 Or LBound(matrix, 2) <> 1 Or LBound(residual) <> 1 Or LBound(widths) <> 1 Then GoTo BadSize
    mVariables = UBound(widths) + 1
    mRows = 2 * UBound(residual)
    If UBound(matrix, 1) <> UBound(widths) Or UBound(matrix, 2) <> UBound(residual) Then GoTo BadSize
    Dim norm As Double, value As Double, i As Long, j As Long
    For i = 1 To UBound(residual)
        If Not IsFiniteDouble(residual(i)) Then Exit Function
        If Abs(residual(i)) > norm Then norm = Abs(residual(i))
    Next i
    If norm = 0# Then Exit Function
    If Not Prepare(matrix, residual, widths, norm) Then Exit Function
    If Not MaximizeGain() Then Exit Function
    Dim trial() As Double, maximum As Double
    ReDim trial(1 To UBound(widths))
    For j = 1 To UBound(widths)
        trial(j) = mValue(j) * (norm / mScale(j))
        If widths(j) >= 0# And Abs(trial(j)) > widths(j) Then
            If Abs(trial(j)) - widths(j) > CHECK_TOL * GeomMax(widths(j), norm / mScale(j)) Then Exit Function
            trial(j) = Sgn(trial(j)) * widths(j)
        End If
    Next j
    For i = 1 To UBound(residual)
        value = residual(i)
        For j = 1 To UBound(widths)
            value = value + matrix(j, i) * trial(j)
        Next j
        If Abs(value) > maximum Then maximum = Abs(value)
    Next i
    If maximum >= norm * (1# - PIVOT_TOL) Then Exit Function
    If Abs(maximum / norm - (1# - mValue(mVariables))) > CHECK_TOL Then Exit Function
    If Not DualVerified(matrix, residual, widths, norm, maximum) Then Exit Function
    correction = trial: predictedNorm = maximum: TryMinimize = True
    Exit Function
BadSize:
    Err.Raise 5, "CCoupledMinimaxStep", "Размеры невязок, касательной и ограничений поправки несовместимы."
ArithmeticFailure:
    If Err.Number <> 6 And Err.Number <> 11 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

Private Function Prepare(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByVal norm As Double) As Boolean
    Dim total As Long, count As Long, i As Long, j As Long, k As Long, magnitude As Double
    total = mVariables + mRows: count = UBound(residual)
    ReDim mTable(1 To mRows, 1 To mVariables): ReDim mCost(1 To mVariables): ReDim mScale(1 To UBound(widths))
    ReDim mBasic(1 To mRows): ReDim mNonbasic(1 To mVariables): ReDim mColumn(1 To mRows)
    ReDim mValue(1 To total): ReDim mLower(1 To total): ReDim mUpper(1 To total)
    For j = 1 To UBound(widths)
        If Not IsFiniteDouble(widths(j)) Then Exit Function
        magnitude = 0#
        For i = 1 To count
            If Not IsFiniteDouble(matrix(j, i)) Then Exit Function
            If Abs(matrix(j, i)) > magnitude Then magnitude = Abs(matrix(j, i))
        Next i
        If magnitude = 0# Then magnitude = 1#
        mScale(j) = magnitude
        If widths(j) < 0# Then
            mUpper(j) = UNBOUNDED
        Else
            mUpper(j) = widths(j) * (magnitude / norm)
            If mUpper(j) >= UNBOUNDED Then Exit Function
        End If
        mLower(j) = -mUpper(j): mNonbasic(j) = j
        For i = 1 To count
            mTable(i, j) = matrix(j, i) / magnitude
            mTable(i + count, j) = -mTable(i, j)
        Next i
    Next j
    mNonbasic(mVariables) = mVariables: mCost(mVariables) = 1#: mUpper(mVariables) = 1#
    For i = 1 To mRows
        k = mVariables + i: mBasic(i) = k: mUpper(k) = UNBOUNDED
        mTable(i, mVariables) = 1#
        If i <= count Then
            mValue(k) = 1# - residual(i) / norm
        Else
            mValue(k) = 1# + residual(i - count) / norm
        End If
    Next i
    Prepare = True
End Function

Private Function MaximizeGain() As Boolean
    Dim enter As Long, leave As Long, enteringId As Long, leavingId As Long
    Dim i As Long, id As Long, stalled As Long, direction As Double, rate As Double
    Dim distance As Double, alpha As Double, limit As Double, width As Double, minimum As Double
    Dim ratio() As Double: ReDim ratio(1 To mRows)
    For mPivotCount = 0 To MAX_PIVOTS - 1
        enter = EnteringColumn(stalled >= 20)
        If enter = 0 Then MaximizeGain = True: Exit Function
        enteringId = mNonbasic(enter): direction = Sgn(mCost(enter))
        If direction > 0# Then width = mUpper(enteringId) - mValue(enteringId) Else width = mValue(enteringId) - mLower(enteringId)
        minimum = UNBOUNDED
        For i = 1 To mRows
            id = mBasic(i): mColumn(i) = mTable(i, enter)
            rate = direction * mColumn(i): distance = UNBOUNDED
            If rate > PIVOT_TOL And mLower(id) > -UNBOUNDED Then
                distance = (mValue(id) - mLower(id)) / rate
            ElseIf rate < -PIVOT_TOL And mUpper(id) < UNBOUNDED Then
                distance = (mValue(id) - mUpper(id)) / rate
            End If
            ratio(i) = distance
            If distance < minimum Then minimum = distance
        Next i
        leave = 0: alpha = width
        If minimum <= width Then
            If minimum >= UNBOUNDED Then Exit Function
            limit = minimum + 1E-13 * GeomMax(1#, Abs(minimum))
            For i = 1 To mRows
                If ratio(i) <= limit Then
                    If leave = 0 Then
                        leave = i
                    ElseIf stalled >= 20 Then
                        If mBasic(i) < mBasic(leave) Then leave = i
                    ElseIf Abs(mColumn(i)) > Abs(mColumn(leave)) Then
                        leave = i
                    End If
                End If
            Next i
            alpha = GeomMax(0#, ratio(leave))
        End If
        For i = 1 To mRows
            id = mBasic(i): mValue(id) = mValue(id) - alpha * direction * mColumn(i)
        Next i
        If alpha <= PIVOT_TOL Then stalled = stalled + 1 Else stalled = 0
        If leave = 0 Then
            If direction > 0# Then mValue(enteringId) = mUpper(enteringId) Else mValue(enteringId) = mLower(enteringId)
        Else
            leavingId = mBasic(leave)
            If direction * mColumn(leave) > 0# Then mValue(leavingId) = mLower(leavingId) Else mValue(leavingId) = mUpper(leavingId)
            mValue(enteringId) = mValue(enteringId) + direction * alpha
            Pivot enter, leave
            mNonbasic(enter) = leavingId: mBasic(leave) = enteringId
        End If
    Next mPivotCount
End Function

' Правило наискорейшего подъёма учитывает изменение всего базиса.
' При последовательных нулевых шагах используется порядок номеров переменных.
Private Function EnteringColumn(ByVal byNumber As Boolean) As Long
    Dim j As Long, id As Long, i As Long, best As Long, score As Double, bestScore As Double
    For j = 1 To mVariables
        id = mNonbasic(j)
        If (mCost(j) > PIVOT_TOL And mValue(id) < mUpper(id)) Or (mCost(j) < -PIVOT_TOL And mValue(id) > mLower(id)) Then
            If byNumber Then
                If best = 0 Then
                    best = j
                ElseIf id < mNonbasic(best) Then
                    best = j
                End If
            ElseIf Abs(mCost(j)) > bestScore Then
                ' Знаменатель оценки не меньше единицы. Столбец с меньшей приведённой стоимостью не улучшит выбор.
                score = 1#
                For i = 1 To mRows
                    score = score + mTable(i, j) * mTable(i, j)
                Next i
                score = Abs(mCost(j)) / Sqr(score)
                If score > bestScore Then bestScore = score: best = j
            End If
        End If
    Next j
    EnteringColumn = best
End Function

Private Sub Pivot(ByVal enter As Long, ByVal leave As Long)
    Dim pivotValue As Double, reduced As Double, coefficient As Double, i As Long, j As Long
    pivotValue = mColumn(leave): reduced = mCost(enter)
    For j = 1 To mVariables
        If j = enter Then
            coefficient = 1# / pivotValue
            For i = 1 To mRows
                mTable(i, j) = -mColumn(i) * coefficient
            Next i
            mCost(j) = -reduced * coefficient
        Else
            coefficient = mTable(leave, j) / pivotValue
            If coefficient <> 0# Then
                For i = 1 To mRows
                    mTable(i, j) = mTable(i, j) - mColumn(i) * coefficient
                Next i
                mCost(j) = mCost(j) - reduced * coefficient
            End If
        End If
        mTable(leave, j) = coefficient
    Next j
End Sub

' Двойственные веса p берутся из стоимостей запасов. При ||p||₁ <= 1
' и A_free' p = 0 нижняя оценка есть p' r - sum(width_j * |A_j' p|).
Private Function DualVerified(ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByVal norm As Double, ByVal maximum As Double) As Boolean
    If maximum <= CHECK_TOL * norm Then DualVerified = True: Exit Function
    Dim weights() As Double, count As Long, i As Long, j As Long, id As Long
    Dim grad As Double, total As Double, lower As Double
    count = UBound(residual): ReDim weights(1 To count)
    For j = 1 To mVariables
        id = mNonbasic(j) - mVariables
        If id > count Then
            weights(id - count) = weights(id - count) + mCost(j)
        ElseIf id > 0 Then
            weights(id) = weights(id) - mCost(j)
        End If
    Next j
    For i = 1 To count
        total = total + Abs(weights(i))
    Next i
    total = GeomMax(total, 1#)
    For i = 1 To count
        weights(i) = weights(i) / total: lower = lower + weights(i) * (residual(i) / norm)
    Next i
    For j = 1 To UBound(widths)
        grad = 0#
        For i = 1 To count
            grad = grad + (matrix(j, i) / mScale(j)) * weights(i)
        Next i
        If widths(j) < 0# Then
            If Abs(grad) > CHECK_TOL Then Exit Function
        Else
            lower = lower - mUpper(j) * Abs(grad)
        End If
    Next j
    DualVerified = Abs(maximum / norm - lower) <= CHECK_TOL
End Function

Friend Property Get PivotCount() As Long
    PivotCount = mPivotCount
End Property
