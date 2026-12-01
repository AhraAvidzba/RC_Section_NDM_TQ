' Продолжает вспомогательные уравнения по длине дуги, когда управление параметром s перестаёт продвигаться.
' В координатах y=(q,s) решается G=F(q)-(1-s)F(q0)=0. Только проверка исходных F может вернуть поле-кандидат.
Private Function TryResidualGuideArc(ByVal equations As ICoupledEquationSystem, ByRef earlier() As Double, _
        ByVal earlierS As Double, ByRef guide() As Double, ByVal guideS As Double, _
        ByRef factor As Double, ByRef log As String) As Boolean
    Dim n As Long, i As Long, k As Long, revision As Long, chord As Double, stepSize As Double
    Dim current() As Double, incoming() As Double, velocity() As Double, matrix() As Double
    Dim predicted() As Double, candidate() As Double, guess() As Double, found() As Double
    Dim growth As Double, correction As Double, travel As Double, change As Double, errorValue As Double
    Dim sincePhysical As Double, turned As Boolean, refresh As Boolean, passed As Boolean
    revision = mAcceptedRevision: n = UBound(guide) + 1
    ReDim current(1 To n), incoming(1 To n), predicted(1 To n), guess(1 To n - 1)
    For i = 1 To n - 1
        current(i) = guide(i): incoming(i) = guide(i) - earlier(i)
    Next i
    current(n) = guideS: incoming(n) = guideS - earlierS
    chord = Sqr(ResidualArcDot(incoming, incoming))
    If chord <= 0# Then Exit Function
    For i = 1 To n: incoming(i) = incoming(i) / chord: Next i
    stepSize = 0.35 * chord: refresh = True
    log = log & " arcBegin=" & CStr(earlierS) & "," & CStr(guideS)
    For k = 1 To 40
        If WallTimeExpired Or mAcceptedRevision <> revision Then Exit For
        If refresh Then
            If Not ResidualArcMatrix(equations, current, incoming, matrix) Then Exit For
            ReDim velocity(1 To n): velocity(n) = 1#
            If Not mSystem.Solve(matrix, velocity, n) Then Exit For
            growth = Sqr(ResidualArcDot(velocity, velocity))
            If growth <= 0# Then Exit For
            For i = 1 To n
                velocity(i) = velocity(i) / growth
                matrix(i, n) = velocity(i)
            Next i
            refresh = False
        End If
        For i = 1 To n: predicted(i) = current(i) + stepSize * velocity(i): Next i
        passed = ResidualArcCorrect(equations, predicted, velocity, matrix, candidate, errorValue)
        correction = ResidualArcDistance(predicted, candidate)
        If passed And correction <= 0.65 * stepSize Then
            travel = ResidualArcDistance(current, candidate)
            If travel <= 0# Then Exit For
            change = (candidate(n) - current(n)) / travel: sincePhysical = sincePhysical + travel
            log = log & " arc(s=" & CStr(candidate(n)) & ",t=" & CStr(velocity(n)) & ",dsda=" & CStr(change) & ",g=" & CStr(errorValue) & ")"
            If (Not turned And change < 0#) Or (current(n) - 1#) * (candidate(n) - 1#) <= 0# Or sincePhysical > 2# * chord Then
                For i = 1 To n - 1: guess(i) = candidate(i): Next i
                mResidualGuideScale = 0#
                If GuidedRoot(equations, guess, found, 0.00000002, 65, log) Then
                    If ConfirmGuidedPhysicalRoot(found, factor, log) Then TryResidualGuideArc = True: Exit For
                End If
                sincePhysical = 0#
            End If
            turned = turned Or change < 0#: current = candidate: incoming = velocity: refresh = True
            If correction < 0.16 * stepSize Then stepSize = GeomMin(2.5 * chord, 1.35 * stepSize)
            If correction > 0.45 * stepSize Then stepSize = 0.75 * stepSize
            If current(n) < 0# Then Exit For
        Else
            log = log & " arcRejected=" & CStr(errorValue)
            stepSize = 0.5 * stepSize
            If stepSize < chord / 8192# Then Exit For
        End If
    Next k
    mResidualGuideScale = 0#
    If revision <> mAcceptedRevision Then Err.Raise 5, "TryResidualGuideArc", "Изменилась история в пробе псевдодуги."
End Function

' Собирает действующую касательную F на одной истории и добавляет столбец производной по s.
' Обрамление предыдущей касательной задаёт ориентацию при повороте s. Первый индекс матрицы — столбец.
Private Function ResidualArcMatrix(ByVal equations As ICoupledEquationSystem, ByRef y() As Double, _
        ByRef orientation() As Double, ByRef matrix() As Double) As Boolean
    Dim n As Long, i As Long, j As Long, q() As Double
    Dim primary() As Double, residual() As Double
    n = UBound(y): ReDim q(1 To n - 1), matrix(1 To n, 1 To n)
    For i = 1 To n - 1: q(i) = y(i): Next i
    mResidualGuideScale = 0#
    If Not equations.TryEvaluate(q, True, residual, primary) Then Exit Function
    For j = 1 To n - 1
        For i = 1 To n - 1: matrix(j, i) = primary(j, i): Next i
    Next j
    For i = 1 To n - 1: matrix(n, i) = mResidualGuideOrigin(i): Next i
    For j = 1 To n: matrix(j, n) = orientation(j): Next j
    ResidualArcMatrix = True
End Function

' Решает G=0 и условие нормальной плоскости последовательными секущими поправками к обрамлённой матрице.
Private Function ResidualArcCorrect(ByVal equations As ICoupledEquationSystem, ByRef predicted() As Double, _
        ByRef velocity() As Double, ByRef original() As Double, ByRef y() As Double, ByRef errorValue As Double) As Boolean
    Dim n As Long, i As Long, j As Long, k As Long, delta() As Double, q() As Double, residual() As Double
    Dim matrix() As Double, full() As Double, old() As Double, unused() As Double, norm2 As Double, defect As Double
    n = UBound(predicted): y = predicted: matrix = original
    ReDim q(1 To n - 1), full(1 To n), delta(1 To n)
    For k = 1 To 24
        If WallTimeExpired Then Exit Function
        For i = 1 To n - 1: q(i) = y(i): Next i
        mResidualGuideScale = 1# - y(n)
        If Not equations.TryEvaluate(q, False, residual, unused) Then Exit Function
        full(n) = 0#: errorValue = 0#
        For i = 1 To n
            full(n) = full(n) + velocity(i) * (y(i) - predicted(i))
            If i < n Then full(i) = residual(i)
        Next i
        For i = 1 To n: errorValue = GeomMax(errorValue, Abs(full(i))): Next i
        If errorValue <= 0.00000001 Then ResidualArcCorrect = True: Exit Function
        If k > 1 Then
            norm2 = ResidualArcDot(delta, delta)
            If norm2 <= 0# Then Exit Function
            For i = 1 To n - 1
                defect = full(i) - old(i)
                For j = 1 To n: defect = defect - matrix(j, i) * delta(j): Next j
                For j = 1 To n: matrix(j, i) = matrix(j, i) + defect * delta(j) / norm2: Next j
            Next i
        End If
        For i = 1 To n: delta(i) = -full(i): Next i
        If Not mSystem.Solve(matrix, delta, n) Then Exit Function
        old = full
        For i = 1 To n: y(i) = y(i) + delta(i): Next i
    Next k
End Function

' Измеряет угол двух направлений в общих масштабированных координатах (q,s).
Private Function ResidualArcDot(ByRef a() As Double, ByRef b() As Double) As Double
    Dim i As Long, total As Double
    For i = 1 To UBound(a): total = total + a(i) * b(i): Next i
    ResidualArcDot = total
End Function

' Возвращает длину приращения в масштабированных координатах вспомогательной задачи.
Private Function ResidualArcDistance(ByRef a() As Double, ByRef b() As Double) As Double
    Dim i As Long, value As Double, square As Double
    For i = 1 To UBound(a): value = b(i) - a(i): square = square + value * value: Next i
    ResidualArcDistance = Sqr(square)
End Function
