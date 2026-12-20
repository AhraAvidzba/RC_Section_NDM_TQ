Attribute VB_Name = "modTestCoupledMinimax"
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет исключение множителя нагрузки, точную производную и вырожденное направление.
Public Function TestLoadMinimaxProjection() As String
    Const tolerance As Double = 0.000000000001
    Dim projection As New CCoupledLoadMinimaxProjection
    Dim slope(1 To 3) As Double, raw(1 To 3) As Double, matrix(1 To 2, 1 To 3) As Double
    Dim residual() As Double, tangent() As Double, shift As Double
    slope(1) = 2#: slope(2) = -1#
    raw(1) = 6#: raw(2) = 2#: raw(3) = -1#
    matrix(1, 1) = 9#: matrix(1, 2) = -3#: matrix(1, 3) = 4#
    matrix(2, 1) = slope(1): matrix(2, 2) = slope(2)
    If Not projection.Prepare(slope, 1) Then Err.Raise 5, , "Не построена проекция двух активных строк."
    If Not projection.TryReduce(raw, True, matrix, residual, tangent, shift) Then Err.Raise 5, , "Не найдено пересечение интервалов."
    If projection.ResidualCount <> 2 Or residual(1) <> -1# Or Abs(residual(2) - 10# / 3#) > tolerance Then _
        Err.Raise 5, , "Не совпали неизменная строка и норма пары."
    If Abs(shift + 4# / 3#) > tolerance Or Abs(tangent(1, 2) - 1#) > tolerance Or tangent(1, 1) <> 4# Then _
        Err.Raise 5, , "Не совпали восстановленная нагрузка или проецированная касательная."

    raw(3) = 5#
    If Not projection.TryReduce(raw, False, matrix, residual, tangent, shift) Then Err.Raise 5, , "Не найден интервал оптимальной нагрузки."
    If residual(1) <> 5# Or Abs(shift + 2#) > tolerance Then Err.Raise 5, , "Не сохранена оценка внутри оптимального интервала."
    slope(2) = 0#: matrix(2, 2) = 0#
    If Not projection.Prepare(slope, 1) Then Err.Raise 5, , "Не построена проекция единственной активной строки."
    If Not projection.TryReduce(raw, False, matrix, residual, tangent, shift) Then Err.Raise 5, , "Не исключена единственная активная строка."
    If projection.ResidualCount <> 2 Or residual(1) <> 2# Or residual(2) <> 5# Or shift <> -3# Then _
        Err.Raise 5, , "Не совпали постоянные строки или нагрузка."
    slope(1) = 0#
    If projection.Prepare(slope, 1) Or projection.ResidualCount <> 0 Then Err.Raise 5, , "Принято нулевое направление нагрузки."
    TestLoadMinimaxProjection = "OK"
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сопоставляет поправку Excel с независимым оптимумом на фактической матрице.
' Файл содержит два Long (строки, столбцы), затем Double: матрица по строкам,
' невязки, ширины доверительного интервала и эталонная норма.
' Необязательный Planes.bin содержит число плоскостей, их коэффициенты и правые части.
Public Function TestMinimaxPacket(ByVal folder As String, Optional ByVal verifyResume As Boolean = False, _
        Optional ByVal delayedRows As Boolean = False) As String
    On Error GoTo Failed
    Dim channel As Integer, rows As Long, cols As Long, i As Long, j As Long
    Dim matrix() As Double, residual() As Double, widths() As Double, correction() As Double
    Dim expected As Double, predicted As Double, started As Double, seconds As Double
    Dim solver As New CCoupledMinimaxStep, actual As Double, maximum As Double, count As Long
    Dim originalNorm As Double, reduced As Boolean
    channel = FreeFile: Open folder & "\LP.bin" For Binary Access Read As #channel
    Get #channel, , rows: Get #channel, , cols
    If rows < 1 Or rows > 1000 Or cols < 1 Or cols > 1000 Then Err.Raise 5, , "Неверные размеры линейной задачи."
    If LOF(channel) <> 8 + 8 * (rows * cols + rows + cols + 1) Then Err.Raise 5, , "Неверная длина линейной задачи."
    ReDim matrix(1 To cols, 1 To rows): ReDim residual(1 To rows): ReDim widths(1 To cols)
    For i = 1 To rows
        For j = 1 To cols
            Get #channel, , matrix(j, i)
        Next j
    Next i
    Get #channel, , residual: Get #channel, , widths: Get #channel, , expected
    Close #channel: channel = 0
    Dim planeCount As Long, planes() As Double, bounds() As Double
    If Len(Dir$(folder & "\Planes.bin")) > 0 Then
        channel = FreeFile: Open folder & "\Planes.bin" For Binary Access Read As #channel
        Get #channel, , planeCount
        If planeCount < 1 Then Err.Raise 5, , "Неверное число ограничений шага."
        If LOF(channel) <> 4# + 8# * planeCount * (cols + 1) Then Err.Raise 5, , "Неверная длина ограничений шага."
        ReDim planes(1 To cols, 1 To planeCount), bounds(1 To planeCount)
        Get #channel, , planes: Get #channel, , bounds
        Close #channel: channel = 0
    End If
    started = Timer
    If delayedRows And planeCount > 0 Then
        reduced = TestMinimizeDelayedRows(solver, matrix, residual, widths, planes, bounds, correction, predicted, folder)
    ElseIf planeCount = 0 Then
        reduced = solver.TryMinimize(matrix, residual, widths, correction, predicted)
    Else
        reduced = solver.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, planeCount, correction, predicted)
    End If
    For i = 1 To rows
        originalNorm = GeomMax(originalNorm, Abs(residual(i)))
    Next i
    If expected = originalNorm Then
        If reduced Then Err.Raise 5, , "При оптимальном нулевом шаге заявлено улучшение."
        ReDim correction(1 To cols): predicted = originalNorm
    ElseIf Not reduced Then
        Err.Raise 5, , "Линейный оптимум не подтверждён."
    End If
    seconds = Timer - started: If seconds < 0# Then seconds = seconds + 86400#
    count = solver.PivotCount
    For i = 1 To rows
        actual = residual(i)
        For j = 1 To cols
            If widths(j) >= 0# And Abs(correction(j)) > widths(j) Then Err.Raise 5, , "Превышена ширина шага."
            actual = actual + matrix(j, i) * correction(j)
        Next j
        maximum = GeomMax(maximum, Abs(actual))
    Next i
    If Abs(maximum - predicted) > 0.00000001 * (1# + maximum) Then Err.Raise 5, , "Неверная возвращённая норма."
    If Abs(maximum - expected) > 0.0000001 * (1# + expected) Then Err.Raise 5, , "Оптимум отличается от эталона."
    If verifyResume And planeCount = 0 And reduced Then
        TestVerifyResumedMinimax matrix, residual, widths, originalNorm, correction, predicted, count
    End If
    Dim planeMagnitude As Double
    For i = 1 To planeCount
        actual = 0#: planeMagnitude = Abs(bounds(i))
        For j = 1 To cols
            actual = actual + planes(j, i) * correction(j)
            planeMagnitude = planeMagnitude + Abs(planes(j, i) * correction(j))
        Next j
        If actual - bounds(i) > 0.0000001 * planeMagnitude Then Err.Raise 5, , "Нарушена односторонняя граница."
    Next i
    channel = FreeFile: Open folder & "\Step.bin" For Binary Access Write As #channel
    Put #channel, , count: Put #channel, , seconds: Put #channel, , maximum: Put #channel, , correction
    Close #channel: channel = 0
    TestMinimaxPacket = "TOTAL_MINIMAX: passed=1; failed=0"
    If verifyResume And planeCount = 0 And reduced Then TestMinimaxPacket = TestMinimaxPacket & "; resumed=1"
    Exit Function
Failed:
    TestMinimaxPacket = "TOTAL_MINIMAX: passed=0; failed=1; " & Err.Description
    If channel <> 0 Then Close #channel
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Дополняет текущий базис нарушенными неравенствами и проверяет полный набор на каждом решении.
Private Function TestMinimizeDelayedRows(ByRef solver As CCoupledMinimaxStep, ByRef matrix() As Double, _
        ByRef residual() As Double, ByRef widths() As Double, ByRef planes() As Double, ByRef bounds() As Double, _
        ByRef correction() As Double, ByRef predicted As Double, ByVal folder As String) As Boolean
    Dim reserve As New CCoupledMinimaxStep, previous As CCoupledMinimaxStep, reserveUsed As Boolean
    Dim active() As Double, limits() As Double, violations() As Double, included() As Boolean
    Dim count As Long, plane As Long, column As Long, nextPlane As Long, batch As Long, previousCount As Long
    Dim violation As Double, worst As Double, channel As Long, passes As Long
    ReDim active(1 To UBound(widths), 1 To UBound(bounds)), limits(1 To UBound(bounds))
    ReDim violations(1 To UBound(bounds)), included(1 To UBound(bounds))
    If Not solver.TryMinimize(matrix, residual, widths, correction, predicted) Then Exit Function
    Do
        passes = passes + 1
        For plane = 1 To UBound(bounds)
            violation = -bounds(plane)
            For column = 1 To UBound(widths)
                violation = violation + planes(column, plane) * correction(column)
            Next column
            If included(plane) And violation > 0.000000001 Then Exit Function
            violations(plane) = violation
        Next plane
        previousCount = count
        For batch = 1 To 24
            worst = 0.000000001: nextPlane = 0
            For plane = 1 To UBound(bounds)
                If Not included(plane) And violations(plane) > worst Then
                    nextPlane = plane: worst = violations(plane)
                End If
            Next plane
            If nextPlane = 0 Then Exit For
            count = count + 1: included(nextPlane) = True: limits(count) = bounds(nextPlane)
            For column = 1 To UBound(widths): active(column, count) = planes(column, nextPlane): Next column
        Next batch
        If count = previousCount Then Exit Do
        If Not solver.TryExtendConstrainedWithReserve(reserve, matrix, residual, widths, active, limits, count, _
            correction, predicted, reserveUsed) Then Exit Function
        If reserveUsed Then Set previous = solver: Set solver = reserve: Set reserve = previous
    Loop
    channel = FreeFile: Open folder & "\DelayedRows.csv" For Output As #channel
    Write #channel, passes, count, UBound(bounds)
    Close #channel
    TestMinimizeDelayedRows = True
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет допустимость промежуточного решения и совпадение поправки после возобновления.
Private Sub TestVerifyResumedMinimax(ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByVal originalNorm As Double, ByRef optimum() As Double, ByVal optimalNorm As Double, ByVal optimalPivots As Long)
    Dim solver As New CCoupledMinimaxStep, correction() As Double, predicted As Double
    Dim target As Double, paused As Boolean, actual As Double, maximum As Double, i As Long, j As Long
    target = optimalNorm + 0.5 * (originalNorm - optimalNorm)
    If Not solver.TryMinimize(matrix, residual, widths, correction, predicted, target, paused) Or Not paused Then _
        Err.Raise 5, , "Не получена промежуточная минимаксная поправка."
    For i = 1 To UBound(residual)
        actual = residual(i)
        For j = 1 To UBound(widths)
            If widths(j) >= 0# And Abs(correction(j)) > widths(j) Then Err.Raise 5, , "Нарушена ширина промежуточного шага."
            actual = actual + matrix(j, i) * correction(j)
        Next j
        maximum = GeomMax(maximum, Abs(actual))
    Next i
    If Abs(maximum - predicted) > 0.00000001 * (1# + maximum) Or maximum > target + 0.00000002 * originalNorm Then _
        Err.Raise 5, , "Промежуточный шаг не подтвердил прогноз нормированной невязки."
    If Not solver.ResumeMinimize(matrix, residual, widths, correction, predicted) Then _
        Err.Raise 5, , "После возобновления оптимум не подтверждён."
    If predicted <> optimalNorm Or solver.PivotCount <> optimalPivots Then _
        Err.Raise 5, , "Возобновление изменило норму или число перестановок базиса."
    For j = 1 To UBound(optimum)
        If correction(j) <> optimum(j) Then Err.Raise 5, , "Возобновление изменило координату оптимальной поправки."
    Next j
End Sub
