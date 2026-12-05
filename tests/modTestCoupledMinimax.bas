Attribute VB_Name = "modTestCoupledMinimax"
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сопоставляет поправку Excel с независимым оптимумом на фактической матрице.
' Файл содержит два Long (строки, столбцы), затем Double: матрица по строкам,
' невязки, ширины доверительного интервала и эталонная норма.
' Необязательный Planes.bin содержит число плоскостей, их коэффициенты и правые части.
Public Function TestMinimaxPacket(ByVal folder As String) As String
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
        If planeCount < 1 Or planeCount > 128 Then Err.Raise 5, , "Неверное число ограничений шага."
        If LOF(channel) <> 4 + 8 * planeCount * (cols + 1) Then Err.Raise 5, , "Неверная длина ограничений шага."
        ReDim planes(1 To cols, 1 To planeCount), bounds(1 To planeCount)
        Get #channel, , planes: Get #channel, , bounds
        Close #channel: channel = 0
    End If
    started = Timer
    If planeCount = 0 Then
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
    Exit Function
Failed:
    TestMinimaxPacket = "TOTAL_MINIMAX: passed=0; failed=1; " & Err.Description
    If channel <> 0 Then Close #channel
End Function
