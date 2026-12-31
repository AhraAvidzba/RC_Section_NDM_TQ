Attribute VB_Name = "modTestSignedTerminalBound"
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Измеряет нативную проверку на неизменных остатках, весах и проекциях из настоящих расчётов.
Private Declare PtrSafe Function TestReadPerformanceCounter Lib "kernel32" Alias "QueryPerformanceCounter" (ByRef value As Currency) As Long
Private Declare PtrSafe Function TestReadPerformanceFrequency Lib "kernel32" Alias "QueryPerformanceFrequency" (ByRef value As Currency) As Long

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает заданные линейные задачи, проверяет их границы и отдельно измеряет время ядра.
Public Function TestRunSignedTerminalBound(ByVal inputPath As String, ByVal outputPath As String, _
        Optional ByVal expectNarrowSupport As Boolean = True) As String
    Const REPETITIONS As Long = 150
    Dim inputFile As Integer, outputFile As Integer, count As Long, weak As Long, total As Long
    Dim caseIndex As Long, runIndex As Long, i As Long, k As Long, floor As Double, materialWidth As Double
    Dim expectedLower As Double, expectedUpper As Double, lower As Double, upper As Double
    Dim residual() As Double, weights() As Double, resultants(1 To 6) As Double, projection() As Double
    Dim zeroResidual() As Double, zeroResultants(1 To 6) As Double
    Dim resolutionLower As Double, resolutionUpper As Double, referenceLower As Double, referenceUpper As Double
    Dim tickStart As Currency, tickEnd As Currency, frequency As Currency, elapsed As Double
    If TestReadPerformanceFrequency(frequency) = 0 Or frequency <= 0@ Then Err.Raise 5, , "Недоступен точный счётчик времени."
    inputFile = FreeFile
    Open inputPath For Binary Access Read As #inputFile
    Get #inputFile, , count
    If count <= 0 Or count > 1000 Then Err.Raise 5, , "Неверное число тестовых систем."
    outputFile = FreeFile
    Open outputPath For Output As #outputFile
    Print #outputFile, "index" & vbTab & "lower" & vbTab & "upper" & vbTab & "expected_lower" & vbTab & _
        "expected_upper" & vbTab & "seconds" & vbTab & "repeats" & vbTab & "resolution_lower" & vbTab & "resolution_upper"
    For caseIndex = 1 To count
        Get #inputFile, , weak: Get #inputFile, , total
        Get #inputFile, , floor: Get #inputFile, , materialWidth
        Get #inputFile, , expectedLower: Get #inputFile, , expectedUpper
        If total <= weak Or weak < 1 Or total > 4096 Then Err.Raise 5, , "Неверный размер тестовой системы."
        ReDim residual(1 To total), weights(1 To total), projection(1 To weak, 1 To 6)
        For i = 1 To total: Get #inputFile, , residual(i): Next i
        For i = 1 To total: Get #inputFile, , weights(i): Next i
        For k = 1 To 6: Get #inputFile, , resultants(k): Next k
        For k = 1 To 6
            For i = 1 To weak: Get #inputFile, , projection(i, k): Next i
        Next k
        Dim evaluator As New CCoupledSignedTerminalBound
        TestReadPerformanceCounter tickStart
        For runIndex = 1 To REPETITIONS
            If Not evaluator.TryEvaluate(floor, residual, weights, resultants, projection, materialWidth, lower, upper) Then _
                Err.Raise 5, , "Не проверена линейная система №" & CStr(caseIndex) & "."
        Next runIndex
        TestReadPerformanceCounter tickEnd
        elapsed = (tickEnd - tickStart) / frequency
        If lower > expectedLower + 0.000000001 Or upper < expectedUpper - 0.000000001 Or _
                expectedLower - lower > 0.000001 Or upper - expectedUpper > 0.000001 Then _
            Err.Raise 5, , "Расхождение опорных границ на системе №" & CStr(caseIndex) & "."
        ReDim zeroResidual(1 To total)
        If Not evaluator.TryEvaluate(floor, zeroResidual, weights, zeroResultants, projection, 0#, referenceLower, referenceUpper) Then _
            Err.Raise 5, , "Не найдена симметричная опорная граница системы №" & CStr(caseIndex) & "."
        If Not evaluator.TryResolutionFloor(floor, weights, projection, resolutionLower, resolutionUpper) Then _
            Err.Raise 5, , "Не оценена чувствительность касательной системы №" & CStr(caseIndex) & "."
        If Abs(referenceLower + referenceUpper) > 0.000001 Or _
                referenceUpper - resolutionLower > 0.000001 Or Abs(referenceUpper - resolutionUpper) > 0.000001 Then _
            Err.Raise 5, , "Расхождение симметричных границ системы №" & CStr(caseIndex) & "."
        Print #outputFile, CStr(caseIndex) & vbTab & Str$(lower) & vbTab & Str$(upper) & vbTab & Str$(expectedLower) & _
            vbTab & Str$(expectedUpper) & vbTab & Str$(elapsed) & vbTab & CStr(REPETITIONS) & _
            vbTab & Str$(resolutionLower) & vbTab & Str$(resolutionUpper)
    Next caseIndex
    If Seek(inputFile) <> LOF(inputFile) + 1 Then Err.Raise 5, , "Лишние данные после тестовых систем."
    Close #inputFile: Close #outputFile
    If TestNarrowSignedSupport() <> expectNarrowSupport Then Err.Raise 5, , "Неожиданный итог проверки узкой силовой полосы."
    TestCenteredResultantSupport
    TestRunSignedTerminalBound = "OK"
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет аналитические верхние границы с силовой полосой и сохранённой управляющей невязкой.
Private Sub TestCenteredResultantSupport()
    Dim residual(1 To 4) As Double, weights(1 To 4) As Double, resultants(1 To 6) As Double
    Dim projection(1 To 2, 1 To 6) As Double, upper As Double
    Dim evaluator As New CCoupledSignedTerminalBound
    weights(1) = 1#: weights(2) = 1#: weights(3) = 2#: weights(4) = 3#
    projection(1, 1) = 1#: projection(2, 1) = 1#
    residual(4) = 2#
    If Not evaluator.TryCenteredUpper(1#, residual, weights, resultants, projection, upper) Then _
        Err.Raise 5, , "Не найдена симметричная верхняя граница."
    If upper < 9# - 0.000000001 Or upper > 9# + 0.000001 Then _
        Err.Raise 5, , "Сумма слабых остатков ограничена полосой, управляющий вклад должен сохраниться."
    residual(1) = 1.5: resultants(1) = 1.5
    If Not evaluator.TryCenteredUpper(1#, residual, weights, resultants, projection, upper) Then _
        Err.Raise 5, , "Не учтена измеренная слабая невязка."
    If upper < 9.5 - 0.000000001 Or upper > 9.5 + 0.000001 Then _
        Err.Raise 5, , "Силовая полоса не покрывает измеренную невязку."
    resultants(1) = 1.51
    If evaluator.TryCenteredUpper(1#, residual, weights, resultants, projection, upper) Then _
        Err.Raise 5, , "Приняты несовместимые слабые остатки и остатки усилий."
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет ненулевую ширину, меньшую порога улучшения прямого симплекса.
Private Function TestNarrowSignedSupport() As Boolean
    Dim residual(1 To 2) As Double, weights(1 To 2) As Double, resultants(1 To 6) As Double
    Dim projection(1 To 1, 1 To 6) As Double, lower As Double, upper As Double
    Dim evaluator As New CCoupledSignedTerminalBound
    weights(1) = 2#: projection(1, 1) = 1E+13
    If Not evaluator.TryEvaluate(1#, residual, weights, resultants, projection, 0#, lower, upper) Then Exit Function
    If lower > -2E-13 Or upper < 2E-13 Or lower < -1E-11 Or upper > 1E-11 Then _
        Err.Raise 5, , "Неверная граница узкой силовой полосы."
    TestNarrowSignedSupport = True
End Function
