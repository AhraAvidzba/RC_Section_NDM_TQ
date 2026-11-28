Attribute VB_Name = "modTestCoupledIntegrationError"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ: аналитический контроль индикатора интегрирования
' ==========================================================================
' Проверяет все60 уравнений и6 усилий на полиноме с известной ошибкой Gauss4,
' отсутствие компенсации соседних ошибок и защиту внутренних массивов.

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сопоставляет индикатор с аналитическим интегралом x^8*y^2, не решая нового НДС.
Public Function RunTestCoupledIntegrationError(ByVal folder As String) As String
    On Error GoTo Failed
    Dim passed As Long, fourth As Double, fifth As Double, seventh As Double, exactError As Double
    fourth = TestPolynomialIntegral(4): fifth = TestPolynomialIntegral(5): seventh = TestPolynomialIntegral(7)
    exactError = 256# / 33075# ' Из ортогональности P4: интеграл квадрата монического P4 умножен на интеграл y^2.
    TestRequire Abs(fifth - 4# / 27#) < 0.0000000000001, "Gauss5 не воспроизвёл аналитический интеграл.", passed
    TestRequire Abs((fifth - fourth) - exactError) < 0.0000000000001, "Не совпала аналитическая ошибка Gauss4.", passed
    Dim budget(1 To 2) As Double: budget(1) = 0.002: budget(2) = 0.001
    Dim estimate As New CCoupledIntegrationError: estimate.Initialize 60, budget
    Dim a() As Double, b() As Double, c() As Double, state As Long, component As Long
    ReDim a(1 To 2, 1 To 66): ReDim b(1 To 2, 1 To 66): ReDim c(1 To 2, 1 To 66)
    For component = 1 To 66
        For state = 1 To 2
            a(state, component) = state * component * fourth
            b(state, component) = state * component * fifth
            c(state, component) = state * component * seventh
        Next state
    Next component
    estimate.AddNormalizedCell a, b, c
    Dim low() As Double, high() As Double, errors() As Double
    estimate.CopyTotals low, high, errors
    For component = 1 To 66
        For state = 1 To 2
            TestRequire Abs(errors(state, component) - state * component * exactError) < 0.00000000001, _
                "Не проверена компонента аналитического интеграла.", passed
        Next state
    Next component
    Dim worstState As Long, worstComponent As Long, ratio As Double
    ratio = estimate.MaximumRatio(worstState, worstComponent)
    TestRequire worstState = 2 And worstComponent = 66, "Не найдено определяющее состояние или усилие.", passed
    TestRequire Abs(ratio - 132# * exactError / 0.001) < 0.0000001, "Неверно применён отдельный бюджет состояния.", passed
    For component = 1 To 66
        For state = 1 To 2
            a(state, component) = -a(state, component): b(state, component) = -b(state, component): c(state, component) = -c(state, component)
        Next state
    Next component
    estimate.AddNormalizedCell a, b, c
    estimate.CopyTotals low, high, errors
    For component = 1 To 66
        For state = 1 To 2
            TestRequire Abs(low(state, component)) < 0.00000000001 And Abs(high(state, component)) < 0.00000000001, _
                "Знакопеременные интегралы не сократились.", passed
            TestRequire Abs(errors(state, component) - 2# * state * component * exactError) < 0.00000000001, _
                "Компенсация ошибок участков скрыла погрешность.", passed
        Next state
    Next component
    budget(2) = 100#: errors(2, 66) = 0#: low(2, 66) = 999#
    Dim repeated As Double: repeated = estimate.MaximumRatio(worstState, worstComponent)
    TestRequire Abs(repeated - 2# * ratio) < 0.0000001, "Внешнее изменение массива изменило оценку.", passed
    estimate.CopyTotals low, high, errors
    TestRequire low(2, 66) = 0# And errors(2, 66) > 0#, "Выдан изменяемый внутренний массив.", passed
    TestRequire estimate.CellCount = 2, "Не учтено число обработанных участков.", passed
    RunTestCoupledIntegrationError = "TOTAL_COUPLED_INTEGRATION_ERROR: passed=" & CStr(passed) & "; failed=0"
    Exit Function
Failed:
    RunTestCoupledIntegrationError = "RUNTIME ERROR: " & Err.source & " " & Err.description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Интегрирует заданный полином на квадрате[-1;1]^2 положительным тензорным правилом.
Private Function TestPolynomialIntegral(ByVal order As Long) As Double
    Dim rule As New CCoupledGaussianRule: rule.Initialize order
    Dim i As Long, j As Long, x As Double, y As Double
    For j = 1 To order
        y = 2# * rule.UnitNode(j) - 1#
        For i = 1 To order
            x = 2# * rule.UnitNode(i) - 1#
            TestPolynomialIntegral = TestPolynomialIntegral + 4# * rule.UnitWeight(i) * rule.UnitWeight(j) * x ^ 8 * y ^ 2
        Next i
    Next j
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Останавливает проверку при несовпадении с аналитическим условием.
Private Sub TestRequire(ByVal condition As Boolean, ByVal reason As String, ByRef passed As Long)
    If Not condition Then Err.Raise 5, "modTestCoupledIntegrationError", reason
    passed = passed + 1
End Sub
