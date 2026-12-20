Attribute VB_Name = "modTestCoupledWindowCore"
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
' Сверяет повтор базиса и его отклонение при смене ограничения с тем же числом строк.
Public Function TestWindowMinimaxBasis() As String
    Const tolerance As Double = 0.000000000001
    Dim solver As New CCoupledMinimaxStep, matrix(1 To 1, 1 To 2) As Double
    Dim residual(1 To 2) As Double, widths(1 To 1) As Double
    Dim planes(1 To 1, 1 To 1) As Double, bounds(1 To 1) As Double
    Dim correction() As Double, predicted As Double
    matrix(1, 1) = 1#: matrix(1, 2) = 1#: residual(1) = 2#
    widths(1) = 3#: planes(1, 1) = -1#: bounds(1) = 1.5
    solver.EnableWindowBasis True
    If Not solver.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, 1, correction, predicted) Then _
        Err.Raise 5, , "Не подтверждён первый ограниченный оптимум."
    If solver.ReusedPreviousBasis Or Abs(correction(1) + 1#) > tolerance Or Abs(predicted - 1#) > tolerance Then _
        Err.Raise 5, , "Неверна первая ограниченная поправка."
    If Not solver.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, 1, correction, predicted) Then _
        Err.Raise 5, , "Не подтверждён повтор ограниченного оптимума."
    If Not solver.ReusedPreviousBasis Or Abs(correction(1) + 1#) > tolerance Or Abs(predicted - 1#) > tolerance Then _
        Err.Raise 5, , "Повтор не воспроизвёл прежний допустимый оптимум."
    bounds(1) = 0.5
    If Not solver.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, 1, correction, predicted) Then _
        Err.Raise 5, , "Не подтверждён оптимум с изменённой границей."
    If solver.ReusedPreviousBasis Or Abs(correction(1) + 0.5) > tolerance Or Abs(predicted - 1.5) > tolerance Then _
        Err.Raise 5, , "Не отклонён старый базис или нарушена новая граница."
    TestWindowMinimaxBasis = "OK"
End Function
