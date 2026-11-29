Attribute VB_Name = "modTestCoupledGaugeReduction"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ: фактическая VBA-проверка сокращённых уравнений и восстановления
' ==========================================================================
' Входы содержат синтетическую неспряжённую систему и сохранённую матрицу Qy.
' Результаты записываются для отдельной сверки NumPy, без запуска поиска предела.

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет две дискретизации, точную производную, решение линейной системы и отклонение непригодной структуры.
Public Function TestGaugeReduction(ByVal folder As String) As String
    On Error GoTo Failed
    Dim label As Variant, count As Long
    For Each label In Array("Synthetic", "Qy")
        TestGaugeFixture folder & "\" & CStr(label)
        count = count + 1
    Next label
    TestGaugeReduction = "GAUGE_REDUCTION_PASS;fixtures=" & CStr(count) & ";no_material_history_changed=True"
    Exit Function
Failed:
    Dim message As String, handle As Integer
    message = Err.Source & ": " & Err.Description
    handle = FreeFile: Open folder & "\Failure.txt" For Output As #handle
    Print #handle, message: Close #handle
    Err.Raise 5, "modTestCoupledGaugeReduction", message
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выполняет одну полную проверку с точными линейными связями и независимым численным управлением.
Private Sub TestGaugeFixture(ByVal folder As String)
    Dim handle As Integer, size As Long, testGaugeCount As Long, physical As Long, i As Long, j As Long
    Dim matrix() As Double, original() As Double, origin() As Double, curvature() As Double
    handle = FreeFile: Open folder & "\Input.bin" For Binary Access Read As #handle
    Get #handle, , size: Get #handle, , testGaugeCount
    physical = size - testGaugeCount - 1
    ReDim matrix(1 To size, 1 To size): ReDim original(1 To size): ReDim origin(1 To size): ReDim curvature(1 To size)
    For i = 1 To size
        For j = 1 To size: Get #handle, , matrix(j, i): Next j
    Next i
    For i = 1 To size: Get #handle, , original(i): Next i
    For i = 1 To size: Get #handle, , origin(i): Next i
    For i = 1 To size: Get #handle, , curvature(i): Next i
    Close #handle: handle = 0
    Dim fixture As New CCoupledGaugeTestSystem, reduced As New CCoupledGaugeEquations
    fixture.TestInitialize matrix, original, curvature, physical
    If Not reduced.Prepare(fixture, origin, testGaugeCount) Then Err.Raise 5, , "Исходные независимые связи отклонены."
    Dim equations As ICoupledEquationSystem: Set equations = reduced
    Dim coordinates() As Double, residual() As Double, tangent() As Double, full() As Double
    Dim plus() As Double, minus() As Double, upper() As Double, lower() As Double, unused() As Double
    Dim difference As Double, relativeDifference As Double, stepSize As Double, normalization As Double
    ReDim coordinates(1 To reduced.Count)
    For i = 1 To reduced.Count: coordinates(i) = 0.0001 * Sin(i * 0.713): Next i
    If Not equations.TryEvaluate(coordinates, True, residual, tangent) Then Err.Raise 5, , "Сокращённый отклик недоступен."
    stepSize = 0.000001
    For j = 1 To reduced.Count
        plus = coordinates: minus = coordinates
        plus(j) = plus(j) + stepSize: minus(j) = minus(j) - stepSize
        If Not equations.TryEvaluate(plus, False, upper, unused) Then Err.Raise 5, , "Верхняя разностная проба недоступна."
        If Not equations.TryEvaluate(minus, False, lower, unused) Then Err.Raise 5, , "Нижняя разностная проба недоступна."
        For i = 1 To reduced.Count
            difference = Abs((upper(i) - lower(i)) / (2# * stepSize) - tangent(j, i))
            normalization = GeomMax(1#, Abs(tangent(j, i)))
            relativeDifference = GeomMax(relativeDifference, difference / normalization)
        Next i
    Next j
    If relativeDifference > 0.000001 Then Err.Raise 5, , "Производная сокращённых уравнений не совпала с полной разностью."
    If Not reduced.TryMap(coordinates, full) Then Err.Raise 5, , "Полное поле не восстановлено."
    Dim fullEquations As ICoupledEquationSystem: Set fullEquations = fixture
    Dim fullResidual() As Double
    If Not fullEquations.TryEvaluate(full, False, fullResidual, unused) Then Err.Raise 5, , "Полный восстановленный отклик недоступен."
    handle = FreeFile: Open folder & "\Output.bin" For Binary Access Write As #handle
    TestWriteVector handle, coordinates: TestWriteVector handle, full
    TestWriteVector handle, residual: TestWriteVector handle, fullResidual
    TestWriteMatrix handle, tangent
    Put #handle, , relativeDifference
    Close #handle: handle = 0
    Erase coordinates: ReDim coordinates(1 To reduced.Count)
    Dim rightHandSide() As Double, linear As New CCoupledLinearSystem
    If Not equations.TryEvaluate(coordinates, True, residual, tangent) Then Err.Raise 5, , "Нулевая проба недоступна."
    rightHandSide = residual
    For i = 1 To reduced.Count: rightHandSide(i) = -rightHandSide(i): Next i
    If Not linear.Solve(tangent, rightHandSide, reduced.Count) Then Err.Raise 5, , "Сокращённая линейная система вырождена."
    If Not reduced.TryMap(rightHandSide, full) Then Err.Raise 5, , "Линейная поправка не восстановлена."
    handle = FreeFile: Open folder & "\LinearSolution.bin" For Binary Access Write As #handle
    TestWriteVector handle, full: Close #handle: handle = 0
    Dim bad As CCoupledGaugeEquations
    matrix(physical + 1, physical + 1) = 1#
    fixture.TestInitialize matrix, original, curvature, physical
    Set bad = New CCoupledGaugeEquations
    If bad.Prepare(fixture, origin, testGaugeCount) Then Err.Raise 5, , "Ненулевой блок служебных связей не отклонён."
    matrix(physical + 1, physical + 1) = 0#
    For i = 1 To size: matrix(i, physical + 2) = matrix(i, physical + 1): Next i
    fixture.TestInitialize matrix, original, curvature, physical
    Set bad = New CCoupledGaugeEquations
    If bad.Prepare(fixture, origin, testGaugeCount) Then Err.Raise 5, , "Линейно зависимые связи не отклонены."
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет длину и отдельные Double без описателей массива VBA.
Private Sub TestWriteVector(ByVal handle As Integer, ByRef values() As Double)
    Dim size As Long, i As Long: size = UBound(values)
    Put #handle, , size
    For i = 1 To size: Put #handle, , values(i): Next i
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет размеры и строки матрицы с явным учётом столбцового первого индекса.
Private Sub TestWriteMatrix(ByVal handle As Integer, ByRef values() As Double)
    Dim columns As Long, rows As Long, i As Long, j As Long
    columns = UBound(values, 1): rows = UBound(values, 2)
    Put #handle, , columns: Put #handle, , rows
    For i = 1 To rows
        For j = 1 To columns: Put #handle, , values(j, i): Next j
    Next i
End Sub
