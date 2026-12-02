Attribute VB_Name = "modTestComponentLoadPaths"
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Перед расчётом получает путь из фактической строки таблицы нагрузок испытательной книги.
Public Function TestRunComponentCapacityPath(ByVal folder As String) As String
    On Error GoTo Failed
    Dim f As Integer, i As Long, code As Long, components(1 To 6) As Double
    f = FreeFile: Open folder & "\Input.bin" For Binary Access Read As #f
    For i = 1 To 6: Get #f, , components(i): Next i
    Get #f, , code: Close #f: f = 0
    Dim path As String: path = TestReadComponentPath(code - 64, components)
    TestRunComponentCapacityPath = TestRunConcreteCapacityPath(folder, path)
    Exit Function
Failed:
    Dim description As String: description = Err.Description
    On Error Resume Next
    If f <> 0 Then Close #f
    TestRunComponentCapacityPath = "RUNTIME ERROR: " & description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Пропускает строку контрольной копии Config через тот же блочный ввод, что и кнопка расчёта.
Public Function TestReadComponentPath(ByVal mask As Long, ByRef components() As Double, _
        Optional ByVal zeroForFixed As Boolean = False) As String
    If mask < 1 Or mask > 63 Then Err.Raise 5, , "Для контрольного пути требуется от одной до шести компонент."
    Dim table As Object: Set table = ThisWorkbook.Names("rngLoadCombinations").RefersToRange.Resize(2)
    If table.Columns.Count <> 15 Then Err.Raise 5, , "Тест ожидает 15 столбцов в rngLoadCombinations."
    Dim i As Long, values(1 To 1, 1 To 15) As Variant
    values(1, 1) = "TEST-MASK-" & CStr(mask): values(1, 5) = "ULS(I)"
    For i = 1 To 6
        If i <= 3 Then
            values(1, i + 1) = components(i)
        Else
            values(1, i + 3) = components(i)
        End If
        If (mask And CLng(2 ^ (i - 1))) <> 0 Then
            values(1, i + 9) = 1
        ElseIf zeroForFixed Then
            values(1, i + 9) = 0
        End If
    Next i
    table.Rows(2).Value2 = values
    Dim reader As New CLoadCombinationReader, batch As New CBatchSectionCalculator
    reader.LoadFromRange table, batch
    If batch.Count <> 1 Then Err.Raise 5, , "Непустое контрольное сочетание пропущено."
    If Not batch.OriginalLoadsAvailable(1) Then Err.Raise 5, , "Положительный набор не принят при чтении сочетания."
    Dim torque As Double, qx As Double, qy As Double
    batch.OriginalSpatialLoads 1, torque, qx, qy
    If batch.OriginalN(1) <> components(1) Or batch.OriginalMx(1) <> components(2) Or batch.OriginalMy(1) <> components(3) Or _
        torque <> components(4) Or qx <> components(5) Or qy <> components(6) Then Err.Raise 5, , "В таблице сочетаний перепутаны усилия."
    TestReadComponentPath = batch.InputLoadPath(1)
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Независимо вычисляет силовой винт по шести отметкам и проверяет каждое его значение на нескольких множителях.
Public Function TestAllComponentLoadPaths() As String
    On Error GoTo Failed
    Dim components(1 To 6) As Double
    components(1) = -100000#: components(2) = -8000000#: components(3) = 3000000#
    components(4) = 1000000#: components(5) = 12000#: components(6) = -9000#
    Dim loads As New CSectionLoadState, descriptor As New CLoadPathDescriptor, trajectory As CLoadPathVector
    Const refX As Double = 15#, refY As Double = -20#, targetX As Double = -7#, targetY As Double = 11#
    loads.Initialize components(1), components(2), components(3), refX, refY
    loads.SetSpatialComponents components(4), components(5), components(6)
    Dim mask As Long, useZero As Long, path As String, factor As Variant, i As Long, checks As Long
    Dim expected(1 To 6) As Double, actual() As Double
    For mask = 1 To 63
        For useZero = 0 To 1
            path = TestReadComponentPath(mask, components, CBool(useZero))
            If descriptor.ComponentMaskForKey(path) <> mask Then Err.Raise 5, , "Прочитана другая маска " & CStr(mask)
            descriptor.InitializeFromLoadState path, loads
            Set trajectory = descriptor.SpatialVectorAboutPoint(loads, targetX, targetY)
            For Each factor In Array(0#, 0.25, 1#, 2.25)
                For i = 1 To 6
                    expected(i) = components(i)
                    If (mask And CLng(2 ^ (i - 1))) <> 0 Then expected(i) = expected(i) * factor
                Next i
                expected(2) = expected(2) + (refY - targetY) * expected(1)
                expected(3) = expected(3) + (refX - targetX) * expected(1)
                expected(4) = expected(4) + (refX - targetX) * expected(6) - (refY - targetY) * expected(5)
                trajectory.TargetSix CDbl(factor), actual
                For i = 1 To 6
                    If actual(i) <> expected(i) Then Err.Raise 5, , "Ошибка компоненты " & CStr(i) & ", маска " & CStr(mask) & ", множитель " & CStr(factor)
                    checks = checks + 1
                Next i
            Next factor
        Next useZero
    Next mask
    Dim table As Object: Set table = ThisWorkbook.Names("rngLoadCombinations").RefersToRange.Resize(2)
    Dim value As Variant, reader As New CLoadCombinationReader, batch As CBatchSectionCalculator
    For Each value In Array(Empty, 0, -1, 2, 0.5, "abc", CVErr(xlErrValue))
        table.Cells(2, 10).Resize(1, 6).ClearContents
        table.Cells(2, 10).Value2 = value
        Set batch = New CBatchSectionCalculator: reader.LoadFromRange table, batch
        If batch.Count <> 1 Then Err.Raise 5, , "Не сохранена ошибочная входная строка."
        If batch.OriginalLoadsAvailable(1) Then Err.Raise 5, , "Некорректный набор компонент принят как пригодный."
        checks = checks + 1
    Next value
    TestAllComponentLoadPaths = "TOTAL_COMPONENT_PATHS: passed=" & CStr(checks) & "; failed=0"
    Exit Function
Failed:
    TestAllComponentLoadPaths = "RUNTIME ERROR: " & Err.Description
End Function
