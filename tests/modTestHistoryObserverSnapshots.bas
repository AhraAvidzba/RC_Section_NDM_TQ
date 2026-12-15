Attribute VB_Name = "modTestHistoryObserverSnapshots"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ. Сохранность наблюдённой ветви при изменении исходной коллекции
' ==========================================================================

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Удаление полей и последующая замена массива не должны менять уже наблюдённые состояния.
Public Sub TestHistoryObserverSnapshots(ByVal folder As String)
    Dim observer As New CConcreteCapacityHistoryTest, progress As ICoupledContinuationProgress
    Dim fields As New Collection, trace As New CCoupledLoadTrace, meta As New CResultMeta
    Dim field(1 To 2) As Double, i As Long, selected As Collection, factor As Double, replacement() As Double
    Dim file As Long, width As Long, value As Double, count As Long, fraction As Double, report As Object
    Dim failure As String
    On Error GoTo Failed
    Set progress = observer
    For i = 1 To 3
        field(1) = 2# * i - 1#: field(2) = 2# * i
        fields.Add field: trace.Add 1#, 0.25 * i
    Next i
    progress.Report fields, trace, meta
    fields.Remove 3
    Set trace = trace.CopyPrefix(2)
    progress.Report fields, trace, meta
    Set selected = observer.TestMaterialPath(True, factor)
    TestRequire Not selected Is Nothing, "Не сохранена ветвь до сокращения коллекции."
    TestRequire selected.Count = 3 And factor = 0.75, "Изменились длина либо множитель сохранённой ветви."
    replacement = fields(1): replacement(1) = 999#
    fields.Remove 1: fields.Add replacement, Before:=1
    Set selected = observer.TestMaterialPath(False, factor)
    replacement = selected(1)
    TestRequire selected.Count = 2 And replacement(1) = 1#, "Замена исходного массива изменила наблюдённое поле."
    observer.TestWriteProgress folder
    file = FreeFile: Open folder & "\LongestHistory.bin" For Binary Access Read As #file
    Get #file, , width: TestRequire width = 2, "Неверная ширина сохранённого поля."
    For i = 1 To 6
        Get #file, , value: TestRequire value = CDbl(i), "Изменилось значение в длинной ветви."
    Next i
    TestRequire Seek(file) = LOF(file) + 1, "Лишние данные в снимке полей."
    Close #file: file = 0
    file = FreeFile: Open folder & "\LongestLoadTrace.bin" For Binary Access Read As #file
    Get #file, , count: TestRequire count = 3, "Потеряны нагрузки длинной ветви."
    For i = 1 To count
        Get #file, , fraction: Get #file, , value
        TestRequire fraction = 1# And value = 0.25 * i, "Поле и нагрузка в снимке не согласованы."
    Next i
    TestRequire Seek(file) = LOF(file) + 1, "Лишние данные в снимке нагрузок."
    Close #file: file = 0
    TestCheckBranchFile folder, "Branch0001", Array(1#, 2#, 3#, 4#, 5#, 6#), Array(1#, 0.25, 1#, 0.5, 1#, 0.75)
    TestCheckBranchFile folder, "Branch0002", Array(1#, 2#, 3#, 4#), Array(1#, 0.25, 1#, 0.5)
    progress.Report fields, trace, meta ' Другое поле той же длины должно сохранить отдельный повтор.
    field(1) = 7#: field(2) = 8#: fields.Add field: trace.Add 1#, 1.5
    progress.Report fields, trace, meta ' Точный префикс увеличивает текущую ветвь без её дублирования.
    Set fields = New Collection: Set trace = New CCoupledLoadTrace
    For i = 1 To 4
        field(1) = 999# + 2# * i: field(2) = 1000# + 2# * i
        fields.Add field: trace.Add 0.5, 2# * i
    Next i
    progress.Report fields, trace, meta ' Более длинная история с другими начальными полями не является продолжением.
    progress.Report fields, trace, meta ' Повторный отчёт неизменённого снимка не создаёт ещё одну ветвь.
    Set trace = New CCoupledLoadTrace
    For i = 1 To 4: trace.Add 1#, 3# * i: Next i
    progress.Report fields, trace, meta ' Те же поля с другими множителями составляют самостоятельную историю.
    progress.Report fields, trace, meta
    observer.TestWriteProgress folder
    TestCheckBranchFile folder, "Branch0001", Array(1#, 2#, 3#, 4#, 5#, 6#), Array(1#, 0.25, 1#, 0.5, 1#, 0.75)
    TestCheckBranchFile folder, "Branch0002", Array(1#, 2#, 3#, 4#), Array(1#, 0.25, 1#, 0.5)
    TestCheckBranchFile folder, "Branch0003", Array(999#, 2#, 3#, 4#, 7#, 8#), Array(1#, 0.25, 1#, 0.5, 1#, 1.5)
    TestCheckBranchFile folder, "Branch0004", Array(1001#, 1002#, 1003#, 1004#, 1005#, 1006#, 1007#, 1008#), Array(0.5, 2#, 0.5, 4#, 0.5, 6#, 0.5, 8#)
    TestCheckBranchFile folder, "Branch0005", Array(1001#, 1002#, 1003#, 1004#, 1005#, 1006#, 1007#, 1008#), Array(1#, 3#, 1#, 6#, 1#, 9#, 1#, 12#)
    Dim files As Object: Set files = CreateObject("Scripting.FileSystemObject")
    TestRequire Not files.FileExists(folder & "\Branches\Branch0006.History.bin"), "Неизменённый снимок ошибочно выделен в новую ветвь."
    Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\Probe.txt", True, True)
    report.WriteLine "PASS": report.Close
    Exit Sub
Failed:
    failure = Err.Description
    If file > 0 Then Close #file
    Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\Probe.txt", True, True)
    report.WriteLine "FAIL: " & failure: report.Close
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет обе бинарные матрицы одной ветви, включая короткую историю и каждый множитель нагрузки.
Private Sub TestCheckBranchFile(ByVal folder As String, ByVal label As String, ByVal fields As Variant, ByVal loads As Variant)
    Dim file As Long, count As Long, i As Long, value As Double, failure As String
    On Error GoTo Failed
    file = FreeFile: Open folder & "\Branches\" & label & ".History.bin" For Binary Access Read As #file
    Get #file, , count: TestRequire count = 2, "Неверная ширина отдельной ветви."
    For i = LBound(fields) To UBound(fields)
        Get #file, , value: TestRequire value = CDbl(fields(i)), "Изменилось поле отдельной ветви " & label & "."
    Next i
    TestRequire Seek(file) = LOF(file) + 1, "Лишнее поле отдельной ветви."
    Close #file: file = 0
    file = FreeFile: Open folder & "\Branches\" & label & ".LoadTrace.bin" For Binary Access Read As #file
    Get #file, , count: TestRequire count = (UBound(loads) - LBound(loads) + 1) / 2, "Изменилось число нагрузок отдельной ветви."
    For i = LBound(loads) To UBound(loads)
        Get #file, , value: TestRequire value = CDbl(loads(i)), "Изменилась нагрузка отдельной ветви " & label & "."
    Next i
    TestRequire Seek(file) = LOF(file) + 1, "Лишняя нагрузка отдельной ветви."
    Close #file
    Exit Sub
Failed:
    failure = Err.Description
    If file > 0 Then Close #file
    Err.Raise 5, , failure
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Останавливает проверку при нарушении наблюдаемого контракта снимка.
Private Sub TestRequire(ByVal condition As Boolean, ByVal description As String)
    If Not condition Then Err.Raise 5, "modTestHistoryObserverSnapshots", description
End Sub
