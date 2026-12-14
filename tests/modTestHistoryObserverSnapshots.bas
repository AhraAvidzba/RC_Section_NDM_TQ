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
' Останавливает проверку при нарушении наблюдаемого контракта снимка.
Private Sub TestRequire(ByVal condition As Boolean, ByVal description As String)
    If Not condition Then Err.Raise 5, "modTestHistoryObserverSnapshots", description
End Sub
