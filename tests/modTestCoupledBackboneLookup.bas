Attribute VB_Name = "modTestCoupledBackboneLookup"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ. Побитовая сверка табличного закона на заданных запросах
' ==========================================================================
' Вход включает ветви, хвосты, узлы и численные границы выбора отрезка.
' Выход содержит обе ординаты и обе производные, затем повтор ординат без производных.

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает независимый двоичный набор и возвращает явный результат без диалогов VBA.
Public Function TestRunCoupledBackboneLookup(ByVal folder As String) As String
    On Error GoTo Failed
    Dim channel As Integer, output As Integer, curves As Long, count As Long, requests As Long
    Dim i As Long, j As Long, floor As Double, strain() As Double, nominal() As Double, effective() As Double
    Dim x As Double, s As Double, q As Double, ds As Double, dq As Double
    Dim branch As CCoupledConcreteBackbone
    channel = FreeFile: Open folder & "\CurveCases.bin" For Binary Access Read As #channel
    Get #channel, , curves
    If curves < 1 Then Err.Raise 5, , "Не заданы тестовые диаграммы."
    output = FreeFile: Open folder & "\Results.bin" For Binary Access Write As #output
    For j = 1 To curves
        Get #channel, , count: Get #channel, , floor
        If count < 2 Then Err.Raise 5, , "Тестовая диаграмма должна содержать хотя бы два узла."
        ReDim strain(1 To count): ReDim nominal(1 To count): ReDim effective(1 To count)
        For i = 1 To count
            Get #channel, , strain(i): Get #channel, , nominal(i): Get #channel, , effective(i)
        Next i
        Set branch = New CCoupledConcreteBackbone
        branch.Initialize strain, nominal, effective, count, floor
        Get #channel, , requests
        If requests < 1 Then Err.Raise 5, , "Не заданы запросы тестовой диаграммы."
        For i = 1 To requests
            Get #channel, , x
            branch.StressesAndSlopes x, s, q, ds, dq
            Put #output, , s: Put #output, , q: Put #output, , ds: Put #output, , dq
            branch.Stresses x, s, q
            Put #output, , s: Put #output, , q
        Next i
    Next j
    If Seek(channel) <> LOF(channel) + 1 Then Err.Raise 5, , "Лишние байты в запросах диаграммы."
    Close #channel: Close #output
    TestRunCoupledBackboneLookup = "TOTAL_COUPLED_BACKBONE: passed=1; failed=0"
    Exit Function
Failed:
    TestRunCoupledBackboneLookup = "TOTAL_COUPLED_BACKBONE: passed=0; failed=1; " & Err.Description
    On Error Resume Next
    Close #channel: Close #output
End Function
