Attribute VB_Name = "modTestASDFlowParity"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ. Полный отклик одного шага ASD на одинаковых двоичных входах
' ==========================================================================
' Проверяются замкнутое и однократное обновления, включая возвращаемые данные отказа.
' Модуль не выбирает предельные нагрузки и не принимает историю за решатель сечения.

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Записывает признак решения, две координаты, два повреждения и три полных тензора.
Public Function TestRunASDFlowParity(ByVal folder As String) As String
    On Error GoTo Failed
    Dim channel As Integer, output As Integer, count As Long, curveIndex As Long, point As Long, i As Long, mode As Long
    Dim floor As Double, strainNodes() As Double, nominalNodes() As Double, effectiveNodes() As Double
    Dim branch As CCoupledConcreteBackbone, tension As CCoupledConcreteBackbone, compression As CCoupledConcreteBackbone
    Dim flow(1 To 2) As CCoupledASDFlow
    channel = FreeFile: Open folder & "\Input.bin" For Binary Access Read As #channel
    For curveIndex = 1 To 2
        Get #channel, , count: Get #channel, , floor
        If count < 2 Then Err.Raise 5, , "Не хватает узлов тестовой ветви ASD."
        ReDim strainNodes(1 To count): ReDim nominalNodes(1 To count): ReDim effectiveNodes(1 To count)
        For i = 1 To count
            Get #channel, , strainNodes(i): Get #channel, , nominalNodes(i): Get #channel, , effectiveNodes(i)
        Next i
        Set branch = New CCoupledConcreteBackbone
        branch.Initialize strainNodes, nominalNodes, effectiveNodes, count, floor
        If curveIndex = 1 Then Set tension = branch Else Set compression = branch
    Next curveIndex
    For mode = 1 To 2
        Set flow(mode) = New CCoupledASDFlow
        flow(mode).Initialize tension, compression, 30000#, 0.2, nativeSingleUpdate:=(mode = 2)
    Next mode
    Dim strain(1 To 6) As Double, oldStrain(1 To 6) As Double, oldEffective(1 To 6) As Double
    Dim effective(1 To 6) As Double, nominal(1 To 6) As Double, plastic(1 To 6) As Double
    Dim oldT As Double, oldC As Double, newT As Double, newC As Double, damageT As Double, damageC As Double
    Dim solved As Boolean, number As Double
    Get #channel, , count
    If count < 1 Then Err.Raise 5, , "Не заданы тестовые материальные входы ASD."
    output = FreeFile: Open folder & "\Result.bin" For Binary Access Write As #output
    For point = 1 To count
        For i = 1 To 6: Get #channel, , strain(i): Next i
        For i = 1 To 6: Get #channel, , oldStrain(i): Next i
        For i = 1 To 6: Get #channel, , oldEffective(i): Next i
        Get #channel, , oldT: Get #channel, , oldC
        For mode = 1 To 2
            solved = flow(mode).TryStep(strain, oldStrain, oldEffective, oldT, oldC, _
                newT, newC, effective, nominal, plastic, damageT, damageC)
            number = Abs(CLng(solved)): Put #output, , number
            Put #output, , newT: Put #output, , newC: Put #output, , damageT: Put #output, , damageC
            For i = 1 To 6: Put #output, , effective(i): Next i
            For i = 1 To 6: Put #output, , nominal(i): Next i
            For i = 1 To 6: Put #output, , plastic(i): Next i
        Next mode
    Next point
    If Seek(channel) <> LOF(channel) + 1 Then Err.Raise 5, , "Лишние байты в тестовых входах ASD."
    Close #channel: Close #output
    TestRunASDFlowParity = "TOTAL_ASD_FLOW_PARITY: passed=1; failed=0"
    Exit Function
Failed:
    TestRunASDFlowParity = "TOTAL_ASD_FLOW_PARITY: passed=0; failed=1; " & Err.Description
    On Error Resume Next
    Close #channel: Close #output
End Function
