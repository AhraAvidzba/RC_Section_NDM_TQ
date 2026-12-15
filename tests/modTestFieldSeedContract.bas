Attribute VB_Name = "modTestFieldSeedContract"
Option Explicit

' Проверяет срок действия и независимость численного старта на настоящем подготовленном решателе.
Public Sub TestRunFieldSeedContract(ByVal solver As CCoupledNewtonSolver, ByVal path As CLoadPathVector, ByVal folder As String)
    Dim original() As Double, returned() As Double, checked() As Double, projection() As Double
    Dim offset() As Double, direction() As Double, factor As Double, use As Double, initialUse As Double
    Dim revision As Long, i As Long, solved As Boolean
    solver.CopyAccepted original: revision = solver.AcceptedRevision: path.Components offset, direction
    ReDim projection(1 To UBound(original)): projection(1) = 1#
    Dim first As New CCoupledFieldPhaseControl, other As New CCoupledFieldPhaseControl
    first.Initialize projection, 0.000001: other.Initialize projection, 0.000001
    Dim log As Object: Set log = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\SeedContract.txt", True, True)

    TestCapture solver, offset, direction, projection, first
    If Not solver.TryCopyFieldSeed(first, returned, factor, use, initialUse) Then Err.Raise 5, , "Не возвращён вычисленный численный старт."
    If UBound(returned) <> UBound(original) Or use < 0# Or initialUse < use Then Err.Raise 5, , "Непригодные координаты численного старта."
    returned(1) = returned(1) + 1#
    solver.CopyAccepted checked
    For i = 1 To UBound(original)
        If checked(i) <> original(i) Then Err.Raise 5, , "Копия численного старта изменила принятое поле."
    Next i
    If solver.AcceptedRevision <> revision Then Err.Raise 5, , "Чтение старта приняло материальный шаг."
    If solver.TryCopyFieldSeed(first, returned, factor, use, initialUse) Then Err.Raise 5, , "Повторно использован уже прочитанный старт."
    log.WriteLine "PASS clone and one-shot lifetime"

    TestCapture solver, offset, direction, projection, first
    If solver.TryCopyFieldSeed(other, returned, factor, use, initialUse) Then Err.Raise 5, , "Чужое условие управления получило численный старт."
    If solver.TryCopyFieldSeed(first, returned, factor, use, initialUse) Then Err.Raise 5, , "Не завершён срок старта после неуспешного чтения."
    log.WriteLine "PASS changed constraint rejected"

    TestCapture solver, offset, direction, projection, first
    solver.DiscardFieldSeed
    If solver.TryCopyFieldSeed(first, returned, factor, use, initialUse) Then Err.Raise 5, , "Отброшенный численный старт использован повторно."
    log.WriteLine "PASS explicit discard"

    TestCapture solver, offset, direction, projection, first
    solver.ResetHistory
    If solver.TryCopyFieldSeed(first, returned, factor, use, initialUse) Then Err.Raise 5, , "Старт пережил смену принятой истории."
    log.WriteLine "PASS reset history"
    On Error Resume Next
    solver.BeginFieldSeed Nothing
    Dim number As Long: number = Err.Number: Err.Clear
    On Error GoTo 0
    If number <> 5 Then Err.Raise 5, , "Не отклонено отсутствующее условие управления."
    log.WriteLine "PASS missing constraint"
    log.WriteLine "PASS": log.Close
End Sub

' Одной настоящей итерации достаточно для вычисления старта; она не обязана решить равновесие.
Private Sub TestCapture(ByVal solver As CCoupledNewtonSolver, ByRef offset() As Double, ByRef direction() As Double, _
        ByRef projection() As Double, ByVal constraint As ICoupledFieldConstraint)
    Dim initial() As Double, found As Double, solved As Boolean
    solver.DiscardStep: solver.CopyAccepted initial
    solver.BeginFieldSeed constraint
    solved = solver.TryDeformationStep(offset, direction, projection, 0.000001, 1#, found, _
        0.0001, 0.000001, 1, initialField:=initial, consistentControl:=True, fieldConstraint:=constraint)
End Sub
