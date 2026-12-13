Attribute VB_Name = "modTestCoupledAcceptedOutput"
Option Explicit

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет перенос принятого отклика для вывода в пределах одного запуска.
Public Function TestCoupledAcceptedOutput() As String
    On Error GoTo Failed
    Dim section As New CSectionModel
    section.AddConcreteElement -45#, -30#, 5400#, width:=90#, height:=60#
    section.AddConcreteElement -45#, 30#, 5400#, width:=90#, height:=60#
    section.AddConcreteElement 45#, -30#, 5400#, width:=90#, height:=60#
    section.AddConcreteElement 45#, 30#, 5400#, width:=90#, height:=60#
    Dim operators As New CCoupledElasticState, separate As New CCoupledElasticState
    operators.PrepareModel section, 30000#, 0.2, 1, 1, 5
    separate.PrepareModel section, 30000#, 0.2, 1, 1, 5
    Dim concrete As New CCoupledConcreteResponse, reinforcement As New CCoupledReinforcedResponse
    concrete.Initialize operators.PointCount, 30000#, 0.2, 16#, 30#, 3#, 0.002, 0.12, 80#, 125#
    reinforcement.Initialize operators, concrete, Nothing
    Dim solver As New CCoupledNewtonSolver
    solver.Initialize operators, reinforcement, 30000#
    Dim history As New Collection, different As New Collection, shorter As New Collection, field() As Double
    ReDim field(1 To operators.DegreeCount)
    field(1) = -0.00001
    history.Add field: shorter.Add field
    field(1) = -0.000011
    different.Add field
    field(1) = -0.00002
    history.Add field: different.Add field
    If Not solver.ReplayAcceptedFields(history, history.Count) Then Err.Raise 5, , "Не подготовлена контрольная история."

    Dim outputConcrete As CCoupledConcreteResponse, outputSteel As CCoupledReinforcedResponse, revision As Long
    revision = solver.AcceptedRevision
    If solver.TryUseAcceptedOutput(operators, different, outputConcrete, outputSteel) Then _
        Err.Raise 5, , "Принята изменённая история с тем же конечным полем."
    If solver.TryUseAcceptedOutput(operators, shorter, outputConcrete, outputSteel) Then _
        Err.Raise 5, , "Принят укороченный путь."
    If solver.TryUseAcceptedOutput(separate, history, outputConcrete, outputSteel) Then _
        Err.Raise 5, , "Принята история другого экземпляра операторов."
    If Not solver.TryUseAcceptedOutput(operators, history, outputConcrete, outputSteel) Then _
        Err.Raise 5, , "Точная принятая история не найдена."
    If Not (outputConcrete Is concrete) Or Not (outputSteel Is reinforcement) Or solver.AcceptedRevision <> revision Then _
        Err.Raise 5, , "Чтение заменило владельца или изменило ревизию материала."
    solver.ResetHistory
    If solver.TryUseAcceptedOutput(operators, history, outputConcrete, outputSteel) Then _
        Err.Raise 5, , "Принята история предыдущей подготовки."
    TestCoupledAcceptedOutput = "TOTAL_COUPLED_ACCEPTED_OUTPUT: passed=1; failed=0"
    Exit Function
Failed:
    TestCoupledAcceptedOutput = "TOTAL_COUPLED_ACCEPTED_OUTPUT: passed=0; failed=1; " & Err.Description
End Function
