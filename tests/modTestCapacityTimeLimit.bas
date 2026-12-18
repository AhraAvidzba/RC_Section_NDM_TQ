Attribute VB_Name = "modTestCapacityTimeLimit"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ. Классификация срока, повтор с нулевой историей и чтение снимка
' ==========================================================================

#If VBA7 Then
Private Declare PtrSafe Sub TestSleep Lib "kernel32" Alias "Sleep" (ByVal milliseconds As Long)
#Else
Private Declare Sub TestSleep Lib "kernel32" Alias "Sleep" (ByVal milliseconds As Long)
#End If

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет раннюю остановку, выбор большей подтверждённой нагрузки и совместимость статусов.
Public Function TestCapacityTimeLimitContract() As String
    On Error GoTo Failed
    Dim policy As New CResultStatusPolicy, meta As New CResultMeta, analysis As New CCoupledSectionAnalysis
    Dim first As New CCapacityResult, repeated As New CCapacityResult, selected As CCapacityResult
    Dim parsed As String, retainedSteel As Boolean, field() As Double
    meta.SetResult rsNumericalFailure, rcNumericalFailure, rkCapacity, "Обычная несходимость."
    first.InitializeCoupledUnresolved meta, "LambdaQx", 2.5
    If first.Status <> "NumFail" Then Err.Raise 5, , "Потерян статус численной несходимости."
    meta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, "Лимит 240 с после пика."
    repeated.InitializeCoupledUnresolved meta, "LambdaQx"
    If repeated.HasConfirmedLowerBound Or repeated.CopyTimeOutLoad(field) Then Err.Raise 5, , "Выдано невычисленное равновесие."
    Set selected = analysis.CompleteCapacityRetry(first, repeated, "Проверка повтора. ", True)
    If selected.Status <> "TimeOut" Or selected.ResultMeta.ResultCode <> rcTimeLimitReached Then Err.Raise 5, , "Потеряна причина остановки повтора."
    If Not selected.HasConfirmedLowerBound Or selected.ConfirmedLowerLambda <> 2.5 Then Err.Raise 5, , "Потеряна большая граница первой попытки."
    If selected.ResultMeta.resultComment <> "Остановлен повтор. Лимит 240 с после пика; сохранена граница первой попытки." Then _
        Err.Raise 5, , "Этап остановки повторного расчёта ошибочно отнесён к сохранённой первой ветви."
    If selected.HasUltimatePoint Or selected.ReserveFactor <> 0# Or selected.LambdaCapacity <> 0# Then Err.Raise 5, , "Неподтверждённая несущая способность."
    If policy.IsFinished(selected.Status) Or Not policy.MetaRequiresAttention(selected.ResultMeta) Then Err.Raise 5, , "Неверная интерпретация незавершённого расчёта."
    If Not TryReadSnapshotStatus("timeout", parsed) Or parsed <> "TimeOut" Then Err.Raise 5, , "Статус не читается из снимка."
    If Not TryReadSnapshotStateResultCode("TIME_LIMIT_REACHED", parsed, retainedSteel) Or retainedSteel Then Err.Raise 5, , "Код времени не читается из снимка."
    If TryReadSnapshotStateResultCode("TIME_LIMIT_REACHED", "NumFail", retainedSteel) Then Err.Raise 5, , "Перепутаны коды времени и несходимости."
    Dim zeroBoundary As New CCapacityResult, unresolved As New CCapacityResult
    meta.SetResult rsNumericalFailure, rcNumericalFailure, rkCapacity, "Численная несходимость."
    unresolved.InitializeCoupledUnresolved meta, "LambdaQx", 2.5
    meta.SetResult rsNumericalFailure, rcLoadPathReturnedToZero, rkCapacity, "Достигнута граница пути."
    zeroBoundary.InitializeCoupledUnresolved meta, "LambdaQx", 2.5
    If Not analysis.KeepConfirmedCapacityAttempt(zeroBoundary, unresolved) Or analysis.KeepConfirmedCapacityAttempt(unresolved, zeroBoundary) Then _
        Err.Raise 5, , "При равных нагрузках утрачено решённое граничное состояние."
    If zeroBoundary.HasUltimatePoint Or zeroBoundary.Status <> "NumFail" Then Err.Raise 5, , "Граница пути ошибочно стала физическим пределом."
    If Not TryReadSnapshotStateResultCode(ResultCodeToText(rcLoadPathReturnedToZero), "NumFail", retainedSteel) Or retainedSteel Then _
        Err.Raise 5, , "Не читается причина остановки на границе пути."
    If TryReadSnapshotStateResultCode(ResultCodeToText(rcLoadPathReturnedToZero), "OK", retainedSteel) Then _
        Err.Raise 5, , "Несовместимый статус на границе пути."
    Dim normal As New CCoupledSearchAccuracy, fast As New CCoupledSearchAccuracy, shorter As New CCoupledSearchAccuracy
    normal.Initialize 0.1: fast.Initialize 0.1, stopAtFirstPeak:=True
    shorter.Initialize 0.1, stopAtFirstPeak:=True, fullBranchSeconds:=1.5
    If normal.MaximumSearchSeconds <> 240# Or fast.MaximumSearchSeconds <> 120# Or shorter.MaximumSearchSeconds <> 1.5 Then _
        Err.Raise 5, , "Неверен общий бюджет времени."
    TestCalculationBudgetPhases
    TestFixedQuadratureCalculationBudget analysis
    TestMaterialEndRetryContext
    TestUnresolvedStopComment
    TestRecoveredLoadStopStage
    TestCapacityTimeLimitContract = "TOTAL CAPACITY TIME CONTRACT: passed=1; failed=0"
    Exit Function
Failed:
    TestCapacityTimeLimitContract = "RUNTIME ERROR: " & Err.Description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет стадию остановки при спаде, частичном восстановлении и новом максимуме за несколько малых шагов.
Private Sub TestRecoveredLoadStopStage()
    Dim trace As New CCoupledLoadTrace, fast As New CCoupledSearchAccuracy
    Dim peak As Double, declined As Boolean, descending As Boolean, comment As String
    fast.Initialize 0.1, stopAtFirstPeak:=True
    trace.Add 0.5, 200#: trace.Add 1#, 100#: trace.Add 1#, 90#
    trace.ReadAcceptedStage 0.001, peak, declined, descending
    If peak <> 100# Or Not declined Or Not descending Then Err.Raise 5, , "Утрачена нисходящая стадия принятой ветви."
    trace.Add 1#, 99#: trace.Add 1#, 100.4
    trace.ReadAcceptedStage 0.001, peak, declined, descending
    If peak <> 100.4 Or Not declined Or descending Then Err.Raise 5, , "Промежуточный рост ошибочно завершил спад."
    trace.Add 1#, 100.9
    trace.ReadAcceptedStage 0.001, peak, declined, descending
    comment = fast.UnfinishedComment("Лимит 120 с", declined, descending, False)
    If peak <> 100.9 Or declined Or descending Or comment <> "Лимит 120 с: пик не подтверждён." Then _
        Err.Raise 5, , "Новый максимум ошибочно обозначен как остановка после пика."
    trace.Add 1#, 99#
    trace.ReadAcceptedStage 0.001, peak, declined, descending
    If peak <> 100.9 Or Not declined Or Not descending Then Err.Raise 5, , "Повторный спад с нового максимума пропущен."
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет замену причины после сравнения двух ветвей без выдачи неподтверждённой несущей способности.
Private Sub TestUnresolvedStopComment()
    Dim result As New CCapacityResult, meta As New CResultMeta, reason As String
    meta.SetResult rsNumericalFailure, rcNumericalFailure, rkCapacity, "Материальный конец; пик не подтверждён."
    result.InitializeCoupledUnresolved meta, "LambdaMxT", 14#, materialEndObserved:=True
    reason = "NumFail: подтверждённые нагрузки двух попыток не согласуются с точностью поиска."
    result.StoreCoupledStopComment reason
    If result.ResultMeta.ResultComment <> reason Or result.LimitState <> reason Then _
        Err.Raise 5, , "Сводка и подробная причина остановки расходятся после сравнения ветвей."
    If InStr(result.ResultMeta.DiagnosticDetails, meta.ResultComment) = 0 Then _
        Err.Raise 5, , "Утрачена подробность первой остановки."
    If result.Status <> "NumFail" Or result.HasUltimatePoint Or Not result.HasUnresolvedMaterialEnd Or _
            Not result.HasConfirmedLowerBound Or result.ConfirmedLowerLambda <> 14# Then _
        Err.Raise 5, , "Замена пояснения изменила численный результат или его подтверждённость."
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет сохранение материального факта выбранной ветви без появления неподтверждённой несущей способности.
Private Sub TestMaterialEndRetryContext()
    Dim analysis As New CCoupledSectionAnalysis, first As New CCapacityResult, repeated As New CCapacityResult
    Dim meta As New CResultMeta, selected As CCapacityResult, trace As New CCoupledLoadTrace
    Dim formatter As New CCoupledSearchAccuracy, normal As New CCoupledSearchAccuracy
    normal.Initialize 0.1
    If normal.UnfinishedComment("NumFail", True, True, False, materialAwaitingPeak:=True) <> _
            formatter.MaterialEndAwaitingPeakComment("NumFail", True, True) Then _
        Err.Raise 5, , "Изменён существующий текст материальной остановки."
    trace.Add 1#, 2.5: trace.Add 1#, 1.5
    meta.SetResult rsNumericalFailure, rcNumericalFailure, rkCapacity, "Материальный конец; пик не подтверждён."
    first.InitializeCoupledUnresolved meta, "LambdaQy", 2.5, materialEndObserved:=True
    If Not first.HasUnresolvedMaterialEnd Or first.HasMaterialLimitPoint Or first.HasUltimatePoint Then _
        Err.Raise 5, , "Диагностический факт ошибочно стал подтверждённой несущей способностью."
    meta.SetResult rsTimeOut, rcTimeLimitReached, rkCapacity, "Лимит: предел деформаций не достигнут."
    repeated.InitializeCoupledUnresolved meta, "LambdaQy", 1#
    Set selected = analysis.CompleteCapacityRetry(first, repeated, "Проверка материального контекста. ", True, trace)
    If Not selected Is first Or selected.Status <> "TimeOut" Or selected.ConfirmedLowerLambda <> 2.5 Or _
            Not selected.HasUnresolvedMaterialEnd Then Err.Raise 5, , "Утрачена первая ветвь или факт её материального окончания."
    If InStr(selected.ResultMeta.ResultComment, "на нисходящей ветви") = 0 Or _
            InStr(selected.ResultMeta.ResultComment, "предел деформации уточнён") = 0 Or _
            InStr(selected.ResultMeta.ResultComment, "не достигнут") > 0 Then _
        Err.Raise 5, , "Комментарий противоречит выбранной материальной истории."
    If selected.HasUltimatePoint Or selected.HasMaterialLimitPoint Or selected.ReserveFactor <> 0# Or selected.LambdaCapacity <> 0# Then _
        Err.Raise 5, , "Материальный контекст предоставил неподтверждённый предел."
    repeated.InitializeCoupledUnresolved meta, "LambdaQy", 3#
    Set selected = analysis.CompleteCapacityRetry(first, repeated, "Выбрана большая повторная нагрузка. ", True, trace)
    If Not selected Is repeated Or selected.HasUnresolvedMaterialEnd Then _
        Err.Raise 5, , "Факт другой материальной ветви перенесён на выбранную повторную попытку."
    meta.SetResult rsNumericalFailure, rcNumericalFailure, rkCapacity, "Обычная несходимость."
    first.InitializeCoupledUnresolved meta, "LambdaQy", 2.5
    If first.HasUnresolvedMaterialEnd Then Err.Raise 5, , "Факт материала не сброшен при новом результате."
    meta.SetResult rsSuccess, rcCheckPassed, rkCapacity, "Успех."
    Dim rejected As Boolean
    On Error Resume Next
    first.InitializeCoupledUnresolved meta, "LambdaQy", 2.5, materialEndObserved:=True
    rejected = (Err.Number = 5): Err.Clear
    On Error GoTo 0
    If Not rejected Then Err.Raise 5, , "Неподтверждённый материал принят с успешным статусом."
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет, что паузы исключены, а поиск наследует остаток общего срока и сохраняет собственный короткий лимит.
Private Sub TestCalculationBudgetPhases()
    Const TOTAL_SECONDS As Double = 1#
    Dim combined As New CCoupledWallBudget, inherited As New CCoupledWallBudget
    combined.Initialize TOTAL_SECONDS, startImmediately:=False
    TestSleep 1050
    If combined.IsExpired Or combined.ElapsedSeconds <> 0# Then Err.Raise 5, , "Время до начала расчёта попало в лимит."

    combined.ResumeCounting
    TestSleep 80
    combined.SuspendCounting
    Dim spent As Double: spent = combined.ElapsedSeconds
    If spent <= 0# Or spent >= TOTAL_SECONDS Then Err.Raise 5, , "Время прямого НДС измерено неверно."
    TestSleep 1050
    If combined.IsExpired Or combined.ElapsedSeconds <> spent Then Err.Raise 5, , "Пауза между расчётными этапами попала в лимит."

    combined.ResumeCounting
    inherited.Initialize 5#, combined
    If inherited.MaximumSeconds <= 0# Or inherited.MaximumSeconds > TOTAL_SECONDS - spent Or _
            inherited.LimitComment <> combined.LimitComment Then Err.Raise 5, , "Поиск не получил остаток общего лимита."
    TestSleep 1050
    combined.SuspendCounting
    If Not combined.IsExpired Or Not inherited.IsExpired Then Err.Raise 5, , "Общий лимит не сработал после возобновления."

    Dim active As New CCoupledWallBudget, shorter As New CCoupledWallBudget
    active.Initialize 5#
    shorter.Initialize 0.1, active
    TestSleep 150
    If Not shorter.IsExpired Or active.IsExpired Then Err.Raise 5, , "Потерян отдельный короткий лимит поиска."
    TestExpiredEquilibriumAssembly shorter
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет остановку до начала читающей сборки и передачу причины из штатного Ньютона.
Private Sub TestExpiredEquilibriumAssembly(ByVal expired As CCoupledWallBudget)
    Dim section As New CSectionModel, operators As New CCoupledElasticState
    section.AddConcreteElement 0#, 0#, 10800#, width:=120#, height:=90#
    operators.PrepareModel section, 30000#, 0.2, 1, 1, 5
    Dim concrete As New CCoupledConcreteResponse, response As New CCoupledReinforcedResponse, solver As New CCoupledNewtonSolver
    concrete.Initialize operators.PointCount, 30000#, 0.2, 16#, 30#, 3#, 0.002, 0.12, 80#, 125#
    response.Initialize operators, concrete, Nothing
    solver.Initialize operators, response, 30000#
    If Not solver.TryStep(-1000#, 0#, 0#, 0#, 0#, 0#, 0.000001, 0.000001, 8) Then _
        Err.Raise 5, , "Не подготовлено принятое равновесие для проверки срока."
    solver.AcceptStep
    Dim revision As Long, number As Long, origin As String
    revision = solver.AcceptedRevision
    solver.SetWallBudget expired
    solver.TestExpiredForceAssembly
    Dim solved As Boolean
    On Error Resume Next
    solved = solver.TryStep(-2000#, 0#, 0#, 0#, 0#, 0#, 0.000001, 0.000001, 8)
    number = Err.Number: origin = Err.Source
    On Error GoTo 0
    If solved Or number <> vbObjectError + 1874 Or origin <> "CCoupledWallBudget" Or solver.AcceptedRevision <> revision Then _
        Err.Raise 5, , "Просроченная сборка пробного равновесия не прервана."
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет выбор срока до первого этапа и перенос израсходованного времени в поиск.
Private Sub TestFixedQuadratureCalculationBudget(ByVal analysis As CCoupledSectionAnalysis)
    Dim whole As CCoupledWallBudget, directOnly As CCoupledWallBudget
    Set whole = analysis.NewCombinationBudget(includeCapacitySearch:=True)
    If whole.MaximumSeconds <> 240# Then Err.Raise 5, , "Потерян исходный лимит полного связанного расчёта."
    analysis.ConfigureCapacityTermination True, 5#
    Set whole = analysis.NewCombinationBudget(includeCapacitySearch:=True)
    If whole.MaximumSeconds <> 120# Then Err.Raise 5, , "Потерян лимит связанного расчёта с остановкой по спаду."
    Set directOnly = analysis.NewCombinationBudget()
    If directOnly.MaximumSeconds <> 600# Then Err.Raise 5, , "Настройка поиска ошибочно ограничила одиночное прямое НДС."

    analysis.ConfigureCapacityTermination False, fullBranchSeconds:=1#
    Set whole = analysis.NewCombinationBudget(includeCapacitySearch:=True)
    whole.ResumeCounting
    TestSleep 200
    whole.SuspendCounting
    Dim spent As Double: spent = whole.ElapsedSeconds
    If spent <= 0# Or whole.IsExpired Then Err.Raise 5, , "Не измерено начало прямого НДС."
    TestSleep 1050
    If whole.ElapsedSeconds <> spent Then Err.Raise 5, , "Подготовка между этапами включена в расчётное время."
    whole.ResumeCounting
    Dim available As Double: available = whole.SecondsRemainingAt(CDbl(Timer))
    If available <= 0# Or available > 1# - spent Then Err.Raise 5, , "Поиск получил полный срок после прямого НДС."
    TestSleep CLng(1000# * available + 30#)
    whole.SuspendCounting
    If Not whole.IsExpired Then Err.Raise 5, , "Единый срок связанного расчёта не сработал."
End Sub
