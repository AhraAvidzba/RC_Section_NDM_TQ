Attribute VB_Name = "modTestLoadTableConfig"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ: строки таблицы сочетаний Config
' ==========================================================================
' Проверяет все строки rngLoadCombinations через обычное чтение, расчёт
' и запись Results. Профили, комментарии и расположение строк проверяет
' отдельно от усилий и траекторий нагрузки. Временные значения и формулы
' восстанавливает при любом исходе; расчётные формулы программы не меняет.

Private Type TLoadTableStats
    Passed As Long
    Failed As Long
    Cases As Long ' Отдельные строки LC, а не количество assertions.
    Report As String
End Type

Private Const FORCE_FACTOR As Double = 9806.65 ' Независимый эталон tf -> N.
Private Const MOMENT_FACTOR As Double = 9806650# ' Независимый эталон tf*m -> N*mm.
Private Const ROW_COUNT As Long = 30 ' Поадресная приемка штатного шаблона, не ограничение runtime.
Private Const COMMENT_COLUMN As Long = 6
Private Const FIRST_FLAG_COLUMN As Long = 10
Private Const LAST_FLAG_COLUMN As Long = 15
Private mDiagnosticRun As Boolean ' Только отдельный диагностический entrypoint включает подробные solver logs.

' Заполняет шесть признаков в тестовой матрице независимо от разбора ключа решателем.
Public Sub TestWriteComponentMask(ByRef data As Variant, ByVal row As Long, ByVal mask As Long, _
        Optional ByVal firstColumn As Long = FIRST_FLAG_COLUMN)
    Dim component As Long
    For component = 0 To 5
        If (mask And CLng(2 ^ component)) <> 0 Then data(row, firstColumn + component) = 1 Else data(row, firstColumn + component) = 0
    Next component
End Sub

' Записывает одну тестовую траекторию в видимые ячейки Config.
Public Sub TestSetWorksheetLoadMask(ByVal loads As Object, ByVal row As Long, ByVal mask As Long)
    Dim flags As Variant
    ReDim flags(1 To 1, 1 To 6)
    TestWriteComponentMask flags, 1, mask, 1
    loads.Cells(row, FIRST_FLAG_COLUMN).Resize(1, 6).Value2 = flags
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет отключение строки пустым ID, точные нули и неизменность исходных усилий.
Public Function RunLoadActivationTests() As String
    Dim stats As TLoadTableStats
    TestLoadActivationRows stats
    RunLoadActivationTests = stats.Report & "TOTAL LOAD ACTIVATION: passed=" & stats.Passed & "; failed=" & stats.Failed & vbCrLf
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выполняет тот же контракт включения LC внутри основного набора таблицы сочетаний.
Private Sub TestLoadActivationRows(ByRef stats As TLoadTableStats)
    Dim source As Object, saved As Variant, data As Variant, blank As Variant
    Dim batch As CBatchSectionCalculator, reader As CLoadCombinationReader, row As Long, column As Long, testCase As Long
    Set source = ThisWorkbook.Names("rngLoadCombinations").RefersToRange: saved = source.Formula
    On Error GoTo Failed
    data = source.Value2
    For row = 2 To UBound(data, 1)
        For column = 1 To UBound(data, 2): data(row, column) = vbNullString: Next column
    Next row
    blank = data
    Set reader = New CLoadCombinationReader
    For row = 2 To UBound(data, 1): data(row, 2) = CDbl(row): data(row, 5) = "PR1": Next row
    source.Value2 = data: Set batch = New CBatchSectionCalculator: reader.LoadFromWorkbook ThisWorkbook, batch
    TestCheck stats, "loadActivation.allDisabled.count", batch.Count = 0 And batch.SolverCallCount = 0
    For row = 2 To UBound(data, 1): TestCheck stats, "loadActivation.allDisabled.keepsRow." & CStr(row), CDbl(source.Cells(row, 2).Value2) = CDbl(row): Next row
    For testCase = 0 To 2
        data = blank: data(2, 2) = 42#: data(2, 3) = CVErr(xlErrNA): data(2, 5) = CVErr(xlErrValue): data(2, FIRST_FLAG_COLUMN) = "unknown"
        If testCase = 1 Then data(2, 1) = "   "
        source.Value2 = data
        If testCase = 2 Then source.Cells(2, 1).Formula = "="""""
        Set batch = New CBatchSectionCalculator: reader.LoadFromWorkbook ThisWorkbook, batch
        TestCheck stats, "loadActivation.blankID." & CStr(testCase), batch.Count = 0
        TestCheck stats, "loadActivation.keepsLoads." & CStr(testCase), CDbl(source.Cells(2, 2).Value2) = 42# And IsError(source.Cells(2, 3).Value2)
        If testCase = 2 Then TestCheck stats, "loadActivation.keepsFormula", CStr(source.Cells(2, 1).Formula) = "="""""
    Next testCase
    data = blank: data(2, 1) = "ZERO": data(2, 2) = 0#: data(2, 3) = -0#: data(2, 5) = CVErr(xlErrNA): data(2, FIRST_FLAG_COLUMN) = "unknown"
    source.Value2 = data: Set batch = New CBatchSectionCalculator: reader.LoadFromWorkbook ThisWorkbook, batch
    TestCheck stats, "loadActivation.zeroNoValidation", batch.Count = 0 And batch.SolverCallCount = 0
    data = blank: data(2, 1) = "ACTIVE_A": data(2, 2) = -1#: data(2, 5) = "PR1": TestWriteComponentMask data, 2, 63
    data(3, 2) = 100#: data(3, 5) = "PR1"
    data(4, 1) = "ZERO": data(4, 5) = "PR1"
    data(5, 1) = "ACTIVE_B": data(5, 3) = 2#: data(5, 5) = "PR1": TestWriteComponentMask data, 5, 63
    source.Value2 = data: Set batch = New CBatchSectionCalculator: reader.LoadFromWorkbook ThisWorkbook, batch
    TestCheck stats, "loadActivation.sparse.count", batch.Count = 2
    TestCheck stats, "loadActivation.sparse.first", batch.CombinationID(1) = "ACTIVE_A" And batch.SourceDataOffset(1) = 1
    TestCheck stats, "loadActivation.sparse.last", batch.CombinationID(2) = "ACTIVE_B" And batch.SourceDataOffset(2) = 4
    data = blank: data(2, 1) = 0#: data(2, 2) = 0.000000000000000001: data(2, 5) = "PR1": TestWriteComponentMask data, 2, 63
    source.Value2 = data: Set batch = New CBatchSectionCalculator: reader.LoadFromWorkbook ThisWorkbook, batch
    TestCheck stats, "loadActivation.numericZeroID", batch.Count = 1 And batch.CombinationID(1) = "0"
    TestCheck stats, "loadActivation.nonzeroNotDiscarded", batch.N(1) <> 0#
    GoTo Restore
Failed:
    stats.Failed = stats.Failed + 1: TestLogLine stats, "FAIL: loadActivation.runtime; " & Err.Description
Restore:
    source.Formula = saved
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' ============================== ДЛЯ ТЕСТОВ: ПРОФИЛИ И ОШИБКИ LC ==============================

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет все 16 сочетаний четырех переключателей каждого PR-профиля.
' Ошибка общей строки не запускает решатели, не активирует отключенные ветви
' и появляется в общем комментарии один раз; подробные блоки получают свою причину.
Public Function RunAudit03ProfileFailureScopeTests(Optional ByRef passed As Long = 0, _
        Optional ByRef failed As Long = 0) As String
    Dim stats As TLoadTableStats, loads As Object, source As Object, system As Object
    Dim unitRange As Object, signRange As Object
    Dim savedLoads As Variant, savedProfiles As Variant, savedSystem As Variant, data As Variant
    Dim savedUnits As Variant, savedSigns As Variant
    Dim settings As CSystemSettingsReader, units As CUnitSystem, profiles As CCalculationProfileCatalog
    Dim section As CSectionModel, provider As CMaterialModelProvider, batch As CBatchSectionCalculator
    Dim result As CCombinationResult, retained As CCombinationResult, profile As Long, mask As Long
    Dim column As Long, row As Long, prefix As String, reason As String, oldComment As String
    Dim writer As CBatchResultWriter, anchor As Object
    Dim meta As CResultMeta, standalone As CCombinationResult
    On Error GoTo FailedRun
    Set loads = ThisWorkbook.Names.Item("rngLoadCombinations").RefersToRange
    Set source = ThisWorkbook.Names.Item("rngCalculationProfiles").RefersToRange
    Set system = ThisWorkbook.Names.Item("rngSystemSettings").RefersToRange
    Set unitRange = ThisWorkbook.Names.Item("rngUnitSettings").RefersToRange
    Set signRange = ThisWorkbook.Names.Item("rngSignConventionSettings").RefersToRange
    savedLoads = loads.Formula: savedProfiles = source.Formula: savedSystem = system.Formula
    savedUnits = unitRange.Formula: savedSigns = signRange.Formula
    ' Нагрузка recovery имеет независимый физический смысл: растяжение 1 tf.
    ' Scope проверяет включение ветвей, а не случайные настройки соседних UI-тестов.
    TestSetSetting unitRange, "Force", "tf", 2
    TestSetSetting unitRange, "Moment", "tf*m", 2
    TestSetSetting signRange, "+N", "Compression", 2
    TestSetSetting signRange, "+Mx", "+Y tension", 2
    TestSetSetting signRange, "+My", "+X tension", 2
    TestSetSetting system, "Calculation.ZeroMomentPerDepth", "0"
    TestSetSetting system, "Load.ReferenceOffsetX", "0"
    TestSetSetting system, "Load.ReferenceOffsetY", "0"
    TestSetSetting system, "Solver.ToleranceN", TestFormatNumberInvariant(0.01 / FORCE_FACTOR)
    TestSetSetting system, "Solver.ToleranceMx", TestFormatNumberInvariant(1# / MOMENT_FACTOR)
    TestSetSetting system, "Solver.ToleranceMy", TestFormatNumberInvariant(1# / MOMENT_FACTOR)
    TestSetSetting system, "Stability.Code", "SP63"
    Set settings = New CSystemSettingsReader: settings.LoadFromWorkbook ThisWorkbook
    Set units = New CUnitSystem: units.LoadFromSettings settings
    TestLogLine stats, "PROFILE_SCOPE_SETUP: force=" & settings.GetString("Units.Force.Input", "") & _
        "; length=" & settings.GetString("Units.Length.Input", "") & _
        "; signN=" & settings.GetString("Sign.N.User", "") & _
        "; strategy=" & settings.GetString("Capacity.SolutionStrategy", "")
    TestBuildPhysicalFixture section, provider, settings.GetBoolean("General.DiagramExtension", False)
    For profile = 1 To 4
        For mask = 0 To 15
            source.Formula = savedProfiles
            column = profile + 2
            For row = 1 To source.Rows.Count
                Select Case CStr(source.Cells(row, 2).Value2)
                    Case "Calculation.Strength.DirectState": TestSetProfileSwitch source.Cells(row, column), mask, 1
                    Case "Calculation.Strength.Capacity": TestSetProfileSwitch source.Cells(row, column), mask, 2
                    Case "Calculation.Crack.Width": TestSetProfileSwitch source.Cells(row, column), mask, 4
                    Case "Calculation.Stability.Enabled": TestSetProfileSwitch source.Cells(row, column), mask, 8
                End Select
            Next row
            Set profiles = New CCalculationProfileCatalog: profiles.LoadFromWorkbook ThisWorkbook
            data = loads.Value2
            For row = 2 To UBound(data, 1)
                For column = 1 To UBound(data, 2)
                    data(row, column) = vbNullString
                Next column
            Next row
            data(2, 1) = "PROFILE_SCOPE": data(2, 2) = CVErr(xlErrNA)
            data(2, 3) = 0#: data(2, 4) = 0#: data(2, 5) = "PR" & CStr(profile)
            TestWriteComponentMask data, 2, 63: data(2, COMMENT_COLUMN) = "Проверка области ошибки входа"
            loads.Value2 = data
            Set batch = TestReadAndExecute(section, provider, profiles, settings, units)
            Set result = batch.ResultAt(1): Set retained = result
            prefix = "profileScope.PR" & CStr(profile) & ".mask" & CStr(mask)
            reason = loads.Worksheet.Name & "!" & loads.Cells(2, 2).Address(False, False)
            TestCheck stats, prefix & ".status", result.Status = "InputErr"
            TestCheck stats, prefix & ".workflowTyped", result.WorkflowMeta.InternalStatus = rsInvalidInput And _
                result.WorkflowMeta.ResultCode = rcInvalidInput And Not result.WorkflowMeta.Calculated
            TestCheck stats, prefix & ".noSolve", batch.SolverCallCount = 0
            TestCheck stats, prefix & ".noStates", result.StateRepository.StateCount = 0
            TestCheck stats, prefix & ".singleCommonReason", TestTextOccurrences(result.OverallMeta.ResultComment, reason) = 1
            If (mask And 3) <> 0 Then TestCheck stats, prefix & ".singleStrengthReason", TestTextOccurrences(result.StrengthMeta.ResultComment, reason) = 1
            If (mask And 4) <> 0 Then TestCheck stats, prefix & ".singleCrackReason", TestTextOccurrences(result.CrackSummaryMeta.ResultComment, reason) = 1
            If (mask And 8) <> 0 Then TestCheck stats, prefix & ".singleStabilityReason", TestTextOccurrences(result.StabilityMeta.ResultComment, reason) = 1
            TestCheckProfileFailureMeta stats, prefix & ".direct", result.DirectStateMeta, (mask And 1) <> 0, False, reason
            TestCheckProfileFailureMeta stats, prefix & ".capacity", result.CapacityMeta, (mask And 2) <> 0, False, reason
            TestCheckProfileFailureMeta stats, prefix & ".stability", result.StabilityMeta, (mask And 8) <> 0, False, reason
            TestCheckProfileFailureMeta stats, prefix & ".formation", result.CrackFormationMeta, (mask And 4) <> 0, False, reason
            TestCheckProfileFailureMeta stats, prefix & ".current", result.CrackCurrentStateMeta, (mask And 4) <> 0, True, reason
            TestCheckProfileFailureMeta stats, prefix & ".width", result.CrackWidthMeta, (mask And 4) <> 0, True, reason
            TestCheckProfileFailureMeta stats, prefix & ".longitudinal", result.LongitudinalCrackMeta, (mask And 4) <> 0, True, reason
            Set writer = New CBatchResultWriter: writer.WriteSummary ThisWorkbook, batch, units
            Set anchor = ThisWorkbook.Names.Item("rngBatchSummary").RefersToRange
            TestCheck stats, prefix & ".batchComment", CStr(anchor.Offset(12, 2).Value2) = CalculationResultMessage(batch, 1, result.OverallMeta)
            Set anchor = ThisWorkbook.Names.Item("rngStrengthSummaryAnchor").RefersToRange
            TestCheck stats, prefix & ".strengthComment", CStr(anchor.Offset(0, 1).Value2) = CalculationResultMessage(batch, 1, result.StrengthMeta)
            Set anchor = ThisWorkbook.Names.Item("rngCrackSummaryAnchor").RefersToRange
            TestCheck stats, prefix & ".crackComment", CStr(anchor.Offset(0, 1).Value2) = CalculationResultMessage(batch, 1, result.CrackSummaryMeta)
            Set anchor = ThisWorkbook.Names.Item("rngStabilitySummaryAnchor").RefersToRange
            TestCheck stats, prefix & ".stabilityComment", CStr(anchor.Offset(0, 1).Value2) = CalculationResultMessage(batch, 1, result.StabilityMeta)
            TestLogLine stats, "PROFILE_SCOPE: " & prefix & "|batch=" & result.OverallMeta.ResultComment & _
                "|strength=" & result.StrengthMeta.ResultComment & "|crack=" & result.CrackSummaryMeta.ResultComment & _
                "|stability=" & result.StabilityMeta.ResultComment
            oldComment = retained.OverallMeta.ResultComment
            batch.Execute
            TestCheck stats, prefix & ".repeatComment", batch.ResultAt(1).OverallMeta.ResultComment = oldComment
            TestCheck stats, prefix & ".publishedComment", retained.OverallMeta.ResultComment = oldComment
            If mask > 0 Then
                data(2, 2) = -1#: loads.Value2 = data
                Set batch = TestReadAndExecute(section, provider, profiles, settings, units)
                Set result = batch.ResultAt(1)
                TestLogLine stats, "PROFILE_SCOPE_RECOVERY: " & prefix & "; N=" & TestFormatNumberInvariant(batch.N(1)) & _
                    "; overall=" & result.Status & "; capacityCode=" & CStr(result.CapacityMeta.ResultCode) & _
                    "; capacity=" & result.CapacityMeta.ResultComment & "; stabilityCode=" & CStr(result.StabilityMeta.ResultCode) & _
                    "; stability=" & result.StabilityMeta.ResultComment
                TestCheckClose stats, prefix & ".recoveryTensionN", batch.N(1), FORCE_FACTOR, 0.00000001
                TestCheck stats, prefix & ".recoveryInput", result.Status <> "InputErr"
                TestCheck stats, prefix & ".recoveryComment", InStr(1, result.OverallMeta.ResultComment, reason, vbBinaryCompare) = 0
                TestCheck stats, prefix & ".retainedAfterRecovery", retained.OverallMeta.ResultComment = oldComment
                If (mask And 1) <> 0 Then
                    TestCheck stats, prefix & ".directExecuted", result.DirectStateMeta.Calculated And result.StrengthResult.DirectState.StateAvailable
                Else
                    TestCheck stats, prefix & ".directStillOff", result.DirectStateMeta.InternalStatus = rsNotRequested
                End If
                If (mask And 2) <> 0 Then
                    TestCheck stats, prefix & ".capacityExecuted", result.CapacityMeta.Calculated And result.StrengthResult.Capacity.LambdaCapacity > 0#
                Else
                    TestCheck stats, prefix & ".capacityStillOff", result.CapacityMeta.InternalStatus = rsNotRequested
                End If
                If (mask And 4) <> 0 Then
                    TestCheck stats, prefix & ".formationExecuted", result.CrackFormationMeta.Calculated
                    TestCheck stats, prefix & ".currentExecuted", result.CrackCurrentStateMeta.Calculated
                Else
                    TestCheck stats, prefix & ".crackStillOff", result.CrackFormationMeta.InternalStatus = rsNotRequested
                End If
                If (mask And 8) <> 0 Then
                    TestCheck stats, prefix & ".stabilityExecuted", Len(result.StabilityResult.Code) > 0 And result.StabilityMeta.InternalStatus = rsNotApplicable
                Else
                    TestCheck stats, prefix & ".stabilityStillOff", result.StabilityMeta.InternalStatus = rsNotRequested
                End If
            End If
            stats.Cases = stats.Cases + 1
        Next mask
    Next profile
    ' Агрегация общей валидации не должна скрывать более тяжелый технический
    ' отказ самостоятельного subtree; причины сохраняются без анализа текста.
    Set standalone = New CCombinationResult
    Set meta = New CResultMeta: meta.SetResult rsInvalidInput, rcInvalidInput, rkGeneric, "Ошибка общего ввода."
    standalone.SetWorkflowMeta meta
    Set meta = New CResultMeta: meta.SetResult rsInternalError, rcInternalError, rkDirectState, "Отдельная ошибка результата.", calculated:=False
    standalone.SetDirectStateMeta meta
    TestCheck stats, "profileScope.aggregate.typedPriority", standalone.Status = "CalcErr" And standalone.OverallMeta.ResultCode = rcInternalError
    TestCheck stats, "profileScope.aggregate.commonReason", InStr(1, standalone.OverallMeta.ResultComment, "Ошибка общего ввода.", vbBinaryCompare) > 0
    TestCheck stats, "profileScope.aggregate.ownReason", InStr(1, standalone.OverallMeta.ResultComment, "Отдельная ошибка результата.", vbBinaryCompare) > 0
    Set meta = standalone.WorkflowMeta: meta.Clear
    TestCheck stats, "profileScope.aggregate.metaIsolation", standalone.WorkflowMeta.InternalStatus = rsInvalidInput
    GoTo Restore
FailedRun:
    stats.Failed = stats.Failed + 1
    TestLogLine stats, "FAIL: profileScope.runtime; " & CStr(Err.Number) & "; " & Err.Description
Restore:
    On Error Resume Next
    If Not loads Is Nothing Then loads.Formula = savedLoads
    If Not source Is Nothing Then source.Formula = savedProfiles
    If Not system Is Nothing Then system.Formula = savedSystem
    If Not unitRange Is Nothing Then unitRange.Formula = savedUnits
    If Not signRange Is Nothing Then signRange.Formula = savedSigns
    On Error GoTo 0
    TestLogLine stats, "TOTAL_AUDIT03_PROFILE_FAILURE_SCOPE: passed=" & CStr(stats.Passed) & _
        "; failed=" & CStr(stats.Failed) & "; cases=" & CStr(stats.Cases)
    passed = stats.Passed: failed = stats.Failed
    RunAudit03ProfileFailureScopeTests = stats.Report
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' повторяет штатный UI-prefix и scope-проверку в одной книге.
' Это воспроизводит зависимость от оставленного Config без полного восьмичастного прогона.
Public Function RunAudit03ProfileScopePrefixDiagnosticTests() As String
    RunAudit03ProfileScopePrefixDiagnosticTests = modTestWorkbookInterface.RunAudit03PreLoadTableDiagnosticTests() & _
        RunAudit03ProfileFailureScopeTests()
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Задает один реальный переключатель профиля по независимой битовой маске.
' Четыре бита соответствуют DirectState, Capacity, Crack и Stability.
Private Sub TestSetProfileSwitch(ByVal cell As Object, ByVal mask As Long, ByVal bit As Long)
    If (mask And bit) <> 0 Then cell.Value2 = "Yes" Else cell.Value2 = "No"
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Различает ошибку обязательного входа, блокировку зависимого этапа и расчет,
' отключенный профилем. Ни одна из этих ветвей не содержит численную попытку.
Private Sub TestCheckProfileFailureMeta(ByRef stats As TLoadTableStats, ByVal prefix As String, _
        ByVal meta As CResultMeta, ByVal requested As Boolean, ByVal dependent As Boolean, ByVal address As String)
    TestCheck stats, prefix & ".notCalculated", Not meta.Calculated
    TestCheck stats, prefix & ".applies", meta.Applies = requested
    If requested Then
        If dependent Then
            TestCheck stats, prefix & ".internal", meta.InternalStatus = rsBlockedByDependency
            TestCheck stats, prefix & ".code", meta.ResultCode = rcBlockedByDependency
        Else
            TestCheck stats, prefix & ".internal", meta.InternalStatus = rsInvalidInput
            TestCheck stats, prefix & ".code", meta.ResultCode = rcInvalidInput
        End If
        TestCheck stats, prefix & ".reason", InStr(1, meta.ResultComment, address, vbBinaryCompare) > 0
    Else
        TestCheck stats, prefix & ".internal", meta.InternalStatus = rsNotRequested
        TestCheck stats, prefix & ".code", meta.ResultCode = rcNotRequested
        TestCheck stats, prefix & ".noForeignReason", InStr(1, meta.ResultComment, address, vbBinaryCompare) = 0
    End If
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Считает точные вхождения общей причины только для проверки presentation.
' Расчетная классификация в production не зависит от этого сравнения текста.
Private Function TestTextOccurrences(ByVal text As String, ByVal fragment As String) As Long
    If Len(fragment) > 0 Then TestTextOccurrences = UBound(Split(text, fragment, -1, vbBinaryCompare))
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выполняет целиком адресный блок LC. Optional-счетчики позволяют включить
' отчет в штатную suite без второго запуска и без подмены отдельных failures.
Public Function RunAudit03LoadTableTests(Optional ByRef passed As Long = 0, _
        Optional ByRef failed As Long = 0) As String
    Dim stats As TLoadTableStats
    Dim loads As Object, system As Object, profilesRange As Object, unitRange As Object, signRange As Object
    Dim savedLoads As Variant, savedSystem As Variant, savedProfiles As Variant
    Dim savedUnits As Variant, savedSigns As Variant, baseline As Variant
    Dim settings As CSystemSettingsReader, units As CUnitSystem
    Dim profiles As CCalculationProfileCatalog, section As CSectionModel, provider As CMaterialModelProvider
    Dim column As Long, row As Long, data As Variant, path As Variant, batch As CBatchSectionCalculator
    On Error GoTo FailedRun
    Set loads = ThisWorkbook.Names.Item("rngLoadCombinations").RefersToRange
    Set system = ThisWorkbook.Names.Item("rngSystemSettings").RefersToRange
    Set profilesRange = ThisWorkbook.Names.Item("rngCalculationProfiles").RefersToRange
    Set unitRange = ThisWorkbook.Names.Item("rngUnitSettings").RefersToRange
    Set signRange = ThisWorkbook.Names.Item("rngSignConventionSettings").RefersToRange
    savedLoads = loads.Formula: savedSystem = system.Formula: savedProfiles = profilesRange.Formula
    savedUnits = unitRange.Formula: savedSigns = signRange.Formula
    If loads.Rows.Count <> ROW_COUNT + 1 Or loads.Columns.Count <> LAST_FLAG_COLUMN Then _
        Err.Raise vbObjectError + 4499, "RunAudit03LoadTableTests", "Адресный fixture требует штатные 30 строк и 15 колонок."

    TestSetSetting system, "Calculation.ZeroMomentPerDepth", "0"
    If mDiagnosticRun Then TestSetSetting system, "General.ExecutionReportEnabled", "Yes"
    TestSetSetting system, "Solver.ToleranceN", TestFormatNumberInvariant(0.01 / FORCE_FACTOR)
    TestSetSetting system, "Solver.ToleranceMx", TestFormatNumberInvariant(1# / MOMENT_FACTOR)
    TestSetSetting system, "Solver.ToleranceMy", TestFormatNumberInvariant(1# / MOMENT_FACTOR)
    TestSetSetting unitRange, "Force", "tf", 2
    TestSetSetting unitRange, "Moment", "tf*m", 2
    TestSetSetting signRange, "+N", "Compression", 2
    TestSetSetting signRange, "+Mx", "+Y tension", 2
    TestSetSetting signRange, "+My", "+X tension", 2
    TestConfigureProfiles profilesRange, False
    Set settings = New CSystemSettingsReader
    settings.LoadFromWorkbook ThisWorkbook
    Set units = New CUnitSystem
    units.LoadFromSettings settings
    Set profiles = New CCalculationProfileCatalog
    profiles.LoadFromWorkbook ThisWorkbook
    TestBuildPhysicalFixture section, provider, settings.GetBoolean("General.DiagramExtension", False)
    TestLogLine stats, "LOAD_TABLE_CONFIG: addresses=450; effectiveExtension=" & CStr(provider.DiagramExtensionEnabled)
    TestLoadActivationRows stats
    baseline = TestBaselineRows(loads)

    loads.Value2 = baseline
    TestLogLine stats, "RUN: loadTable.baseline"
    Set batch = TestReadAndExecute(section, provider, profiles, settings, units)
    TestCheckValidRows stats, loads, batch, units, "baseline", 0, False
    batch.Execute
    TestCheckValidRows stats, loads, batch, units, "repeat", 0, False

    ' Пустая составляющая нагрузки означает ноль. Комментарий и траектория имеют
    ' отдельные правила чтения; их отсутствие не делает ненулевую строку свободной.
    For Each path In Array(2, 3, 4, COMMENT_COLUMN, FIRST_FLAG_COLUMN)
        column = CLng(path): data = baseline
        TestLogLine stats, "RUN: loadTable.blank." & CStr(column)
        For row = 2 To ROW_COUNT + 1
            data(row, column) = vbNullString
        Next row
        loads.Value2 = data
        Set batch = TestReadAndExecute(section, provider, profiles, settings, units)
        TestCheckValidRows stats, loads, batch, units, "blank." & CStr(column), column, False
    Next path

    TestLogLine stats, "RUN: loadTable.invalid"
    TestCheckInvalidRows stats, loads, baseline, section, provider, profiles, settings, units
    TestLogLine stats, "RUN: loadTable.sparseAndReverse"
    TestCheckSparseAndReverse stats, loads, baseline, section, provider, profiles, settings, units

    ' Траектории используются в настоящем поиске несущей способности и образования
    ' трещины. Проверка не ограничивается чтением названия траектории.
    TestConfigureProfiles profilesRange, True
    Set profiles = New CCalculationProfileCatalog
    profiles.LoadFromWorkbook ThisWorkbook
    Dim descriptor As CLoadPathDescriptor: Set descriptor = New CLoadPathDescriptor
    For Each path In Array("LambdaAll6", "LambdaMx", "LambdaMy", "LambdaMxy", "LambdaN", "LambdaNMxy")
        TestLogLine stats, "RUN: loadTable.path." & CStr(path)
        data = baseline
        For row = 2 To ROW_COUNT + 1
            TestWriteComponentMask data, row, descriptor.ComponentMaskForKey(CStr(path))
        Next row
        loads.Value2 = data
        Set batch = TestReadAndExecute(section, provider, profiles, settings, units)
        TestCheckActivePaths stats, loads, batch, units, CStr(path)
    Next path
    GoTo Restore
FailedRun:
    stats.Failed = stats.Failed + 1
    TestLogLine stats, "FAIL: loadTable.runtime; " & CStr(Err.Number) & "; " & Err.Description
Restore:
    On Error Resume Next
    If Not loads Is Nothing Then loads.Formula = savedLoads
    If Not system Is Nothing Then system.Formula = savedSystem
    If Not profilesRange Is Nothing Then profilesRange.Formula = savedProfiles
    If Not unitRange Is Nothing Then unitRange.Formula = savedUnits
    If Not signRange Is Nothing Then signRange.Formula = savedSigns
    On Error GoTo 0
    TestLogLine stats, "TOTAL_AUDIT03_LOAD_TABLE: passed=" & CStr(stats.Passed) & "; failed=" & CStr(stats.Failed) & "; cases=" & CStr(stats.Cases)
    passed = stats.Passed: failed = stats.Failed
    RunAudit03LoadTableTests = stats.Report
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет реальные заголовки и задает уникальные данные каждой строки.
' Малые физические нагрузки позволяют отличить перестановку компонентов
' и строк от физического отказа; все четыре ProfileId проходят через каталог.
Private Function TestBaselineRows(ByVal source As Object) As Variant
    Dim data As Variant, slot As Long
    data = source.Value2
    For slot = 1 To ROW_COUNT
        data(slot + 1, 1) = "ATL" & Format$(slot, "00")
        data(slot + 1, 2) = -1# - CDbl(slot) / 100#
        data(slot + 1, 3) = 0.02 + CDbl(slot) / 1000#
        data(slot + 1, 4) = -0.01 - CDbl(slot) / 2000#
        data(slot + 1, 5) = "PR" & CStr((slot - 1) Mod 4 + 1)
        data(slot + 1, 7) = Empty: data(slot + 1, 8) = Empty: data(slot + 1, 9) = Empty
        TestWriteComponentMask data, slot + 1, 63
        data(slot + 1, COMMENT_COLUMN) = "Комментарий строки " & CStr(slot) & "; проверка порядка"
    Next slot
    TestBaselineRows = data
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Готовит один небольшой бетонный mesh и симметричные стержни для всей серии.
' Материальные числа фиксированы независимо от пользовательского ввода;
' Extension сохраняет эффективное значение режима текущего прогона.
Private Sub TestBuildPhysicalFixture(ByRef section As CSectionModel, ByRef provider As CMaterialModelProvider, _
        ByVal extensionEnabled As Boolean)
    Dim geometry As CGeometryRegion, mesh As CFiberMeshBuilder, rebars As CRebarLayout
    Set geometry = TestFixtureBox(300#, 200#)
    Set mesh = New CFiberMeshBuilder
    mesh.BuildMesh geometry, 30#, 20#, 1
    Set rebars = New CRebarLayout
    rebars.AddBar "A", -90#, -60#, 20#, 0#, "A400", "", geometry
    rebars.AddBar "B", 90#, -60#, 20#, 0#, "A400", "", geometry
    rebars.AddBar "C", -90#, 60#, 20#, 0#, "A400", "", geometry
    rebars.AddBar "D", 90#, 60#, 20#, 0#, "A400", "", geometry
    Set section = TestBuildGeneratedSectionModel(mesh, rebars, "Audit03LoadTable")
    Dim concrete As CConcreteMaterialParameters, steel As CSteelMaterialParameters
    Set concrete = New CConcreteMaterialParameters
    concrete.Initialize 15.5, 1.1, 22#, 1.8, 32500#, 32500#, rbMc2:=14.6
    Set steel = New CSteelMaterialParameters
    steel.Initialize 350#, 350#, 390#, 390#, 200000#, 200000#
    Set provider = New CMaterialModelProvider
    provider.TestInitializeFromParameters concrete, steel, diagramExtensionEnabled:=extensionEnabled
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает именованный диапазон Config, выполняет обычный расчёт сочетаний
' и записывает готовые результаты обычным классом без повторного решения НДС.
Private Function TestReadAndExecute(ByVal section As CSectionModel, ByVal provider As CMaterialModelProvider, _
        ByVal profiles As CCalculationProfileCatalog, ByVal settings As CSystemSettingsReader, _
        ByVal units As CUnitSystem) As CBatchSectionCalculator
    Dim batch As CBatchSectionCalculator, reader As CLoadCombinationReader
    Set batch = New CBatchSectionCalculator
    batch.Initialize section, provider
    Set batch.ProfileCatalog = profiles
    batch.ApplySettings settings, units
    If mDiagnosticRun Then
        Dim report As CExecutionReport
        Set report = New CExecutionReport
        report.Initialize ThisWorkbook, settings
        Set batch.ExecutionReport = report
    End If
    Set reader = New CLoadCombinationReader
    reader.LoadFromWorkbook ThisWorkbook, batch, units
    batch.Execute
    Set TestReadAndExecute = batch
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет единицы/знаки по независимым коэффициентам, target найденного
' НДС и соответствие конкретной строки Config конкретной строке Results.
' Повторный Execute и обратный порядок используют тот же физический oracle.
Private Sub TestCheckValidRows(ByRef stats As TLoadTableStats, ByVal source As Object, _
        ByVal batch As CBatchSectionCalculator, ByVal units As CUnitSystem, ByVal scenario As String, _
        ByVal blankColumn As Long, ByVal reversed As Boolean)
    Dim writer As CBatchResultWriter, summary As Object, point As CSectionStateResult
    Dim slot As Long, originalSlot As Long, prefix As String, n As Double, mx As Double, my As Double
    Dim solves As Long, expectedComment As String
    Set writer = New CBatchResultWriter
    solves = batch.SolverCallCount
    writer.WriteSummary ThisWorkbook, batch, units
    Set summary = ThisWorkbook.Names.Item("rngBatchSummary").RefersToRange
    TestCheck stats, "loadTable." & scenario & ".count", batch.Count = ROW_COUNT
    TestCheck stats, "loadTable." & scenario & ".writerNoSolve", batch.SolverCallCount = solves
    For slot = 1 To ROW_COUNT
        stats.Cases = stats.Cases + 1
        originalSlot = slot
        If reversed Then originalSlot = ROW_COUNT + 1 - slot
        prefix = "loadTable.Slot" & CStr(slot) & "." & scenario
        n = (1# + CDbl(originalSlot) / 100#) * FORCE_FACTOR
        mx = (0.02 + CDbl(originalSlot) / 1000#) * MOMENT_FACTOR
        my = (-0.01 - CDbl(originalSlot) / 2000#) * MOMENT_FACTOR
        If blankColumn = 2 Then n = 0#
        If blankColumn = 3 Then mx = 0#
        If blankColumn = 4 Then my = 0#
        expectedComment = "Комментарий строки " & CStr(originalSlot) & "; проверка порядка"
        If blankColumn = COMMENT_COLUMN Then expectedComment = vbNullString
        TestCheck stats, prefix & ".CombinationID", batch.CombinationID(slot) = "ATL" & Format$(originalSlot, "00")
        TestCheck stats, prefix & ".sourceSlot", batch.SourceDataOffset(slot) = slot
        TestCheckClose stats, prefix & ".N", batch.N(slot), n, 0.00000001
        TestCheckClose stats, prefix & ".Mx", batch.Mx(slot), mx, 0.00000001
        TestCheckClose stats, prefix & ".My", batch.My(slot), my, 0.00000001
        TestCheck stats, prefix & ".ProfileId", batch.ResultAt(slot).ProfileId = "PR" & CStr((originalSlot - 1) Mod 4 + 1)
        TestCheck stats, prefix & ".Comment", batch.CombinationName(slot) = expectedComment
        TestCheck stats, prefix & ".directStatus", batch.ResultAt(slot).DirectStateMeta.InternalStatus = rsSuccess
        Set point = batch.ResultAt(slot).StrengthResult.DirectState.StateResult
        TestCheck stats, prefix & ".stateExists", Not point Is Nothing
        If Not point Is Nothing Then
            TestCheckClose stats, prefix & ".targetN", point.TargetN, n, 0.00000001
            TestCheckClose stats, prefix & ".targetMx", point.TargetMx, mx, 0.00000001
            TestCheckClose stats, prefix & ".targetMy", point.TargetMy, my, 0.00000001
        End If
        TestCheck stats, prefix & ".writerID", CStr(summary.Cells(slot + 12, 1).Value2) = batch.CombinationID(slot)
        TestCheck stats, prefix & ".writerComment", CStr(summary.Cells(slot + 12, 2).Value2) = expectedComment
        TestCheck stats, prefix & ".writerResultComment", CStr(summary.Cells(slot + 12, 3).Value2) = CalculationResultMessage(batch, slot, batch.ResultAt(slot).OverallMeta)
        TestCheck stats, prefix & ".writerStatus", CStr(summary.Cells(slot + 12, 4).Value2) = batch.ResultAt(slot).Status
    Next slot
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Для каждой колонки проверяет ошибку формулы; дополнительно проверяет
' пустой профиль, неизвестный путь, текст и overflow компонент; пустой ID отключает строку.
' Ошибочные строки не решаются и сохраняют собственный адрес/причину в summary.
Private Sub TestCheckInvalidRows(ByRef stats As TLoadTableStats, ByVal source As Object, ByVal baseline As Variant, _
        ByVal section As CSectionModel, ByVal provider As CMaterialModelProvider, _
        ByVal profiles As CCalculationProfileCatalog, ByVal settings As CSystemSettingsReader, ByVal units As CUnitSystem)
    Dim column As Long, caseIndex As Long, slot As Long, data As Variant, batch As CBatchSectionCalculator
    Dim writer As CBatchResultWriter, summary As Object, prefix As String, reason As String, address As String
    For column = 1 To UBound(baseline, 2)
        For caseIndex = 1 To 3
            If caseIndex = 3 And Not ((column >= 2 And column <= 4) Or (column >= 7 And column <= 9)) Then Exit For
            If caseIndex = 2 And column = COMMENT_COLUMN Then Exit For
            If caseIndex = 2 And column = 1 Then Exit For ' Пустой ID отключает строку; этот контракт проверяет RunLoadActivationTests.
            data = baseline
            For slot = 1 To ROW_COUNT
                Select Case caseIndex
                    Case 1: data(slot + 1, column) = CVErr(xlErrNA)
                    Case 2
                        If column = 1 Or column = 5 Then data(slot + 1, column) = vbNullString Else data(slot + 1, column) = "unknown"
                    Case 3: data(slot + 1, column) = 1E+308
                End Select
            Next slot
            source.Value2 = data
            Set batch = TestReadAndExecute(section, provider, profiles, settings, units)
            Set writer = New CBatchResultWriter
            writer.WriteSummary ThisWorkbook, batch, units
            Set summary = ThisWorkbook.Names.Item("rngBatchSummary").RefersToRange
            prefix = "loadTable.invalid.col" & CStr(column) & ".case" & CStr(caseIndex)
            TestCheck stats, prefix & ".count", batch.Count = ROW_COUNT
            TestCheck stats, prefix & ".noSolve", batch.SolverCallCount = 0
            For slot = 1 To ROW_COUNT
                stats.Cases = stats.Cases + 1
                reason = batch.ResultAt(slot).OverallMeta.ResultComment
                address = source.Worksheet.Name & "!" & source.Cells(slot + 1, column).Address(False, False)
                TestCheck stats, prefix & ".Slot" & CStr(slot) & ".InputErr", batch.ResultAt(slot).Status = "InputErr"
                TestCheck stats, prefix & ".Slot" & CStr(slot) & ".address", InStr(1, reason, address, vbBinaryCompare) > 0
                TestCheck stats, prefix & ".Slot" & CStr(slot) & ".sourceSlot", batch.SourceDataOffset(slot) = slot
                TestCheck stats, prefix & ".Slot" & CStr(slot) & ".writerComment", _
                    CStr(summary.Cells(slot + 12, 3).Value2) = CalculationResultMessage(batch, slot, batch.ResultAt(slot).OverallMeta)
                TestCheck stats, prefix & ".Slot" & CStr(slot) & ".writerReason", _
                    InStr(1, CStr(summary.Cells(slot + 12, 3).Value2), reason, vbBinaryCompare) > 0
                TestCheck stats, prefix & ".Slot" & CStr(slot) & ".writerSource", _
                    InStr(1, CStr(summary.Cells(slot + 12, 3).Value2), batch.SourceReference(slot), vbBinaryCompare) > 0
                TestCheck stats, prefix & ".Slot" & CStr(slot) & ".writerStatus", CStr(summary.Cells(slot + 12, 4).Value2) = "InputErr"
                TestLogLine stats, "LOAD_TABLE_ERROR: " & prefix & ".Slot" & CStr(slot) & "; " & reason
            Next slot
        Next caseIndex
    Next column
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Нулевые и полностью пустые строки пропускаются, но их места в Results
' остаются свободными. Перестановка всех строк не меняет физические ответы.
Private Sub TestCheckSparseAndReverse(ByRef stats As TLoadTableStats, ByVal source As Object, ByVal baseline As Variant, _
        ByVal section As CSectionModel, ByVal provider As CMaterialModelProvider, _
        ByVal profiles As CCalculationProfileCatalog, ByVal settings As CSystemSettingsReader, ByVal units As CUnitSystem)
    Dim data As Variant, slot As Long, column As Long, batch As CBatchSectionCalculator
    Dim writer As CBatchResultWriter, summary As Object, index As Long
    data = baseline
    For slot = 1 To ROW_COUNT
        If slot Mod 3 = 0 Then
            data(slot + 1, 2) = 0#: data(slot + 1, 3) = 0#: data(slot + 1, 4) = 0#
        ElseIf slot Mod 3 = 1 Then
            For column = 1 To UBound(baseline, 2)
                data(slot + 1, column) = vbNullString
            Next column
        End If
    Next slot
    source.Value2 = data
    Set batch = TestReadAndExecute(section, provider, profiles, settings, units)
    TestCheck stats, "loadTable.sparse.count", batch.Count = 10
    Set writer = New CBatchResultWriter
    writer.WriteSummary ThisWorkbook, batch, units
    Set summary = ThisWorkbook.Names.Item("rngBatchSummary").RefersToRange
    For slot = 1 To ROW_COUNT
        If slot Mod 3 = 2 Then
            index = index + 1: stats.Cases = stats.Cases + 1
            TestCheck stats, "loadTable.sparse.Slot" & CStr(slot) & ".sourceSlot", batch.SourceDataOffset(index) = slot
            TestCheck stats, "loadTable.sparse.Slot" & CStr(slot) & ".writerID", CStr(summary.Cells(slot + 12, 1).Value2) = "ATL" & Format$(slot, "00")
        Else
            TestCheck stats, "loadTable.sparse.Slot" & CStr(slot) & ".emptyOutput", Len(CStr(summary.Cells(slot + 12, 1).Value2)) = 0
        End If
    Next slot
    data = baseline
    For slot = 1 To ROW_COUNT
        For column = 1 To UBound(baseline, 2)
            data(slot + 1, column) = baseline(ROW_COUNT + 2 - slot, column)
        Next column
    Next slot
    source.Value2 = data
    Set batch = TestReadAndExecute(section, provider, profiles, settings, units)
    TestCheckValidRows stats, source, batch, units, "reverse", 0, True
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет фактически найденные Capacity и Formation точки по независимому
' разложению усилий с учётом плоской проекции All6.
' фиксированный путь не должен незаметно подменяться другим.
Private Sub TestCheckActivePaths(ByRef stats As TLoadTableStats, ByVal source As Object, _
        ByVal batch As CBatchSectionCalculator, ByVal units As CUnitSystem, ByVal requested As String)
    Dim slot As Long, prefix As String, actual As String, lambda As Double, point As CSectionStateResult
    Dim writer As CBatchResultWriter, solves As Long, expected As String, descriptor As CLoadPathDescriptor
    Set descriptor = New CLoadPathDescriptor
    expected = requested
    If expected = "LambdaAll6" Then expected = "LambdaNMxy"
    Set writer = New CBatchResultWriter
    solves = batch.SolverCallCount
    writer.WriteSummary ThisWorkbook, batch, units
    TestCheck stats, "loadTable.path." & requested & ".count", batch.Count = ROW_COUNT
    TestCheck stats, "loadTable.path." & requested & ".writerNoSolve", batch.SolverCallCount = solves
    For slot = 1 To ROW_COUNT
        stats.Cases = stats.Cases + 1
        prefix = "loadTable.Slot" & CStr(slot) & ".LoadPath." & requested
        actual = descriptor.NormalizeKey(batch.ResultAt(slot).StrengthResult.Capacity.PathResolved)
        TestCheck stats, prefix & ".capacityPath", actual = requested
        TestCheck stats, prefix & ".capacityStatus", batch.ResultAt(slot).CapacityMeta.InternalStatus = rsSuccess
        Set point = batch.ResultAt(slot).StrengthResult.Capacity.StateResult
        lambda = batch.ResultAt(slot).StrengthResult.Capacity.LambdaCapacity
        TestCheckPathPoint stats, prefix & ".capacityPoint", point, actual, lambda, batch.N(slot), batch.Mx(slot), batch.My(slot)
        actual = descriptor.NormalizeKey(batch.ResultAt(slot).CrackResult.Formation.FormationMethod)
        TestCheck stats, prefix & ".formationPath", actual = expected
        TestCheck stats, prefix & ".formationStatus", batch.ResultAt(slot).CrackResult.Formation.ResultMeta.InternalStatus = rsSuccess
        Set point = batch.ResultAt(slot).CrackResult.Formation.PreCrackState
        lambda = batch.ResultAt(slot).CrackResult.Formation.LambdaCrc
        TestCheckPathPoint stats, prefix & ".formationPoint", point, actual, lambda, batch.N(slot), batch.Mx(slot), batch.My(slot)
        TestCheck stats, prefix & ".currentState", batch.ResultAt(slot).CrackResult.CurrentStateMeta.InternalStatus = rsSuccess
        TestCheck stats, prefix & ".summaryComment", CStr(ThisWorkbook.Names.Item("rngBatchSummary").RefersToRange.Cells(slot + 12, 3).Value2) = CalculationResultMessage(batch, slot, batch.ResultAt(slot).OverallMeta)
        TestLogLine stats, "LOAD_TABLE_PATH: " & prefix & _
            "; capacityStatus=" & CStr(batch.ResultAt(slot).CapacityMeta.InternalStatus) & _
            "; capacityCode=" & CStr(batch.ResultAt(slot).CapacityMeta.ResultCode) & _
            "; capacity=" & batch.ResultAt(slot).CapacityMeta.ResultComment & _
            "; strength=" & batch.ResultAt(slot).StrengthMeta.ResultComment & _
            "; crack=" & batch.ResultAt(slot).CrackResult.ResultMeta.ResultComment & _
            "; stability=" & batch.ResultAt(slot).StabilityMeta.ResultComment & _
            "; overall=" & batch.ResultAt(slot).OverallMeta.ResultComment
        If mDiagnosticRun And batch.ResultAt(slot).CapacityMeta.InternalStatus = rsNumericalFailure Then _
            TestLogLine stats, "LOAD_TABLE_CAPACITY_DIAGNOSTIC: " & prefix & vbCrLf & _
                batch.ResultAt(slot).StrengthResult.Capacity.DiagnosticLog
    Next slot
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет сохранённую целевую нагрузку и равновесие без нового решения.
' Для пяти явно заданных траекторий усилия независимо вычисляются в Select Case.
Private Sub TestCheckPathPoint(ByRef stats As TLoadTableStats, ByVal prefix As String, _
        ByVal point As CSectionStateResult, ByVal path As String, ByVal lambda As Double, _
        ByVal n As Double, ByVal mx As Double, ByVal my As Double)
    TestCheck stats, prefix & ".exists", Not point Is Nothing
    If point Is Nothing Then Exit Sub
    Select Case path
        Case "LambdaMx": mx = lambda * mx
        Case "LambdaMy": my = lambda * my
        Case "LambdaMxy": mx = lambda * mx: my = lambda * my
        Case "LambdaN": n = lambda * n
        Case "LambdaNMxy", "LambdaAll6": n = lambda * n: mx = lambda * mx: my = lambda * my
        Case Else: TestCheck stats, prefix & ".knownPath", False: Exit Sub
    End Select
    TestCheck stats, prefix & ".converged", point.Converged
    TestCheck stats, prefix & ".physicalRange", point.WithinPhysicalRange
    TestCheck stats, prefix & ".noExtension", Not point.ExtensionUsed
    TestCheckClose stats, prefix & ".targetN", point.TargetN, n, 0.000001
    TestCheckClose stats, prefix & ".targetMx", point.TargetMx, mx, 0.000001
    TestCheckClose stats, prefix & ".targetMy", point.TargetMy, my, 0.000001
    TestCheckClose stats, prefix & ".equilibriumN", point.Nint, n, 0.01
    TestCheckClose stats, prefix & ".equilibriumMx", point.Mxint, mx, 1#
    TestCheckClose stats, prefix & ".equilibriumMy", point.Myint, my, 1#
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Настраивает четыре реальные колонки профилей, не меняя их material specs
' и presentation-поля. Во второй фазе оба Search consumers становятся активны.
Private Sub TestConfigureProfiles(ByVal source As Object, ByVal withSearch As Boolean)
    Dim row As Long, column As Long, key As String
    For row = 1 To source.Rows.Count
        key = CStr(source.Cells(row, 2).Value2)
        For column = 3 To 6
            Select Case key
                Case "Calculation.Strength.DirectState": source.Cells(row, column).Value2 = "Yes"
                Case "Calculation.Strength.Capacity", "Calculation.Crack.Width"
                    If withSearch Then source.Cells(row, column).Value2 = "Yes" Else source.Cells(row, column).Value2 = "No"
                Case "Calculation.Stability.Enabled": source.Cells(row, column).Value2 = "No"
            End Select
        Next column
    Next row
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Находит настройку по фактическому ключу таблицы. Отсутствующий ключ —
' ошибка подготовки теста, а не повод подставить произвольное значение.
Private Sub TestSetSetting(ByVal source As Object, ByVal key As String, ByVal value As String, _
        Optional ByVal column As Long = 2)
    Dim row As Long
    For row = 1 To source.Rows.Count
        If StrComp(CStr(source.Cells(row, 1).Value2), key, vbTextCompare) = 0 Then
            source.Cells(row, column).Value2 = value
            Exit Sub
        End If
    Next row
    Err.Raise vbObjectError + 4499, "SetSetting", "В fixture не найден ключ " & key
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Записывает отдельный логический результат проверки с постоянным тестовым номером.
Private Sub TestCheck(ByRef stats As TLoadTableStats, ByVal id As String, ByVal condition As Boolean)
    If condition Then
        stats.Passed = stats.Passed + 1
        TestLogLine stats, "OK: " & id
    Else
        stats.Failed = stats.Failed + 1
        TestLogLine stats, "FAIL: " & id
    End If
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сравнивает физические числа с независимым ожидаемым значением; в логе
' сохраняет actual/expected, чтобы последующие срезы не могли скрыть дрейф.
Private Sub TestCheckClose(ByRef stats As TLoadTableStats, ByVal id As String, _
        ByVal actual As Double, ByVal expected As Double, ByVal tolerance As Double)
    TestCheck stats, id & "|actual=" & TestFormatNumberInvariant(actual) & "|expected=" & TestFormatNumberInvariant(expected), Abs(actual - expected) <= tolerance
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Добавляет строку отчета; крупные этапы также сохраняются рядом с тестовой
' книгой, чтобы остановленный COM-вызов не терял место ошибки или зависания.
Private Sub TestLogLine(ByRef stats As TLoadTableStats, ByVal value As String)
    stats.Report = stats.Report & value & vbCrLf
    If Left$(value, 5) = "RUN: " Then
        stats.Report = stats.Report & modTestWorkbookInterface.TestWriteUiProgress(value)
    End If
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Записывает фактические и ожидаемые числа с десятичной точкой, включая малые
' допуски в экспоненциальной записи. Приватные методы других тестовых модулей не вызываются.
Private Function TestFormatNumberInvariant(ByVal value As Double) As String
    TestFormatNumberInvariant = Trim$(Str$(value))
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' повторяет тот же адресный набор и те же строгие assertions,
' добавляя журнал solver-а только для несошедшейся Capacity. Численные
' настройки и expected values не заменяются ради диагностического прогона.
Public Function RunAudit03LoadTableDiagnosticTests() As String
    mDiagnosticRun = True
    RunAudit03LoadTableDiagnosticTests = RunAudit03LoadTableTests()
    mDiagnosticRun = False
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' повторяет только выгрузку одной готовой ошибочной строки, без
' solve. Выбор writer-а отделяет расход памяти summary от численных Search;
' соседние контрольные ячейки проверяют границы очистки и заливки заголовков.
Public Function RunAudit03SummaryWriterDiagnosticTests(Optional ByVal writerName As String = "Batch", _
        Optional ByVal repetitions As Long = 12, Optional ByRef passed As Long = 0, _
        Optional ByRef failed As Long = 0) As String
    Dim stats As TLoadTableStats, section As CSectionModel, provider As CMaterialModelProvider
    Dim settings As CSystemSettingsReader, units As CUnitSystem, batch As CBatchSectionCalculator
    Dim profiles As CCalculationProfileCatalog
    Dim strength As CStrengthSummaryWriter, crack As CCrackSummaryWriter, stability As CStabilitySummaryWriter
    Dim writer As CBatchResultWriter, anchors As Variant, heights As Variant
    Dim snapshot As CNDMResultsWriter, results As Object
    Dim guard As CExcelAppStateGuard
    Dim saved(1 To 4, 1 To 5) As Variant, cells(1 To 4) As Object, i As Long, iteration As Long
    Dim columnWidths() As Double, columnCount As Long, column As Long
    On Error GoTo FailedRun
    Set settings = New CSystemSettingsReader
    settings.LoadFromWorkbook ThisWorkbook
    Set units = New CUnitSystem
    units.LoadFromSettings settings
    If writerName = "GuardedBatch" Or writerName = "OriginalWidthsGuardedBatch" Then
        Set guard = New CExcelAppStateGuard
        guard.Enter ThisWorkbook.Application
    End If
    TestLogLine stats, "RUN: writerDiagnostic.application; screenUpdating=" & CStr(ThisWorkbook.Application.ScreenUpdating) & _
        "; calculation=" & CStr(ThisWorkbook.Application.Calculation)
    TestBuildPhysicalFixture section, provider, False
    Set batch = New CBatchSectionCalculator
    batch.Initialize section, provider
    Set profiles = New CCalculationProfileCatalog
    profiles.LoadFromWorkbook ThisWorkbook
    Set batch.ProfileCatalog = profiles
    batch.ApplySettings settings, units
    If writerName = "ThirtyRowsBatch" Then
        For i = 1 To ROW_COUNT
            batch.AddInvalidCombination "WRITER_DIAGNOSTIC_" & CStr(i), "PR1", "", "Диагностическая строка: нагрузка не задана."
        Next i
    Else
        batch.AddInvalidCombination "WRITER_DIAGNOSTIC", "PR1", "", "Диагностическая строка: нагрузка не задана."
    End If
    batch.Execute
    TestCheck stats, "writerDiagnostic.noSolve", batch.SolverCallCount = 0
    Set writer = New CBatchResultWriter
    Set strength = New CStrengthSummaryWriter
    Set crack = New CCrackSummaryWriter
    Set stability = New CStabilitySummaryWriter
    Set snapshot = New CNDMResultsWriter
    Set results = ThisWorkbook.Worksheets.Item("Results")
    anchors = Array("rngStrengthSummaryAnchor", "rngCrackSummaryAnchor", "rngStabilitySummaryAnchor", "rngNDMElementResults")
    heights = Array(strength.HeaderRowsAboveAnchor, crack.HeaderRowsAboveAnchor, stability.HeaderRowsAboveAnchor, 1)
    For i = 1 To 4
        Set cells(i) = ThisWorkbook.Names.Item(CStr(anchors(i - 1))).RefersToRange.Offset(-CLng(heights(i - 1)) - 1, 199)
        saved(i, 1) = cells(i).Formula
        saved(i, 2) = cells(i).Interior.Pattern
        saved(i, 3) = cells(i).Interior.Color
        saved(i, 4) = cells(i).NumberFormat
        If i <= 3 Then saved(i, 5) = results.Columns.Item(i).ColumnWidth
        cells(i).Value2 = "WRITER_SCOPE_SENTINEL"
        cells(i).Interior.Color = RGB(7, 23, 47)
        cells(i).NumberFormat = "@"
        If i <= 3 And writerName <> "OriginalWidthsBatch" And writerName <> "OriginalWidthsGuardedBatch" And _
                writerName <> "ThirtyRowsBatch" Then results.Columns.Item(i).ColumnWidth = 12# + 3# * CDbl(i)
    Next i
    ' Контролируем и символьную, и физическую ширину всего рабочего блока,
    ' включая численные колонки, у которых смена шрифта меняла default-ширину.
    columnCount = stability.RequiredColumns
    ReDim columnWidths(1 To columnCount, 1 To 2)
    For column = 1 To columnCount
        columnWidths(column, 1) = results.Columns.Item(column).ColumnWidth
        columnWidths(column, 2) = results.Columns.Item(column).Width
    Next column
    For iteration = 1 To repetitions
        TestLogLine stats, "RUN: writerDiagnostic." & writerName & "." & CStr(iteration) & "; " & TestAudit03ExcelMemory()
        Select Case writerName
            Case "Batch", "GuardedBatch", "OriginalWidthsBatch", "OriginalWidthsGuardedBatch", "ThirtyRowsBatch"
                writer.ClearSummary ThisWorkbook
                writer.WriteSummary ThisWorkbook, batch, units, section
            Case "Strength"
                strength.ClearSummary ThisWorkbook
                strength.WriteSummary ThisWorkbook, batch, units, section
            Case "Crack"
                crack.ClearSummary ThisWorkbook
                crack.WriteSummary ThisWorkbook, batch, units
            Case "Stability"
                stability.ClearSummary ThisWorkbook
                stability.WriteSummary ThisWorkbook, batch, units
            Case "Snapshot"
                snapshot.ClearResults ThisWorkbook
                snapshot.WriteResults ThisWorkbook, section, PrepareSectionSnapshot(section, provider), batch, units
            Case "Preview"
                snapshot.ClearResults ThisWorkbook
                snapshot.WriteGeometryPreview ThisWorkbook, section, PrepareSectionSnapshot(section), units
            Case Else: Err.Raise vbObjectError + 4500, "RunAudit03SummaryWriterDiagnosticTests", "Неизвестный диагностический writer."
        End Select
        TestCheck stats, "writerDiagnostic." & writerName & "." & CStr(iteration) & ".noSolve", batch.SolverCallCount = 0
    Next iteration
    TestLogLine stats, "RUN: writerDiagnostic." & writerName & ".completed; " & TestAudit03ExcelMemory()
    For i = 1 To 4
        TestCheck stats, "writerDiagnostic." & writerName & ".scope" & CStr(i) & ".value", CStr(cells(i).Value2) = "WRITER_SCOPE_SENTINEL"
        TestCheck stats, "writerDiagnostic." & writerName & ".scope" & CStr(i) & ".fill", cells(i).Interior.Color = RGB(7, 23, 47)
        TestCheck stats, "writerDiagnostic." & writerName & ".scope" & CStr(i) & ".format", CStr(cells(i).NumberFormat) = "@"
        If i <= 3 Then
            If writerName = "OriginalWidthsBatch" Or writerName = "OriginalWidthsGuardedBatch" Or _
                    writerName = "ThirtyRowsBatch" Then
                TestCheck stats, "writerDiagnostic." & writerName & ".width" & CStr(i), results.Columns.Item(i).ColumnWidth = saved(i, 5)
            Else
                TestCheck stats, "writerDiagnostic." & writerName & ".width" & CStr(i), results.Columns.Item(i).ColumnWidth = 12# + 3# * CDbl(i)
            End If
        End If
    Next i
    For column = 1 To columnCount
        TestCheck stats, "writerDiagnostic." & writerName & ".allWidths." & CStr(column), _
            results.Columns.Item(column).ColumnWidth = columnWidths(column, 1)
        TestCheck stats, "writerDiagnostic." & writerName & ".allPoints." & CStr(column), _
            results.Columns.Item(column).Width = columnWidths(column, 2)
    Next column
    GoTo Restore
FailedRun:
    stats.Failed = stats.Failed + 1
    TestLogLine stats, "FAIL: writerDiagnostic.runtime; " & CStr(Err.Number) & "; " & Err.Description
Restore:
    On Error Resume Next
    For i = 1 To 4
        If Not cells(i) Is Nothing Then
            cells(i).Formula = saved(i, 1)
            cells(i).Interior.Color = saved(i, 3)
            cells(i).Interior.Pattern = saved(i, 2)
            cells(i).NumberFormat = saved(i, 4)
            If i <= 3 Then results.Columns.Item(i).ColumnWidth = saved(i, 5)
        End If
    Next i
    If Not guard Is Nothing Then guard.Restore
    On Error GoTo 0
    TestLogLine stats, "TOTAL_AUDIT03_WRITER_DIAGNOSTIC: passed=" & CStr(stats.Passed) & "; failed=" & CStr(stats.Failed)
    passed = stats.Passed: failed = stats.Failed
    RunAudit03SummaryWriterDiagnosticTests = stats.Report
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' проверяет пользовательскую ширину в summary, трех подробных
' блоках, конечном снимке и геометрическом preview. Каждый consumer повторен
' дважды; временные ширины и соседние контрольные ячейки затем восстанавливаются.
Public Function RunAudit03ResultColumnWidthTests(Optional ByRef passed As Long = 0, _
        Optional ByRef failed As Long = 0) As String
    Dim name As Variant, childPassed As Long, childFailed As Long, report As String
    passed = 0: failed = 0
    For Each name In Array("Batch", "Strength", "Crack", "Stability", "Snapshot", "Preview")
        report = RunAudit03SummaryWriterDiagnosticTests(CStr(name), 2, childPassed, childFailed)
        RunAudit03ResultColumnWidthTests = RunAudit03ResultColumnWidthTests & report
        passed = passed + childPassed: failed = failed + childFailed
    Next name
    RunAudit03ResultColumnWidthTests = RunAudit03ResultColumnWidthTests & _
        "TOTAL_AUDIT03_RESULT_COLUMN_WIDTHS: passed=" & CStr(passed) & "; failed=" & CStr(failed) & vbCrLf
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' сохраняет память с PID, чтобы открытый пользователем Excel
' не подменял счетчики отдельного тестового процесса. Метод не влияет на solve.
Private Function TestAudit03ExcelMemory() As String
    Dim process As Object
    On Error GoTo Unavailable
    For Each process In GetObject("winmgmts:").ExecQuery("SELECT ProcessId,PrivatePageCount FROM Win32_Process WHERE Name='EXCEL.EXE'")
        If Len(TestAudit03ExcelMemory) > 0 Then TestAudit03ExcelMemory = TestAudit03ExcelMemory & "; "
        TestAudit03ExcelMemory = TestAudit03ExcelMemory & "pid=" & CStr(process.ProcessId) & "; privateBytes=" & CStr(process.PrivatePageCount)
    Next process
    Exit Function
Unavailable:
    TestAudit03ExcelMemory = "memory unavailable"
End Function


' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет отказ до чтения неполной области и отсутствие частично добавленных LC.
' Один reader после каждого отказа должен читать обе строки обычной таблицы;
' фактический адрес ошибки получается из Range, а не из фиксированного Config.
Public Function RunTestMultiAreaLoadValidation() As String
    Dim stats As TLoadTableStats, fixture As Object, sheet As Object, source As Object
    Dim reader As CLoadCombinationReader, batch As CBatchSectionCalculator
    Dim data(1 To 4, 1 To 7) As Variant, caseIndex As Long, number As Long, reason As String
    Dim oldAlerts As Boolean, expectedAddress As String, prefix As String
    oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    Set fixture = Application.Workbooks.Add(-4167): Set sheet = fixture.Worksheets(1)
    sheet.Name = "Test MultiArea"
    data(1, 1) = "CombinationID": data(1, 2) = "N": data(1, 3) = "Mx": data(1, 4) = "My"
    data(1, 5) = "ProfileId": data(1, 6) = "LoadPath": data(1, 7) = "Comment"
    data(2, 1) = "AREA_ONE": data(2, 2) = 10#: data(2, 5) = "PR1": data(2, 6) = "Auto"
    data(4, 1) = "AREA_TWO": data(4, 2) = 20#: data(4, 5) = "PR1": data(4, 6) = "Auto"
    sheet.Range("A1:G4").Value2 = data
    Set reader = New CLoadCombinationReader
    For caseIndex = 1 To 2
        If caseIndex = 1 Then
            Set source = Application.Union(sheet.Range("A1:G2"), sheet.Range("A4:G4"))
        Else
            Set source = Application.Union(sheet.Range("A1:D4"), sheet.Range("F1:G4")) ' Горизонтальный разрыв должен определяться до проверки числа столбцов первой области.
        End If
        Set batch = New CBatchSectionCalculator
        batch.AddCombination "KEEP_EXISTING", 1#, 0#, 0#, "PR1", "untouched sentinel"
        expectedAddress = source.Worksheet.Name & "!" & source.Address(False, False)
        number = 0: reason = vbNullString
        On Error Resume Next
        Err.Clear: reader.LoadFromRange source, batch
        number = Err.Number: reason = Err.Description: Err.Clear
        On Error GoTo Failed
        prefix = "multiArea." & CStr(caseIndex)
        TestCheck stats, prefix & ".shapeRejectedBeforeRead", number = vbObjectError + 3956
        TestCheck stats, prefix & ".namedRange", InStr(reason, "rngLoadCombinations") > 0
        TestCheck stats, prefix & ".actualAddress", InStr(reason, expectedAddress) > 0
        TestCheck stats, prefix & ".solution", InStr(reason, "единую прямоугольную таблицу") > 0 And InStr(reason, "диспетчере имён") > 0
        TestCheck stats, prefix & ".noPartialRows", batch.Count = 1 And batch.CombinationID(1) = "KEEP_EXISTING"
        reader.LoadFromRange sheet.Range("A1:G4"), batch
        TestCheck stats, prefix & ".recoveryCount", batch.Count = 3
        TestCheck stats, prefix & ".recoveryFirst", batch.CombinationID(2) = "AREA_ONE" And batch.N(2) = 10#
        TestCheck stats, prefix & ".recoverySecond", batch.CombinationID(3) = "AREA_TWO" And batch.N(3) = 20#
        TestCheck stats, prefix & ".existingRetained", batch.CombinationID(1) = "KEEP_EXISTING" And batch.N(1) = 1#
    Next caseIndex
    GoTo Finished
Failed:
    TestCheck stats, "multiArea.runtime." & Err.Number & "." & Err.Description, False
Finished:
    On Error Resume Next
    Application.DisplayAlerts = False
    If Not fixture Is Nothing Then fixture.Close False
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    RunTestMultiAreaLoadValidation = stats.Report & "TOTAL_MULTI_AREA_LOAD: passed=" & stats.Passed & "; failed=" & stats.Failed
End Function
