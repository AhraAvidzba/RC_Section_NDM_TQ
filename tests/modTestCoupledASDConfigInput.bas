Attribute VB_Name = "modTestCoupledASDConfigInput"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ: явные ограничения ASD из фактической таблицы Config
' ==========================================================================
' Проверяет поддерживаемый закон, адресные ошибки и отключённое растяжение.
' Изменяет только частную тестовую книгу и восстанавливает значения таблицы.
Private mPassedTest As Long, mFailedTest As Long, mReportTest As String

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сверяет Double формулы с числом, поступившим в ядро. Текст с десятичной запятой проверяется отдельно.
Public Function TestNumericSettingsPrecision(ByVal folder As String) As String
    Dim table As Object, cell As Object, saved As Variant, reader As New CSystemSettingsReader
    Set table = ThisWorkbook.Names("rngCoupledMaterialSettings").RefersToRange
    Set cell = TestFindValueCell(table, "Coupled.YieldRatio")
    saved = cell.Formula
    On Error GoTo Failed
    cell.Formula = "=16/30"
    cell.Calculate
    Dim expected As Double: expected = cell.Value2
    If expected <> 16# / 30# Then Err.Raise 5, , "Excel изменил результат контрольной формулы."
    reader.LoadCoupledSettings ThisWorkbook
    If reader.GetRequiredDouble("Coupled.YieldRatio") <> expected Or reader.GetDouble("Coupled.YieldRatio") <> expected Then _
        Err.Raise 5, , "Число из Config потеряло точность при передаче в решатель."
    cell.Formula = "=""0,125"""
    cell.Calculate
    reader.Clear: reader.LoadCoupledSettings ThisWorkbook
    If reader.GetRequiredDouble("Coupled.YieldRatio") <> 0.125 Then Err.Raise 5, , "Не прочитана десятичная запятая в тексте."
    cell.Formula = saved
    TestNumericSettingsPrecision = "PASS": Exit Function
Failed:
    Dim reason As String: reason = Err.Description
    cell.Formula = saved
    TestNumericSettingsPrecision = "FAIL: " & reason
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выполняет направленные проверки reader -> неизменяемый объект ограничений ASD.
Public Function RunTestCoupledASDConfigInput(ByVal folder As String) As String
    On Error GoTo Failed
    Dim table As Object: Set table = ThisWorkbook.Names("rngCoupledMaterialSettings").RefersToRange
    Dim compressionCell As Object, tensionCell As Object, tensionKey As Object, criteria As Object
    Set compressionCell = TestFindValueCell(table, "Coupled.ASDCompressionLimit")
    Set tensionCell = TestFindValueCell(table, "Coupled.ASDTensionLimit")
    Set tensionKey = tensionCell.Offset(0, -1)
    Dim inputTable As String: inputTable = "rngCoupledMaterialSettings"
    On Error Resume Next
    Set criteria = ThisWorkbook.Names("rngCapacityCriteria").RefersToRange
    On Error GoTo Failed
    If Not criteria Is Nothing Then
        Set compressionCell = criteria.Cells(5, 2): Set tensionCell = criteria.Cells(5, 3)
        inputTable = "rngCapacityCriteria"
    End If
    Dim savedCompression As Variant, savedTension As Variant
    savedCompression = compressionCell.Formula: savedTension = tensionCell.Formula
    mPassedTest = 0: mFailedTest = 0: mReportTest = vbNullString
    TestLawValidation table
    TestValidCase table, compressionCell, tensionCell, Empty, 0#
    TestValidCase table, compressionCell, tensionCell, 0#, 0#
    TestValidCase table, compressionCell, tensionCell, 0.00015, 0.00015
    Dim value As Variant
    For Each value In Array(Empty, 0#, -1#, "bad", "TODO", CVErr(2007), 1.1E+100)
        compressionCell.Value2 = value: tensionCell.ClearContents
        TestInvalidCase inputTable, "Coupled.ASDCompressionLimit", compressionCell
    Next value
    compressionCell.Value2 = 0.0035
    For Each value In Array(-1#, "bad", "TODO", CVErr(2015), 1.1E+100)
        tensionCell.Value2 = value
        TestInvalidCase inputTable, "Coupled.ASDTensionLimit", tensionCell
    Next value
    Dim reader As New CSystemSettingsReader, limits As CCoupledASDStrainLimits
    compressionCell.Value2 = 0.0035: tensionCell.ClearContents
    tensionKey.Value2 = "Coupled.MissingTensionTest"
    reader.LoadCoupledSettings ThisWorkbook
    Dim number As Long, description As String
    On Error Resume Next
    Set limits = ReadWorkbookASDStrainLimits(reader, "ASD")
    number = Err.Number: description = Err.Description: Err.Clear
    On Error GoTo Failed
    tensionKey.Value2 = "Coupled.ASDTensionLimit"
    TestRecord number <> 0 And InStr(description, "rngCoupledMaterialSettings") > 0, "Отсутствующая структурная строка требует восстановления таблицы"
    compressionCell.Formula = savedCompression: tensionCell.Formula = savedTension
    RunTestCoupledASDConfigInput = mReportTest & "TOTAL_ASD_CONFIG_INPUT: passed=" & mPassedTest & "; failed=" & mFailedTest
    Exit Function
Failed:
    Dim reason As String: reason = Err.Source & " " & Err.Description
    On Error Resume Next
    If Not compressionCell Is Nothing Then compressionCell.Formula = savedCompression
    If Not tensionCell Is Nothing Then tensionCell.Formula = savedTension
    If Not tensionKey Is Nothing Then tensionKey.Value2 = "Coupled.ASDTensionLimit"
    RunTestCoupledASDConfigInput = "RUNTIME ERROR: " & reason
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Находит значение по ключу, чтобы проверки не зависели от физического номера строки.
Private Function TestFindValueCell(ByVal table As Object, ByVal key As String) As Object
    Dim index As Long
    For index = 2 To table.Rows.Count
        If CStr(table.Cells(index, 1).Value2) = key Then
            Set TestFindValueCell = table.Cells(index, 2)
            Exit Function
        End If
    Next index
    Err.Raise 5, "modTestCoupledASDConfigInput", "В тестовой книге отсутствует ключ " & key
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет точное чтение активного сжатия и необязательного растяжения.
Private Sub TestValidCase(ByVal table As Object, ByVal compressionCell As Object, ByVal tensionCell As Object, _
        ByVal tensionValue As Variant, ByVal expectedTension As Double)
    compressionCell.Value2 = 0.0035: tensionCell.Value2 = tensionValue
    Dim reader As New CSystemSettingsReader, limits As CCoupledASDStrainLimits
    reader.LoadCoupledSettings ThisWorkbook
    Set limits = ReadWorkbookASDStrainLimits(reader, "ASD")
    TestRecord Not limits Is Nothing, "ASD получает неизменяемый объект ограничений"
    TestRecord limits.LimitStrain(True) = 0.0035, "Явный сжатый предел читается точно"
    TestRecord limits.LimitStrain(False) = expectedTension, "Растянутый предел или его отключение читается точно"
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Требует ошибку с ключом и фактическим адресом активного неверного значения.
Private Sub TestInvalidCase(ByVal inputTable As String, ByVal key As String, ByVal inputCell As Object)
    Dim reader As New CSystemSettingsReader, limits As CCoupledASDStrainLimits
    reader.LoadCoupledSettings ThisWorkbook
    Dim number As Long, description As String
    On Error Resume Next
    Set limits = ReadWorkbookASDStrainLimits(reader, "ASD")
    number = Err.Number: description = Err.Description: Err.Clear
    On Error GoTo 0
    TestRecord number <> 0, "Некорректное активное ограничение отклоняется: " & key
    TestRecord InStr(description, key) > 0 And InStr(description, inputCell.Address(False, False)) > 0 And _
        InStr(description, inputTable) > 0, "Ошибка указывает ключ и фактическое место ввода: " & description
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет число проверок и отдельную причину каждого отрицательного исхода.
Private Sub TestRecord(ByVal condition As Boolean, ByVal description As String)
    If condition Then
        mPassedTest = mPassedTest + 1
    Else
        mFailedTest = mFailedTest + 1
        mReportTest = mReportTest & "FAIL: " & description & vbCrLf
    End If
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет правило Excel и читающий код на сохранённой книге, включая ввод из старых книг.
Private Sub TestLawValidation(ByVal table As Object)
    Dim cell As Object: Set cell = TestFindValueCell(table, "Coupled.ConcreteLaw")
    Dim saved As Variant: saved = cell.Formula
    On Error GoTo RestoreLaw
    TestRecord saved = "ASD", "В Config указан закон ASD"
    TestRecord cell.Validation.Type = 7, "Поле закона использует правило без списка"
    TestRecord cell.Validation.ShowError And cell.Validation.AlertStyle = 1, "Недопустимые значения останавливаются проверкой данных"
    Dim value As Variant, expected As Boolean, reader As CSystemSettingsReader
    Dim law As String, number As Long, description As String
    For Each value In Array("CDP", "ASD", "CDP,ASD", "CDP;ASD", "UnknownLaw", "TODO", "")
        cell.Value2 = CStr(value)
        If value <> "" Then
            TestRecord cell.Validation.Value = (value = "ASD"), "Проверка поля закона: " & CStr(value)
        End If
        Set reader = New CSystemSettingsReader
        reader.LoadCoupledSettings ThisWorkbook
        law = vbNullString
        On Error Resume Next
        law = ReadWorkbookCoupledConcreteLaw(reader)
        number = Err.Number: description = Err.Description: Err.Clear
        On Error GoTo RestoreLaw
        expected = (value = "ASD" Or value = "")
        If expected Then
            TestRecord number = 0 And law = "ASD", "Штатный выбор ASD: " & CStr(value)
        Else
            TestRecord number <> 0 And InStr(description, "Coupled.ConcreteLaw") > 0 And _
                InStr(description, cell.Address(False, False)) > 0 And InStr(description, "ASD") > 0, _
                "Указаны адрес и поддерживаемый закон при вводе " & CStr(value)
        End If
    Next value
    cell.Formula = saved
    Exit Sub
RestoreLaw:
    number = Err.Number: description = Err.Description
    cell.Formula = saved
    Err.Raise number, "TestLawValidation", description
End Sub
