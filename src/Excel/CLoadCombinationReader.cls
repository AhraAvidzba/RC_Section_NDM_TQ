VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CLoadCombinationReader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Чтение таблицы сочетаний нагрузок
' ==========================================================================
' Переносит строки rngLoadCombinations в CBatchSectionCalculator. Пустые
' компоненты усилий считаются нулём; полностью нулевая нагрузка пропускается,
' а неполные/некорректные строки сохраняются как InvalidInput, чтобы пользователь
' увидел их в отчете. Повторяющиеся заполненные ID прерывают запуск до добавления строк.
'
' Если передан CUnitSystem, усилия сразу переводятся из INPUT-единиц и
' пользовательской системы знаков во внутреннюю систему расчетного ядра.

' Загружает сочетания из именованного диапазона книги.
Public Sub LoadFromWorkbook(ByVal workbook As Object, ByVal batch As CBatchSectionCalculator, Optional ByVal units As CUnitSystem = Nothing)
    If workbook Is Nothing Then Err.Raise vbObjectError + 3950, "CLoadCombinationReader", "Книга Excel не передана."
    If batch Is Nothing Then Err.Raise vbObjectError + 3951, "CLoadCombinationReader", "Пакетный расчетчик не передан."
    LoadFromRange workbook.Names.Item("rngLoadCombinations").RefersToRange, batch, units
End Sub

' Читает сочетания из переданного диапазона. Общий способ используется
' обычной книгой и тестами без ручного запуска её интерфейса.
Public Sub LoadFromRange(ByVal source As Object, ByVal batch As CBatchSectionCalculator, Optional ByVal units As CUnitSystem = Nothing)
    If batch Is Nothing Then Err.Raise vbObjectError + 3953, "CLoadCombinationReader", "Пакетный расчетчик не передан."
    RequireSourceTable source

    Dim data As Variant
    data = source.Value2
    RequireUniqueIDs data, source
    Dim torqueColumn As Long, qxColumn As Long, qyColumn As Long
    torqueColumn = SpatialLoadColumn(data, source, "T")
    qxColumn = SpatialLoadColumn(data, source, "Qx")
    qyColumn = SpatialLoadColumn(data, source, "Qy")
    Dim flagColumns(0 To 5) As Long, hasFlags As Boolean
    hasFlags = FindPathColumns(data, source, flagColumns)

    Dim rowIndex As Long
    For rowIndex = 2 To UBound(data, 1) ' Пустой номер отключает строку, сохраняя введённые нагрузки и её исходное место.
        If Not IsBlankCell(data(rowIndex, 1)) Then AddRow data, batch, rowIndex, units, source, torqueColumn, qxColumn, qyColumn, hasFlags, flagColumns
    Next rowIndex
End Sub

' Проверяет заполненные ID до чтения геометрии и запуска расчёта; пустой ID отключает строку.
' Регистр и крайние пробелы не различаются, как при выборе сохранённого сочетания.
Public Sub ValidateUniqueIDs(ByVal source As Object)
    RequireSourceTable source
    Dim data As Variant: data = source.Value2
    RequireUniqueIDs data, source
End Sub

' Проверяет форму именованной таблицы до блочного чтения её значений.
Private Sub RequireSourceTable(ByVal source As Object)
    If source Is Nothing Then Err.Raise vbObjectError + 3952, "CLoadCombinationReader", "Диапазон сочетаний нагрузок не найден."
    If source.Areas.Count <> 1 Then Err.Raise vbObjectError + 3956, "CLoadCombinationReader", _
        "Именованный диапазон rngLoadCombinations должен ссылаться на единую прямоугольную таблицу, а не на несколько отдельных областей." & vbCrLf & vbCrLf & _
        "Сейчас указан диапазон: " & source.Worksheet.Name & "!" & source.Address(False, False) & "." & vbCrLf & vbCrLf & _
        "Сделайте единую прямоугольную таблицу со строкой заголовков и всеми сочетаниями. В диспетчере имён Excel укажите её целиком для rngLoadCombinations."
    If source.Rows.Count < 2 Then Err.Raise vbObjectError + 3954, "CLoadCombinationReader", _
        "rngLoadCombinations должен содержать строку заголовков и минимум одну строку сочетания."
    If source.Columns.Count < 5 Then Err.Raise vbObjectError + 3955, "CLoadCombinationReader", _
        "rngLoadCombinations должен содержать минимум столбцы CombinationID, N, Mx, My и ProfileId."

End Sub

' Просматривает только ID; нагрузки и остальные поля отключённых строк здесь не читаются.
' Первый повтор прерывает чтение целиком, прежде чем в batch попадёт хотя бы одна строка.
Private Sub RequireUniqueIDs(ByRef data As Variant, ByVal source As Object)
    Dim seen As Object: Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    Dim rowIndex As Long, firstRow As Long, identifier As String
    For rowIndex = 2 To UBound(data, 1)
        If IsBlankCell(data(rowIndex, 1)) Or IsError(data(rowIndex, 1)) Or IsNull(data(rowIndex, 1)) Then GoTo NextIdentifier
        identifier = Trim$(CStr(data(rowIndex, 1))) ' Тот же ключ, который AddRow передаёт в пакетный расчёт.
        If seen.Exists(identifier) Then
            firstRow = CLng(seen(identifier))
            Err.Raise vbObjectError + 3957, "CLoadCombinationReader", _
                "Расчёт не запущен: заполненные ID сочетаний должны быть разными." & vbCrLf & vbCrLf & _
                "Повторяющийся CombinationID: «" & identifier & "»." & vbCrLf & vbCrLf & _
                "Адреса ячеек:" & vbCrLf & _
                CellLocation(source, firstRow, 1, "CombinationID (rngLoadCombinations)") & vbCrLf & _
                CellLocation(source, rowIndex, 1, "CombinationID (rngLoadCombinations)") & vbCrLf & vbCrLf & _
                "Задайте каждому сочетанию индивидуальный ID. Чтобы отключить строку, очистите её ID."
        End If
        seen.Add identifier, rowIndex
NextIdentifier:
    Next rowIndex
End Sub

' Читает одну строку таблицы нагрузок и добавляет сочетание в CBatchSectionCalculator.
' Ошибки ввода не прерывают весь расчет: строка попадает в отчет как InvalidInput,
' остальные сочетания продолжают считаться.
Private Sub AddRow(ByRef data As Variant, ByVal batch As CBatchSectionCalculator, ByVal rowIndex As Long, _
        ByVal units As CUnitSystem, ByVal source As Object, _
        ByVal torqueColumn As Long, ByVal qxColumn As Long, ByVal qyColumn As Long, ByVal hasFlags As Boolean, ByRef flagColumns() As Long)
    Dim combinationID As String
    Dim profileId As String
    Dim loadPathText As String
    Dim comment As String
    Dim errorText As String, hasError As Boolean
    Dim pathLocation As String, pathReference As String
    pathLocation = "LoadPath"
    If Not hasFlags And UBound(data, 2) >= 6 Then
        pathLocation = CellLocation(source, rowIndex, 6, "LoadPath")
        pathReference = source.Worksheet.Name & "!" & source.Cells(rowIndex, 6).Address(False, False)
    End If
    combinationID = ReadCellText(data(rowIndex, 1), CellLocation(source, rowIndex, 1, "CombinationID"), errorText, hasError)
    Dim nValue As Double, mxValue As Double, myValue As Double
    nValue = ReadOptionalLoadDouble(data(rowIndex, 2), CellLocation(source, rowIndex, 2, "N"), errorText, hasError)
    mxValue = ReadOptionalLoadDouble(data(rowIndex, 3), CellLocation(source, rowIndex, 3, "Mx"), errorText, hasError)
    myValue = ReadOptionalLoadDouble(data(rowIndex, 4), CellLocation(source, rowIndex, 4, "My"), errorText, hasError)
    Dim torque As Double, qx As Double, qy As Double
    torque = ReadSpatialLoad(data, source, rowIndex, torqueColumn, "T", True, units, errorText, hasError)
    qx = ReadSpatialLoad(data, source, rowIndex, qxColumn, "Qx", False, units, errorText, hasError)
    qy = ReadSpatialLoad(data, source, rowIndex, qyColumn, "Qy", False, units, errorText, hasError)
    If Not hasError Then ' Точно нулевой LC не использует профиль, путь и комментарий.
        ConvertLoadsToInternal units, nValue, mxValue, myValue, errorText, hasError, source, rowIndex
        If Not hasError Then
            If nValue = 0# And mxValue = 0# And myValue = 0# And torque = 0# And qx = 0# And qy = 0# Then Exit Sub
        End If
    End If
    profileId = ReadCellText(data(rowIndex, 5), CellLocation(source, rowIndex, 5, "ProfileId"), errorText, hasError)
    Dim pathDescriptor As New CLoadPathDescriptor
    If hasFlags Then
        pathReference = source.Worksheet.Name & "!" & source.Cells(rowIndex, flagColumns(0)).Address(False, False)
        loadPathText = ReadComponentPath(data, source, rowIndex, flagColumns, pathDescriptor, errorText, hasError)
        comment = ReadCellText(data(rowIndex, 6), CellLocation(source, rowIndex, 6, "Комментарий"), errorText, hasError)
    ElseIf UBound(data, 2) >= 7 Then
        loadPathText = ReadCellText(data(rowIndex, 6), pathLocation, errorText, hasError)
        comment = ReadCellText(data(rowIndex, 7), CellLocation(source, rowIndex, 7, "Комментарий"), errorText, hasError)
    ElseIf UBound(data, 2) = 6 Then
        If StrComp(CStr(data(1, 6)), "LoadPath", vbTextCompare) = 0 Then
            loadPathText = ReadCellText(data(rowIndex, 6), pathLocation, errorText, hasError)
        Else
            comment = ReadCellText(data(rowIndex, 6), CellLocation(source, rowIndex, 6, "Комментарий"), errorText, hasError)
        End If
    End If
    If Not hasFlags And Len(pathDescriptor.CombinationKey(loadPathText)) = 0 Then _
        AppendError errorText, hasError, pathLocation & ". " & pathDescriptor.LoadPathChoices & " " & InputDiagnosticValueLine(loadPathText)

    If Len(Trim$(combinationID)) = 0 Then AppendError errorText, hasError, CellLocation(source, rowIndex, 1, "CombinationID") & " не заполнен"
    If Len(profileId) = 0 Then AppendError errorText, hasError, CellLocation(source, rowIndex, 5, "ProfileId") & " не заполнен"

    If hasError Then
        batch.AddInvalidCombination combinationID, profileId, comment, errorText, loadPathText, rowIndex - 1, RowLocation(source, rowIndex)
    Else
        batch.AddCombination combinationID, nValue, mxValue, myValue, profileId, comment, loadPathText, rowIndex - 1, _
            RowLocation(source, rowIndex), source.Worksheet.Name & "!" & source.Cells(rowIndex, 5).Address(False, False), _
            torque, qx, qy, pathReference
    End If
End Sub

' Определяет формат один раз на таблицу. Все шесть флагов обязательны в формате с отдельными столбцами.
Private Function FindPathColumns(ByRef data As Variant, ByVal source As Object, ByRef columns() As Long) As Boolean
    Dim names As Variant: names = Array("N", "Mx", "My", "T", "Qx", "Qy")
    Dim component As Long, found As Long
    For component = 0 To 5
        columns(component) = SpatialLoadColumn(data, source, ChrW$(&H3BB) & names(component))
        If columns(component) > 0 Then found = found + 1
    Next component
    If found = 0 Then
        If UBound(data, 2) < 7 Then Exit Function
        If StrComp(SafeText(data(1, 6)), "Comment", vbTextCompare) <> 0 Then Exit Function
    End If
    If found <> 6 Or StrComp(SafeText(data(1, 6)), "Comment", vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 3959, "CLoadCombinationReader", source.Worksheet.Name & "!" & source.Address(False, False) & _
            ": для таблицы с флагами нужны столбец Comment после ProfileId и шесть заголовков усилий с префиксом " & ChrW$(&H3BB) & "."
    FindPathColumns = True
End Function

' Единица отмечает масштабируемую нагрузку. Ноль и пустая ячейка сохраняют заданную нагрузку.
Private Function ReadComponentPath(ByRef data As Variant, ByVal source As Object, ByVal row As Long, ByRef columns() As Long, _
        ByVal descriptor As CLoadPathDescriptor, ByRef errorText As String, ByRef hasError As Boolean) As String
    Dim component As Long, value As Variant, mask As Long, invalid As Boolean
    For component = 0 To 5
        value = data(row, columns(component))
        If Not IsBlankCell(value) Then
            Select Case VarType(value)
                Case vbDouble, vbInteger, vbLong, vbSingle, vbByte, vbCurrency
                    If value = 1 Then
                        mask = mask Or CLng(2 ^ component)
                    ElseIf value <> 0 Then
                        invalid = True
                    End If
                Case Else
                    invalid = True
            End Select
            If invalid Then
                AppendError errorText, hasError, CellLocation(source, row, columns(component), SafeText(data(1, columns(component)))) & _
                    ". Введите число 1, число 0 или оставьте ячейку пустой. " & InputDiagnosticValueLine(value)
                Exit Function
            End If
        End If
    Next component
    If mask = 0 Then
        AppendError errorText, hasError, CellLocation(source, row, columns(0), ChrW$(&H3BB) & "N") & _
            ". Для выбора пути поставьте 1 хотя бы в одном из шести столбцов пути."
    Else
        ReadComponentPath = descriptor.KeyForComponentMask(mask)
    End If
End Function

' Ищет заголовки дополнительных столбцов после профиля.
' Отсутствующий столбец соответствует нулю, дубль делает схему неоднозначной.
Private Function SpatialLoadColumn(ByRef data As Variant, ByVal source As Object, ByVal name As String) As Long
    Dim column As Long
    For column = 6 To UBound(data, 2)
        If StrComp(ResultHeaderBase(SafeText(data(1, column))), name, vbTextCompare) = 0 Then
            If SpatialLoadColumn <> 0 Then Err.Raise vbObjectError + 3958, "CLoadCombinationReader", _
                "Повторный заголовок нагрузки " & CellLocation(source, 1, column, name & " (rngLoadCombinations)") & "."
            SpatialLoadColumn = column
        End If
    Next column
End Function

' Читает одну пространственную компоненту и сохраняет адрес при отказе.
' Знаки новых усилий соответствуют направлениям внутренних осей.
Private Function ReadSpatialLoad(ByRef data As Variant, ByVal source As Object, ByVal row As Long, _
        ByVal column As Long, ByVal name As String, ByVal moment As Boolean, ByVal units As CUnitSystem, _
        ByRef errorText As String, ByRef hasError As Boolean) As Double
    If column = 0 Then Exit Function
    Dim value As Variant: value = data(row, column)
    If IsBlankCell(value) Then Exit Function
    Dim location As String: location = CellLocation(source, row, column, name)
    Dim number As Double: number = ReadOptionalLoadDouble(value, location, errorText, hasError)
    On Error GoTo ConversionFailed
    If Not units Is Nothing Then
        If moment Then number = units.InputTorqueToInternal(number) Else number = units.InputShearToInternal(number)
    End If
    ReadSpatialLoad = number
    Exit Function
ConversionFailed:
    AppendError errorText, hasError, location & " не может быть переведено во внутренние единицы: числовой диапазон превышен"
End Function

' Читает нагрузку, где пустая ячейка означает 0.
' Это позволяет задавать одноосный изгиб как N + Mx при пустом My.
Private Function ReadOptionalLoadDouble(ByVal value As Variant, ByVal fieldName As String, ByRef errorText As String, ByRef hasError As Boolean) As Double
    Dim parsed As Double
    If IsError(value) Then
        AppendError errorText, hasError, fieldName & " содержит ошибку формулы Excel. " & InputDiagnosticValueLine(value)
    ElseIf IsNull(value) Then
        AppendError errorText, hasError, fieldName & " содержит недопустимое значение Null"
    ElseIf IsBlankCell(value) Then
        Exit Function
    ElseIf Not TryReadStrictDouble(value, parsed) Then
        AppendError errorText, hasError, fieldName & " должен быть числом без разделителей разрядов. " & InputDiagnosticValueLine(value)
    Else
        On Error GoTo ConversionFailed
        ReadOptionalLoadDouble = parsed
    End If
    Exit Function
ConversionFailed:
    AppendError errorText, hasError, fieldName & " не помещается в допустимый числовой диапазон"
End Function

' Отличает пустую ячейку/пробелы от нуля, ошибки Excel и Null.
' Ошибочная ячейка не делает строку свободной для следующего сочетания.
Private Function IsBlankCell(ByVal value As Variant) As Boolean
    If IsEmpty(value) Then
        IsBlankCell = True
    ElseIf VarType(value) = vbString Then
        IsBlankCell = (Len(Trim$(value)) = 0)
    End If
End Function

' Читает текстовые поля строки, сохраняя ошибки формул как ошибки LC.
' Null недопустим, тогда как пустой optional-комментарий разрешен.
Private Function ReadCellText(ByVal value As Variant, ByVal fieldName As String, ByRef errorText As String, ByRef hasError As Boolean) As String
    If IsError(value) Then
        AppendError errorText, hasError, fieldName & " содержит ошибку формулы Excel. " & InputDiagnosticValueLine(value)
    ElseIf IsNull(value) Then
        AppendError errorText, hasError, fieldName & " содержит недопустимое значение Null"
    Else
        ReadCellText = Trim$(CStr(value))
    End If
End Function

' Переводит успешно прочитанные нагрузки через единый адаптер единиц.
' Переполнение конкретной компоненты является ошибкой строки, не всего пакета.
Private Sub ConvertLoadsToInternal(ByVal units As CUnitSystem, ByRef nValue As Double, _
        ByRef mxValue As Double, ByRef myValue As Double, ByRef errorText As String, ByRef hasError As Boolean, _
        ByVal source As Object, ByVal rowIndex As Long)
    If units Is Nothing Then Exit Sub
    On Error GoTo ConversionFailed
    Dim fieldName As String
    fieldName = CellLocation(source, rowIndex, 2, "N"): nValue = units.InputForceToInternal(nValue)
    fieldName = CellLocation(source, rowIndex, 3, "Mx"): mxValue = units.InputMomentMxToInternal(mxValue)
    fieldName = CellLocation(source, rowIndex, 4, "My"): myValue = units.InputMomentMyToInternal(myValue)
    Exit Sub
ConversionFailed:
    AppendError errorText, hasError, fieldName & " не может быть переведено во внутренние единицы: числовой диапазон превышен"
End Sub

' Передаёт адрес прочитанной строки вместе с сочетанием, чтобы сообщения
' расчётных результатов оставались адресными без повторного чтения Excel.
Private Function RowLocation(ByVal source As Object, ByVal rowIndex As Long) As String
    RowLocation = source.Worksheet.Name & "!" & source.Rows(rowIndex).Address(False, False)
End Function

' Добавляет к названию параметра фактический адрес его ячейки.
' Пакетный расчёт получает готовую причину без поиска адреса в тексте ошибки.
Private Function CellLocation(ByVal source As Object, ByVal rowIndex As Long, _
        ByVal columnIndex As Long, ByVal fieldName As String) As String
    CellLocation = fieldName & ", " & source.Worksheet.Name & "!" & _
        source.Cells(rowIndex, columnIndex).Address(False, False)
End Function

' Добавляет текст ошибки в одну строку через точку с запятой.
Private Sub AppendError(ByRef errorText As String, ByRef hasError As Boolean, ByVal item As String)
    hasError = True ' Факт ошибки сохраняется независимо от оформления или наличия пояснения.
    If Len(errorText) > 0 Then errorText = errorText & "; "
    errorText = errorText & item
End Sub
