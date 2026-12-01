' ДЛЯ ТЕСТОВ. Сверяет воспроизведённый префикс и добавляет только уже проверенные нативные поля из файла.
Public Function TestRestoreGuidedTail(ByVal solver As CCoupledNewtonSolver, ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByRef offset() As Double, ByRef direction() As Double, ByRef probes As Long, ByRef lastCalls As Long) As Boolean
    If Len(mMainCapacityFolderTest) = 0 Then Exit Function
    Dim path As String: path = mMainCapacityFolderTest & "\Input\PastAccepted.bin"
    If Len(Dir$(path)) = 0 Then Exit Function
    On Error GoTo Failed
    Dim handle As Integer, magic As String * 16, hdr() As Double, base() As Double, ray() As Double, counts() As Double
    Dim saved() As Double, field() As Double, point() As Double, i As Long, j As Long, prior As Long, count As Long
    Dim fraction As Double, factor As Double, reason As String
    handle = FreeFile: Open path For Binary Access Read As #handle: Get #handle, , magic
    If magic <> "NDMMAINHIST00003" Then Err.Raise 5, , "Неверная сигнатура истории."
    TestReadFrozenVector handle, hdr: TestReadFrozenVector handle, base: TestReadFrozenVector handle, ray: TestReadFrozenVector handle, counts
    count = CLng(counts(1)): prior = fields.Count
    If count <= prior Or count > 1000 Or UBound(base) <> 6 Or UBound(ray) <> 6 Or trace.Count <> prior Then Err.Raise 5, , "Несовместимая история."
    For j = 1 To 6
        If base(j) <> offset(j) Or ray(j) <> direction(j) Then Err.Raise 5, , "Изменена траектория нагрузки."
    Next j
    For i = 1 To count
        TestReadFrozenVector handle, point: TestReadFrozenVector handle, saved
        If UBound(saved) <> hdr(1) Or UBound(point) <> 2 Then Err.Raise 5, , "Неверная размерность поля."
        If i <= prior Then
            field = fields(i): trace.ReadPoint i, fraction, factor
            If UBound(field) <> UBound(saved) Or fraction <> point(1) Or factor <> point(2) Then Err.Raise 5, , "Различается начальная траектория."
            For j = 1 To UBound(field)
                If field(j) <> saved(j) Then Err.Raise 5, , "Различается принятое поле."
            Next j
        Else
            If point(1) <> 1# Then Err.Raise 5, , "Постоянная часть нагрузки должна быть приложена полностью."
            fields.Add saved: trace.Add point(1), point(2)
        End If
    Next i
    If Loc(handle) <> LOF(handle) Then Err.Raise 5, , "После принятых полей найдены посторонние данные."
    Close #handle: handle = 0
    handle = FreeFile: Open mMainCapacityFolderTest & "\Input\PastStep.bin" For Binary Access Read As #handle
    TestReadFrozenVector handle, point
    If UBound(point) <> 2 Or Loc(handle) <> LOF(handle) Then Err.Raise 5, , "Неверные счетчики предшествующего шага."
    Close #handle: handle = 0
    probes = CLng(point(1)): lastCalls = CLng(point(2))
    If probes < count - prior Or lastCalls < 1 Then Err.Raise 5, , "Некорректные счетчики корректора."
    If Not solver.ReplayAcceptedFields(fields, count) Then Err.Raise 5, , "Не удалось восстановить материальную историю."
    TestRestoreGuidedTail = True
    Exit Function
Failed:
    reason = Err.Description
    If handle > 0 Then Close #handle
    Err.Raise 5, "TestRestoreGuidedTail", reason
End Function
