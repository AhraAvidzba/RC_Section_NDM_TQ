VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CConcreteCapacityHistoryTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICoupledContinuationProgress

' ==========================================================================
' ДЛЯ ТЕСТОВ. Сохраняет принятую ветвь до материала и снимок возвращённого пика
' ==========================================================================
Private mLast As Collection, mBeforeReturn As Collection, mLongest As Collection
Private mLastLambda As Double, mBeforeReturnLambda As Double, mLongestLambda As Double
Private mLastTrace As CCoupledLoadTrace, mBeforeReturnTrace As CCoupledLoadTrace, mLongestTrace As CCoupledLoadTrace
Private mProgressTest As Collection, mProgressStartedTest As Double

' -------------------- ДЛЯ ТЕСТОВ --------------------
Private Sub ICoupledContinuationProgress_Report(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal meta As CResultMeta)
    If mProgressTest Is Nothing Then Set mProgressTest = New Collection: mProgressStartedTest = Timer
    Dim fraction As Double, factor As Double
    If Not trace Is Nothing Then
        If trace.Count >= fields.Count And fields.Count > 0 Then trace.ReadPoint fields.Count, fraction, factor
    End If
    If Not mLast Is Nothing Then
        If fields.Count < mLast.Count Then
            Set mBeforeReturn = mLast
            mBeforeReturnLambda = mLastLambda
            Set mBeforeReturnTrace = mLastTrace
        End If
    End If
    Dim elapsed As Double: elapsed = Timer - mProgressStartedTest
    If elapsed < 0# Then elapsed = elapsed + 86400#
    mProgressTest.Add CStr(elapsed) & vbTab & CStr(fields.Count) & vbTab & CStr(factor) & vbTab & meta.diagnosticDetails
    Set mLast = TestCopyFields(fields)
    mLastLambda = factor
    Set mLastTrace = Nothing
    If Not trace Is Nothing Then Set mLastTrace = trace.CopyPrefix(fields.Count)
    If mLongest Is Nothing Then Set mLongest = mLast
    If fields.Count >= mLongest.Count Then
        Set mLongest = mLast
        mLongestLambda = factor
        Set mLongestTrace = mLastTrace
    End If
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выводит накопленные отметки после расчёта; ввод-вывод не попадает в горячие циклы решателя.
Friend Sub TestWriteProgress(ByVal folder As String)
    If mProgressTest Is Nothing Then Exit Sub
    Dim report As Object, row As Variant
    Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\Progress.tsv", True, True)
    report.WriteLine "seconds" & vbTab & "accepted_count" & vbTab & "lambda" & vbTab & "details"
    For Each row In mProgressTest: report.WriteLine CStr(row): Next row
    report.Close
    TestWriteLongestSnapshot folder
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Отделяет сохранённые массивы от коллекции, которую продолжение может сократить или заменить при уточнении.
Private Function TestCopyFields(ByVal source As Collection) As Collection
    Dim snapshot As New Collection, field As Variant
    For Each field In source: snapshot.Add field: Next field
    Set TestCopyFields = snapshot
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет наиболее длинную наблюдённую ветвь отдельно от выбранной для Results истории.
Private Sub TestWriteLongestSnapshot(ByVal folder As String)
    If mLongest Is Nothing Or mLongestTrace Is Nothing Then Exit Sub
    If mLongest.Count = 0 Then Exit Sub
    If mLongestTrace.Count <> mLongest.Count Then Err.Raise 5, "CConcreteCapacityHistoryTest", "Снимок полей и нагрузок не согласован."
    Dim file As Long, width As Long, i As Long, j As Long, field() As Double, fraction As Double, factor As Double
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    On Error GoTo Failed
    field = mLongest(1): width = UBound(field) - LBound(field) + 1
    file = FreeFile: Open folder & "\LongestHistory.bin" For Output As #file: Close #file: file = 0
    file = FreeFile: Open folder & "\LongestHistory.bin" For Binary Access Write As #file
    Put #file, , width
    For i = 1 To mLongest.Count
        field = mLongest(i)
        If UBound(field) - LBound(field) + 1 <> width Then Err.Raise 5, , "Размер поля в снимке изменился."
        For j = LBound(field) To UBound(field): Put #file, , field(j): Next j
    Next i
    Close #file: file = 0
    file = FreeFile: Open folder & "\LongestLoadTrace.bin" For Output As #file: Close #file: file = 0
    file = FreeFile: Open folder & "\LongestLoadTrace.bin" For Binary Access Write As #file
    i = mLongest.Count: Put #file, , i
    For i = 1 To mLongest.Count
        mLongestTrace.ReadPoint i, fraction, factor
        Put #file, , fraction: Put #file, , factor
    Next i
    Close #file: file = 0
    Exit Sub
Failed:
    errorNumber = Err.Number: errorSource = Err.Source: errorDescription = Err.Description
    On Error Resume Next
    If file > 0 Then Close #file
    On Error GoTo 0
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Требует полного совпадения принятого префикса, включая все компоненты каждого поля.
Private Function TestExtendsReturned(ByVal branch As Collection) As Boolean
    If branch Is Nothing Then Exit Function
    If branch.Count <= mLast.Count Then Exit Function
    Dim a() As Double, b() As Double, i As Long, j As Long
    For i = 1 To mLast.Count
        a = mLast(i): b = branch(i)
        For j = LBound(a) To UBound(a)
            If a(j) <> b(j) Then Exit Function
        Next j
    Next i
    TestExtendsReturned = True
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает параметры того же пути, что TestMaterialPath; доля постоянной нагрузки сохраняется явно.
Friend Function TestMaterialLoadTrace(ByVal returnedPeak As Boolean, Optional ByVal terminalPeak As Boolean = False) As CCoupledLoadTrace
    If mLast Is Nothing Then Exit Function
    If returnedPeak Then
        If TestExtendsReturned(mBeforeReturn) Then
            Set TestMaterialLoadTrace = mBeforeReturnTrace
        ElseIf TestExtendsReturned(mLongest) Then
            Set TestMaterialLoadTrace = mLongestTrace
        ElseIf terminalPeak Then
            Set TestMaterialLoadTrace = mLastTrace
        End If
    Else
        Set TestMaterialLoadTrace = mLastTrace
    End If
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
Friend Function TestMaterialPath(ByVal returnedPeak As Boolean, ByRef terminalLambda As Double, _
        Optional ByVal terminalPeak As Boolean = False) As Collection
    If mLast Is Nothing Then Exit Function
    If returnedPeak Then
        If TestExtendsReturned(mBeforeReturn) Then
            Set TestMaterialPath = mBeforeReturn
            terminalLambda = mBeforeReturnLambda
        ElseIf TestExtendsReturned(mLongest) Then
            Set TestMaterialPath = mLongest
            terminalLambda = mLongestLambda
        ElseIf terminalPeak Then
            Set TestMaterialPath = mLast
            terminalLambda = mLastLambda
        End If
    Else
        Set TestMaterialPath = mLast
        terminalLambda = mLastLambda
    End If
End Function
