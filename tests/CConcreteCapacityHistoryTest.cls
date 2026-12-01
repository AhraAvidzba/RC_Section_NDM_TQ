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

' -------------------- ДЛЯ ТЕСТОВ --------------------
Private Sub ICoupledContinuationProgress_Report(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal meta As CResultMeta)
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
    Set mLast = fields
    mLastLambda = factor
    Set mLastTrace = Nothing
    If Not trace Is Nothing Then Set mLastTrace = trace.CopyPrefix(fields.Count)
    If mLongest Is Nothing Then Set mLongest = fields
    If fields.Count >= mLongest.Count Then
        Set mLongest = fields
        mLongestLambda = factor
        Set mLongestTrace = mLastTrace
    End If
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
Friend Function TestMaterialLoadTrace(ByVal returnedPeak As Boolean) As CCoupledLoadTrace
    If mLast Is Nothing Then Exit Function
    If returnedPeak Then
        If TestExtendsReturned(mBeforeReturn) Then
            Set TestMaterialLoadTrace = mBeforeReturnTrace
        ElseIf TestExtendsReturned(mLongest) Then
            Set TestMaterialLoadTrace = mLongestTrace
        End If
    Else
        Set TestMaterialLoadTrace = mLastTrace
    End If
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
Friend Function TestMaterialPath(ByVal returnedPeak As Boolean, ByRef terminalLambda As Double) As Collection
    If mLast Is Nothing Then Exit Function
    If returnedPeak Then
        If TestExtendsReturned(mBeforeReturn) Then
            Set TestMaterialPath = mBeforeReturn
            terminalLambda = mBeforeReturnLambda
        ElseIf TestExtendsReturned(mLongest) Then
            Set TestMaterialPath = mLongest
            terminalLambda = mLongestLambda
        End If
    Else
        Set TestMaterialPath = mLast
        terminalLambda = mLastLambda
    End If
End Function
