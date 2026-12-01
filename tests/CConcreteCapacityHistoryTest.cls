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

' -------------------- ДЛЯ ТЕСТОВ --------------------
Private Sub ICoupledContinuationProgress_Report(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal meta As CResultMeta)
    If Not mLast Is Nothing Then
        If fields.Count < mLast.Count Then Set mBeforeReturn = mLast
    End If
    Set mLast = fields
    If mLongest Is Nothing Then Set mLongest = fields
    If fields.Count >= mLongest.Count Then Set mLongest = fields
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
Friend Function TestMaterialPath(ByVal returnedPeak As Boolean) As Collection
    If mLast Is Nothing Then Exit Function
    If returnedPeak Then
        If TestExtendsReturned(mBeforeReturn) Then
            Set TestMaterialPath = mBeforeReturn
        ElseIf TestExtendsReturned(mLongest) Then
            Set TestMaterialPath = mLongest
        End If
    Else
        Set TestMaterialPath = mLast
    End If
End Function
