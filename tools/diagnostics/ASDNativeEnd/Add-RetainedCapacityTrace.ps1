# ДЛЯ ТЕСТОВ. Сохраняет выбранную ветвь после отклонения более слабого повтора.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$BranchWriter
)
$ErrorActionPreference = 'Stop'
$Source = $Source.Replace("`r`n", "`n")
$site = @'
    Else
        ReportAcceptedProgress progress, originalFields, acceptedTrace, result.ResultMeta
    End If
    Set SolveCapacityFixed = result
'@
$site = $site.Replace("`r`n", "`n").TrimEnd()
if ($Source.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
    throw 'Не найдена точка публикации сохранённой ветви.'
}
$replacement = $site.Replace('        ReportAcceptedProgress', "        TestRetainCapacityTrace originalFields, acceptedTrace, repeatedFields, repeatedTrace`n        ReportAcceptedProgress")
$pathExpression = '"\" & fileName'
$writer = $BranchWriter.Replace('TestWriteAcceptedBranch', 'TestWriteRetainedCapacityBranch').
    Replace('ByVal trace As CCoupledLoadTrace)', 'ByVal trace As CCoupledLoadTrace, ByVal fileName As String)').
    Replace('"\TestAcceptedBranch.bin"', $pathExpression)
if (!$writer.Contains('ByVal fileName As String') -or !$writer.Contains($pathExpression)) {
    throw 'Не удалось настроить имена файлов принятой и отклонённой ветвей.'
}
$Source.Replace($site, $replacement) + "`n" + $writer + "`n" + @'

' Сохраняет численные поля выбранного результата и оставляет отдельный протокол отклонённого повтора.
Friend Sub TestRetainCapacityTrace(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, _
        ByVal rejected As Collection, ByVal rejectedTrace As CCoupledLoadTrace)
    If fields Is Nothing Or trace Is Nothing Then Exit Sub
    If fields.Count < 1 Or fields.Count <> trace.Count Then Exit Sub
    If Not rejected Is Nothing And Not rejectedTrace Is Nothing Then
        If rejected.Count > 0 And rejected.Count = rejectedTrace.Count Then
            Dim rejectedName As String, attempt As Long
            Do
                attempt = attempt + 1
                rejectedName = "TestRejectedRetryBranch" & CStr(attempt) & ".bin"
            Loop While Len(Dir$(ThisWorkbook.Path & "\" & rejectedName)) > 0
            TestWriteRetainedCapacityBranch rejected, rejectedTrace, rejectedName
        End If
    End If
    TestWriteRetainedCapacityBranch fields, trace, "TestAcceptedBranch.bin"
End Sub
'@
