# ДЛЯ ТЕСТОВ. Начинает снятие сдвига с улучшенного поля прямой оконной поправки.
param(
    [Parameter(Mandatory)][string]$Source,
    [string]$Continuation
)
$ErrorActionPreference = 'Stop'

$Source = $Source.Replace("`r`n", "`n")
$site = '        solved = RemoveDefect(initial, mInitialNorm, maximumCalls, mRestrictStageGrowth, mEvaluations)'
if ([regex]::Matches($Source, [regex]::Escape($site)).Count -ne 1) {
    throw 'Не найдена точка запуска многостадийной оконной поправки.'
}
$trial = @'
        Dim defectNorm As Double: defectNorm = mInitialNorm
        If used > 0 And mEvaluations + 3 < maximumCalls Then
            TestSelectDefectAnchor initial, result, defectNorm, mEvaluations
        End If
        solved = RemoveDefect(initial, defectNorm, maximumCalls, mRestrictStageGrowth, mEvaluations)
'@
$Source = $Source.Replace($site, $trial.Replace("`r`n", "`n"))
$Source += @'

' Прямая поправка возвращает последнее улучшенное поле. Сдвиг перестраивается только по точной невязке этого поля.
Private Sub TestSelectDefectAnchor(ByRef initial() As Double, ByRef improved() As Double, _
        ByRef defectNorm As Double, ByRef evaluations As Long)
    Dim i As Long, moved As Boolean
    For i = 1 To UBound(initial)
        If initial(i) <> improved(i) Then moved = True: Exit For
    Next i
    If Not moved Then Exit Sub
    Dim residual() As Double, unused() As Double, improvedNorm As Double, keep As Boolean
    evaluations = evaluations + 1
    If Not TryEvaluate(improved, False, residual, unused) Then Exit Sub
    improvedNorm = MaximumResidual(residual): keep = (improvedNorm < defectNorm)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestWindowDefectWarmStart.csv" For Append As #channel
    Write #channel, defectNorm, improvedNorm, Abs(CLng(keep)), evaluations
    Close #channel
    If Not keep Then Exit Sub
    initial = improved: mDefect = residual: defectNorm = improvedNorm
End Sub
'@
if ($Continuation) {
    $site = '    If splitArc Then choiceCount = 3'
    $Continuation = $Continuation.Replace("`r`n", "`n")
    if ([regex]::Matches($Continuation, [regex]::Escape($site)).Count -ne 1) {
        throw 'Не найдена точка очередности прямой и многостадийной поправок.'
    }
    $order = @'
    ' На шаге смены направления сохраняем раннюю обычную пробу.
    ' На остальных шагах прямая и многостадийная пробы используют один корректор.
    If splitArc And Not mWindowTurned Then splitArc = False
    If splitArc Then choiceCount = 3
'@
    $Continuation = $Continuation.Replace($site, $order.Replace("`r`n", "`n"))
}
return @{ Corrector = $Source; Continuation = $Continuation }
