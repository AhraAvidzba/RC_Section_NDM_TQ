# ДЛЯ ТЕСТОВ. После смены направления окна пробует обычный шаг на той же принятой истории.
param(
    [Parameter(Mandatory)][string]$Source,
    [switch]$WaitForRegrowth
)
$ErrorActionPreference = 'Stop'

$start = '            If AdvanceWindow(factor) Then AdvanceContinuation = True: Exit Function'
$Source = $Source.Replace("`r`n", "`n")
if ([regex]::Matches($Source, [regex]::Escape($start)).Count -ne 1) {
    throw 'Не найдена точка переключения оконного продолжения.'
}
$probe = @'
            ' После поворота новая секущая окна может потребовать дорогого сокращения шага.
            ' Обычная проба сохраняет принятую ревизию и допускает возврат к подготовленному окну.
            If mWindowTurned Then
                Dim revisionBeforeTurn As Long, timeBeforeTurn As Double, turnIndex As Long, used As Boolean
                revisionBeforeTurn = mSolver.AcceptedRevision: timeBeforeTurn = mBudget.ElapsedSeconds
                turnIndex = mFields.Count
                used = AdvanceField(factor)
                Dim turnChannel As Long: turnChannel = FreeFile
                Open ThisWorkbook.Path & "\TestOrdinaryWindowTurn.csv" For Append As #turnChannel
                Write #turnChannel, turnIndex, Abs(CLng(used)), factor, timeBeforeTurn, mBudget.ElapsedSeconds
                Close #turnChannel
                If used Then
                    mWindowWidth = 0#: mWindowRearmIndex = mFields.Count + 3
                    AdvanceContinuation = True: Exit Function
                End If
                If mSolver.AcceptedRevision <> revisionBeforeTurn Then InvalidInput "Отказ обычного шага изменил историю материала."
                mSolver.DiscardStep
                If mBudget.IsExpired Then Exit Function
            End If
'@
if ($WaitForRegrowth) {
    $probe = $probe.Replace('If mWindowTurned Then', 'If TestWindowRegrew(factor) Then')
    $marker = 'Private mWindowUseLastStep As Boolean, mWindowTurned As Boolean'
    if ([regex]::Matches($Source, [regex]::Escape($marker)).Count -ne 1) {
        throw 'Не найдены признаки поворота принятой ветви.'
    }
    $Source = $Source.Replace($marker, $marker + "`n" + 'Private mTestTurnPeak As Double, mTestTurnDeclined As Boolean')
    $Source += @'

' Отдаёт приоритет обычной поправке один раз после восстановления роста на той же принятой истории.
Private Function TestWindowRegrew(ByVal factor As Double) As Boolean
    If mWindowTurned Then
        mTestTurnPeak = factor: mTestTurnDeclined = False
        Exit Function
    End If
    If Not mWindowUseLastStep Or mTestTurnPeak <= 0# Then Exit Function
    If factor < mTestTurnPeak Then mTestTurnDeclined = True
    If Not mTestTurnDeclined Or factor <= mTestTurnPeak Or factor <> mPeak Then Exit Function
    mTestTurnPeak = 0#: mTestTurnDeclined = False
    TestWindowRegrew = True
End Function
'@
}
$Source.Replace($start, $probe.Replace("`r`n", "`n") + "`n" + $start)
