# ДЛЯ ТЕСТОВ. После смены направления окна пробует обычный шаг на той же принятой истории.
param([Parameter(Mandatory)][string]$Source)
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
$Source.Replace($start, $probe.Replace("`r`n", "`n") + "`n" + $start)
