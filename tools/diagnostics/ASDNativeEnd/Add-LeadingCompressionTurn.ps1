# ДЛЯ ТЕСТОВ. Сравнивает раннюю пробу роста сжатия с обычным выбором, основанным на новом кандидате.
param([Parameter(Mandatory)][string]$Source)
$site='    If TryAdvanceToPathOrigin(factor) Then AdvanceField = True: Exit Function'
if ($Source.Split([string[]]@($site),[StringSplitOptions]::None).Length -ne 2) {throw 'Изменилась точка продолжения поля.'}
$early=@'
    If Not mCompressionAdvanceActive And TestCanLeadCompressionTurn(factor) Then
        Dim testBefore As Double, testCount As Long, testAdvanced As Boolean, testChannel As Long
        Dim testPrior As Double: testPrior = factor
        testCount = mFields.Count: testBefore = mBudget.ElapsedSeconds
        testAdvanced = TryAdvanceCompression(factor)
        testChannel = FreeFile
        Open ThisWorkbook.Path & "\TestLeadingCompressionTurn.tsv" For Append As #testChannel
        Print #testChannel, testCount & vbTab & testPrior & vbTab & factor & vbTab & _
            CLng(testAdvanced) & vbTab & testBefore & vbTab & mBudget.ElapsedSeconds
        Close #testChannel
        If testAdvanced Then AdvanceField = True: Exit Function
    End If
'@
$method=@'
' -------------------- ДЛЯ ТЕСТОВ --------------------
' Предлагает ограниченный шаг после уже принятого резкого поворота поля с убыванием нагрузки.
Private Function TestCanLeadCompressionTurn(ByVal factor As Double) As Boolean
    If mCompressionAdvances <> 0 Then Exit Function
    If mDesignIndex = 0 Or mFields.Count < 3 Or mFields.Count <= mVariableStart + 1 Then Exit Function
    If Not mSolver.HasPrincipalBoundaries Then Exit Function
    If mPolicy.IsMaterialStrainLocalized(mSolver.GoverningMaterialUse(True)) Then Exit Function
    Dim fraction As Double, prior As Double
    mTrace.ReadPoint mFields.Count - 1, fraction, prior
    If fraction <> 1# Or factor >= prior Then Exit Function
    Dim older() As Double, anchor() As Double, last() As Double
    Dim forward As Double, priorDistance As Double, moved As Double
    older = mFields(mFields.Count - 2): anchor = mFields(mFields.Count - 1): last = mFields(mFields.Count)
    moved = mSolver.SpatialFieldDistance(anchor, last)
    If Not mSolver.SpatialIncrementAdvances(older, anchor, last, forward, priorDistance) Then Exit Function
    ' Те же угловой и размерный критерии, что у проверки нового пробного поля.
    TestCanLeadCompressionTurn = (moved > STEP_GROWTH * priorDistance And forward < 0.5 * moved)
End Function
'@
return $Source.Replace($site,$early+[Environment]::NewLine+$site)+[Environment]::NewLine+$method
