# -------------------- ДЛЯ ТЕСТОВ --------------------
# Сравнивает оконную секущую и направленную касательную штатным корректором.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$BranchWriter,
    [Parameter(Mandatory)][double]$InitialWidth,
    [Parameter(Mandatory)][double]$MaximumWidth,
    [Parameter(Mandatory)][int]$PhaseCalls
)

$Source = & (Join-Path $PSScriptRoot 'Add-NativeWindowTrace.ps1') -Source $Source -BranchWriter $BranchWriter -ReplayInitialWindow
$replay = '    mSolver.UseJointSpectralTangent'
$origin = '    If FinishPathOrigin(factor) Then Exit Sub'
$site = $replay + "`n" + $origin
if ($Source.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
    throw 'Недоступна точка сравнения направлений после восстановления материала.'
}
$entry = @'
    If designBranch Is Nothing Then
        TestProbeYieldTurn factor, {INITIAL}, {MAXIMUM}, {CALLS}
        StopUnfinished mBudget.IsExpired, "Завершено сравнение направлений около текучести."
        Exit Sub
    End If
'@
$culture = [Globalization.CultureInfo]::InvariantCulture
$entry = $entry.Replace('{INITIAL}', $InitialWidth.ToString('G17', $culture)).
    Replace('{MAXIMUM}', $MaximumWidth.ToString('G17', $culture)).Replace('{CALLS}', [string]$PhaseCalls)
$Source.Replace($site, $replay + "`n" + $entry.Replace("`r`n", "`n") + "`n" + $origin) + "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Рассчитывает обе фазы от неизменной ревизии без принятия пробных состояний.
Private Sub TestProbeYieldTurn(ByVal factor As Double, ByVal initialWidth As Double, _
        ByVal maximumWidth As Double, ByVal calls As Long)
    Dim anchor() As Double, older() As Double, motion() As Double, phase() As Double
    Dim field() As Double, actual() As Double, loads(1 To 6) As Double
    Dim origin As Double, spacing As Double, rate As Double, width As Double, guess As Double, current As Double
    Dim moved As Double, forward As Double, use As Double, arcNorm As Double, started As Double, errorUse As Double
    Dim mode As Long, trial As Long, index As Long, count As Long, olderIndex As Long, i As Long, revision As Long, channel As Long
    Dim arcCalls As Long, side As Long, point As Long, kind As ECoupledPhysicalLimitKind
    Dim direct As Boolean, ready As Boolean, fits As Boolean
    anchor = mFields(mFields.Count): revision = mSolver.AcceptedRevision
    olderIndex = CLng(GeomMax(mVariableStart + 1, mFields.Count - (LONG_WINDOW - 1)))
    older = mFields(olderIndex): count = UBound(anchor)
    For mode = 0 To 6 Step 6
        If mode = 0 Then
            motion = anchor
            For i = 1 To count: motion(i) = anchor(i) - older(i): Next i
            If Not mSolver.SelectSpatialDirectionControl(older, anchor, motion, phase, origin, spacing) Then _
                InvalidInput "Не подготовлена контрольная секущая окна."
            rate = WindowLoadRate(olderIndex)
        Else
            TestReadYieldDirection factor, anchor, motion, phase, origin, spacing, rate
        End If
        For trial = 0 To 2
            If mBudget.IsExpired Then Exit Sub
            width = GeomMin(maximumWidth, initialWidth * 2.4 ^ trial)
            guess = GeomMax(factor * 0.1, factor + width * rate)
            field = anchor
            For i = 1 To count: field(i) = anchor(i) + (width / spacing) * motion(i): Next i
            index = index + 1
            channel = FreeFile
            Open ThisWorkbook.Path & "\TestPhasePredictions.bin" For Binary Access Write As #channel
            Seek #channel, LOF(channel) + 1
            Put #channel, , index: Put #channel, , guess
            For i = 1 To count: Put #channel, , field(i): Next i
            For i = 1 To count: Put #channel, , phase(i): Next i
            Close #channel
            mSolver.DiscardStep
            started = mBudget.ElapsedSeconds
            For i = 1 To 6: loads(i) = mOffset(i) + guess * mDirection(i): Next i
            current = 0#: moved = 0#: forward = 0#: use = 0#: errorUse = 0#: fits = False
            arcCalls = 0: arcNorm = -1#
            direct = mSolver.TryCheckForceField(loads, field, mAbsolute, mRelative)
            ready = direct
            If direct Then
                current = guess
            Else
                mSolver.DiscardStep
                If Not mBudget.IsExpired Then
                    ready = SolveWindowTrial(wcCombined, phase, origin + width, width, guess, factor, current, _
                        field, calls, False, arcCalls, arcNorm)
                End If
            End If
            If ready Then
                fits = WindowTrialFits(anchor, phase, width, field, current, wcCombined, actual, _
                    moved, forward, use, point, side, kind)
                errorUse = mSolver.CandidateEquilibriumUse(mAbsolute, mRelative)
            End If
            If mSolver.AcceptedRevision <> revision Then InvalidInput "Сравнение направлений изменило принятую историю."
            If fits Then
                channel = FreeFile
                Open ThisWorkbook.Path & "\TestPhaseDirections.bin" For Binary Access Write As #channel
                Seek #channel, LOF(channel) + 1
                Put #channel, , index: Put #channel, , current
                For i = 1 To count: Put #channel, , field(i): Next i
                For i = 1 To count: Put #channel, , phase(i): Next i
                Close #channel
            End If
            channel = FreeFile
            Open ThisWorkbook.Path & "\TestPhaseDirections.csv" For Append As #channel
            Write #channel, index, mode, width, guess, Abs(CLng(ready)), Abs(CLng(fits)), current, use, _
                errorUse, moved, forward, mBudget.ElapsedSeconds
            Close #channel
            channel = FreeFile
            Open ThisWorkbook.Path & "\TestYieldTurnForecast.csv" For Append As #channel
            Write #channel, index, Abs(CLng(direct)), started, mBudget.ElapsedSeconds, arcCalls, arcNorm
            Close #channel
            mSolver.DiscardStep
            If width >= maximumWidth Then Exit For
        Next trial
    Next mode
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает прогноз приращения, подготовленный без будущих равновесий, и строит штатную тензорную фазу.
Private Sub TestReadYieldDirection(ByVal factor As Double, ByRef anchor() As Double, _
        ByRef motion() As Double, ByRef phase() As Double, ByRef origin As Double, _
        ByRef spacing As Double, ByRef rate As Double)
    Dim channel As Long, degrees As Long, i As Long, recorded As Double, loadIncrement As Double
    channel = FreeFile
    Open ThisWorkbook.Path & "\..\..\docs\regression\YieldTurnDirection.bin" For Binary Access Read As #channel
    Get #channel, , degrees: Get #channel, , recorded: Get #channel, , loadIncrement
    If degrees <> UBound(anchor) Or LOF(channel) <> 20 + 8 * degrees Or Abs(recorded - factor) > 0.0000000001 Then
        Close #channel
        InvalidInput "Направленная касательная не относится к последнему принятому полю."
    End If
    ReDim motion(1 To degrees)
    Dim ahead() As Double: ahead = anchor
    For i = 1 To degrees
        Get #channel, , motion(i)
        ahead(i) = ahead(i) + motion(i)
    Next i
    Close #channel
    If Not mSolver.SelectSpatialDirectionControl(anchor, ahead, motion, phase, origin, spacing) Then _
        InvalidInput "Не восстановлена фаза направленной касательной."
    If Abs(1000# * spacing - 1#) > 0.00000005 Then InvalidInput "Нормы направления в VBA и независимом расчёте различаются."
    origin = 0#
    For i = 1 To degrees: origin = origin + phase(i) * anchor(i): Next i
    rate = loadIncrement / spacing
End Sub
'@
