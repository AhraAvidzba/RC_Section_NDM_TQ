# -------------------- ДЛЯ ТЕСТОВ --------------------
# Записывает решения штатного регулятора. Принудительный отказ включается отдельно для проверки отката.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$BranchWriter,
    [int]$RejectAfter = -1,
    [switch]$UseAdjacentInitialWindow,
    [switch]$NarrowAdjacentWindow,
    [switch]$ExactAdjacentPhase,
    [switch]$OrthogonalPhaseTrust,
    [switch]$ReplayInitialWindow,
    [switch]$ExtendFixedPhaseBudget,
    [switch]$TraceWindowTrials,
    [switch]$PreferShortWindowAfterContraction,
    [switch]$ProbeHalfInitialWindow,
    [switch]$PreferOrdinaryAfterOrdinaryWindow,
    [switch]$PreferOrdinaryOnFirstCut,
    [switch]$CloseContractedWindowGap,
    [switch]$ResumeAcceptedWindow
)

# Заменяет единственную точку инструментирования и выявляет расхождение с исходником.
function Replace-SingleFragment([string]$Text, [string]$Before, [string]$After) {
    if ($Text.Split([string[]]@($Before), [StringSplitOptions]::None).Length -ne 2) {
        throw "Недоступна точка записи штатного окна: $Before"
    }
    return $Text.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Source = $Source.Replace("`r`n", "`n")
$writerPath = '    path = ThisWorkbook.Path & "\TestAcceptedBranch.bin"'
$writerWithAttempts = @'
    Static testStarted As Boolean
    path = ThisWorkbook.Path & "\TestAcceptedBranch.bin"
    If Not testStarted Then
        testStarted = True
        If Len(Dir$(path)) > 0 Then
            ' Новый экземпляр продолжения открывает отдельную историю. Последний файл сохраняет привычное имя.
            Dim testAttempt As Long, previousPath As String
            Do
                testAttempt = testAttempt + 1
                previousPath = ThisWorkbook.Path & "\TestAcceptedBranchAttempt" & Format$(testAttempt, "000") & ".bin"
            Loop While Len(Dir$(previousPath)) > 0
            FileCopy path, previousPath
        End If
    End If
'@
$BranchWriter = Replace-SingleFragment $BranchWriter $writerPath $writerWithAttempts
if ($CloseContractedWindowGap) {
    $site = '        width = 0.5 * width' + "`n" + '    Next cut' + "`n" + 'End Function'
    $Source = Replace-SingleFragment $Source $site $site.Replace('0.5 * width', 'width / WINDOW_SPAN')
}
if ($ReplayInitialWindow) {
    $site = '    CopyInitial fields, trace'
    $Source = Replace-SingleFragment $Source $site ('    If designBranch Is Nothing Then TestLoadCondensedPrefix fields, trace' + "`n" + $site)
    $Source += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'CondensedPrefix.txt') -Raw -Encoding UTF8).Replace("`r`n", "`n")
}
if ($ResumeAcceptedWindow) {
    $site = '    mSolver.UseJointSpectralTangent' + "`n" + '    If FinishPathOrigin(factor) Then Exit Sub'
    $Source = Replace-SingleFragment $Source $site ($site.Replace("`n", "`n" + '    If designBranch Is Nothing Then TestRestoreWindowCheckpoint' + "`n"))
    $Source += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'NativeWindowCheckpoint.txt') -Raw -Encoding UTF8).Replace("`r`n", "`n")
}
$site = '    Set fields = mFields: Set trace = mTrace'
$Source = Replace-SingleFragment $Source $site ($site + "`n" + '    If mFields.Count > 0 Then TestWriteAcceptedBranch mFields, mTrace')
$site = '    InitialWindowWidth = GeomMin(WINDOW_WIDTH, MedianStep(LONG_WINDOW))'
$initialWindow = $site
if ($NarrowAdjacentWindow) {
    # Центр промежутка между исходным окном и первым делением пополам.
    $initialWindow += "`n" + '    If mWindowFirstIndex = 0 Then InitialWindowWidth = InitialWindowWidth * 0.5 * (1# + 0.5 * WINDOW_SPAN)'
    $stage = '    corrector.Configure WINDOW_SPAN, (mode <> wcStages), (mode <> wcDirect), postPeak'
    $narrow = @'
    Dim testSpan As Double: testSpan = WINDOW_SPAN
    If mFields.Count = mWindowFirstIndex Then testSpan = {SPAN}
{BUDGET}
    corrector.Configure testSpan, (mode <> wcStages), (mode <> wcDirect), postPeak, {ORTHOGONAL}
'@
    $narrow = $narrow.Replace('{SPAN}', $(if ($ExactAdjacentPhase) { '1#' } else { '1.01' }))
    $narrow = $narrow.Replace('{BUDGET}', $(if ($ExtendFixedPhaseBudget) {
            '    If testSpan = 1# Then calls = 320'
        } else { '' }))
    $Source = Replace-SingleFragment $Source $stage ($narrow.Replace('{ORTHOGONAL}', $(if ($OrthogonalPhaseTrust) { 'True' } else { 'False' })))
    $trial = '            If ready Then ready = AcceptWindowTrial(previous, anchor, phase, origin, coordinate, width, spacing, factor, _' + "`n" +
        '                field, current, mode, revision, moved, forward)'
    $record = @'
            If mFields.Count = mWindowFirstIndex Or (ready And mFields.Count = mWindowFirstIndex + 1) Then
                Dim testChannel As Long: testChannel = FreeFile
                Open ThisWorkbook.Path & "\TestInitialWindowTrials.csv" For Append As #testChannel
                Write #testChannel, cut, choice, mode, width, current, arcCalls, arcNorm, Abs(CLng(ready)), mBudget.ElapsedSeconds
                Close #testChannel
            End If
'@
    $Source = Replace-SingleFragment $Source $trial ($trial + "`n" + $record)
} elseif ($UseAdjacentInitialWindow) {
    # Соседний диапазон [ширина / WINDOW_SPAN, ширина] закрывает зазор до первого штатного окна.
    $initialWindow += "`n" + '    If mWindowFirstIndex = 0 Then InitialWindowWidth = InitialWindowWidth / WINDOW_SPAN'
}
$Source = Replace-SingleFragment $Source $site ($initialWindow + "`n" +
    '    If InitialWindowWidth > 0# Then TestWriteNativeWindowStart factor, latest, prior, earlier, InitialWindowWidth')
if ($TraceWindowTrials) {
    $site = '            ready = SolveWindowTrial(mode, phase, coordinate, width, guess, factor, current, field, calls, _'
    $Source = Replace-SingleFragment $Source $site ('            Dim testTrialStart As Double: testTrialStart = mBudget.ElapsedSeconds' + "`n" + $site)
    $site = '                field, current, mode, revision, moved, forward)'
    $note = @'
            Dim testTrialFile As Long: testTrialFile = FreeFile
            Open ThisWorkbook.Path & "\TestNativeWindowTrials.csv" For Append As #testTrialFile
            Write #testTrialFile, mFields.Count - Abs(CLng(ready)), cut, choice, mode, width, calls, arcCalls, arcNorm, _
                Abs(CLng(ready)), current, testTrialStart, mBudget.ElapsedSeconds
            Close #testTrialFile
'@
    $Source = Replace-SingleFragment $Source $site ($site + "`n" + $note)
}
if ($PreferShortWindowAfterContraction -or $ProbeHalfInitialWindow) {
    $triggers = @()
    if ($ProbeHalfInitialWindow) { $triggers += '(mFields.Count = mWindowFirstIndex And mWindowAccepted = 0)' }
    if ($PreferShortWindowAfterContraction) { $triggers += 'TestPreferShortWindow(factor)' }
    $site = '    For cut = 0 To WINDOW_CUTS'
    $order = @'
    Dim firstCut As Long
    If {SHORT_WINDOW} Then firstCut = -1: width = 0.5 * width
    For cut = firstCut To WINDOW_CUTS
'@
    $Source = Replace-SingleFragment $Source $site ($order.Replace('{SHORT_WINDOW}', ($triggers -join ' Or ')))
    $site = "            If splitArc Then`n"
    $choice = @'
            If cut < 0 Then
                If choice > 1 Then Exit For
                mode = wcOrdinary
            ElseIf splitArc Then
'@
    $Source = Replace-SingleFragment $Source $site ($choice.Replace("`r`n", "`n").TrimEnd() + "`n")
    $site = '        width = 0.5 * width' + "`n" + '    Next cut'
    $Source = Replace-SingleFragment $Source $site ('        If cut < 0 Then width = 2# * width Else width = 0.5 * width' + "`n" + '    Next cut')
}
if ($PreferShortWindowAfterContraction) {
    $site = 'Private mWindowArcCalls As Long, mWindowArcNorm As Double'
    $Source = Replace-SingleFragment $Source $site ($site + "`n" + 'Private mTestLastWindowOrdinary As Boolean')
    $site = '                mWindowAccepted = mWindowAccepted + 1'
    $Source = Replace-SingleFragment $Source $site ($site + "`n" + '                mTestLastWindowOrdinary = (mode = wcOrdinary)')
    $Source += "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' После поворота поля сравнивает наклоны двух принятых приращений.
Private Function TestPreferShortWindow(ByVal factor As Double) As Boolean
    If Not mWindowUseLastStep Or Not mTestLastWindowOrdinary Or mWindowAccepted < 2 Or factor <> mPeak Then Exit Function
    Dim earlier() As Double, previous() As Double, current() As Double
    Dim olderFactor As Double, previousFactor As Double, fraction As Double, index As Long
    Dim olderLength As Double, recentLength As Double
    index = mFields.Count
    mTrace.ReadPoint index - 2, fraction, olderFactor
    If fraction <> 1# Then Exit Function
    mTrace.ReadPoint index - 1, fraction, previousFactor
    If fraction <> 1# Or previousFactor <= olderFactor Or factor <= previousFactor Then Exit Function
    earlier = mFields(index - 2): previous = mFields(index - 1): current = mFields(index)
    olderLength = mSolver.SpatialFieldDistance(earlier, previous)
    recentLength = mSolver.SpatialFieldDistance(previous, current)
    If olderLength <= 0# Or recentLength <= 0# Then Exit Function
    TestPreferShortWindow = ((factor - previousFactor) * olderLength <= 0.25 * (previousFactor - olderFactor) * recentLength)
End Function
'@
}
if ($PreferOrdinaryAfterOrdinaryWindow) {
    $site = 'Private mWindowArcCalls As Long, mWindowArcNorm As Double'
    $Source = Replace-SingleFragment $Source $site ($site + "`n" + 'Private mTestLastOrdinaryWindowIndex As Long')
    $site = '            ElseIf choice = 1 Then' + "`n" + '                mode = wcCombined'
    $previousOrdinary = 'mTestLastOrdinaryWindowIndex = mFields.Count'
    if ($PreferOrdinaryOnFirstCut) { $previousOrdinary = 'cut = 0 And ' + $previousOrdinary }
    $order = @'
            ElseIf (choice = 1) <> ({PREVIOUS_ORDINARY}) Then
                mode = wcCombined
'@
    $Source = Replace-SingleFragment $Source $site ($order.Replace('{PREVIOUS_ORDINARY}', $previousOrdinary))
    $site = '                mWindowAccepted = mWindowAccepted + 1'
    $Source = Replace-SingleFragment $Source $site @'
                mWindowAccepted = mWindowAccepted + 1
                ' Сохраняем номер только принятого обычного шага. После возврата к другой ветви индекс меняется.
                If mode = wcOrdinary Then mTestLastOrdinaryWindowIndex = mFields.Count Else mTestLastOrdinaryWindowIndex = 0
'@
}
$site = '    mActual = actual' + "`n" + '    mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, current: mAccepted = mAccepted + 1'
$accepted = @'
    TestWriteNativeWindowAcceptance mode, width, current, use, moved, forward, done
    mActual = actual
    mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, current: mAccepted = mAccepted + 1
'@
$Source = Replace-SingleFragment $Source $site $accepted
$site = '            If splitArc And choice = 1 Then ordinaryFirst = mWindowTurned Or (arcNorm > 4# * mWindowArcNorm And mWindowArcNorm > 0#)'
$order = @'
            If splitArc And choice = 1 Then
                ordinaryFirst = mWindowTurned Or (arcNorm > 4# * mWindowArcNorm And mWindowArcNorm > 0#)
                TestWriteNativeWindowOrder cut, arcCalls, arcNorm, ordinaryFirst
            End If
'@
$Source = Replace-SingleFragment $Source $site $order

if ($RejectAfter -ge 0) {
    $site = 'Private mWindowFirstIndex As Long, mWindowAccepted As Long, mWindowReturns As Long'
    $Source = Replace-SingleFragment $Source $site ($site + "`n" + 'Private mTestNativeWindowReject As Boolean')
    $site = '    Dim done As Boolean, original() As Double, originalFactor As Double, foundWidth As Double, foundCoordinate As Double'
    $forced = @'
    If mFields.Count = mWindowFirstIndex + {REJECT} Then
        TestWriteNativeWindowRejection revision, factor, current, use
        mTestNativeWindowReject = True
        Exit Function
    End If
'@
    $Source = Replace-SingleFragment $Source $site ($forced.Replace('{REJECT}', [string]$RejectAfter) + "`n" + $site)
    $site = '            If mSolver.AcceptedRevision <> revision And Not ready Then InvalidInput "Отказ оконной пробы изменил историю материала."'
    $Source = Replace-SingleFragment $Source $site ($site + "`n" + '            If mTestNativeWindowReject Then mTestNativeWindowReject = False: Exit Function')
}

$Source + "`n' -------------------- ДЛЯ ТЕСТОВ --------------------`n" +
    "' Сохраняет полную принятую ветвь для независимого восстановления.`n" + $BranchWriter + "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Записывает основание перехода от обычной фазы к оконной.
Private Sub TestWriteNativeWindowStart(ByVal factor As Double, ByVal latest As Double, ByVal prior As Double, _
        ByVal earlier As Double, ByVal width As Double)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestColdWindowHandoff.csv" For Append As #channel
    Write #channel, mFields.Count, factor, latest, prior, earlier, width, mBudget.ElapsedSeconds
    Close #channel
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Записывает принятую поправку перед публикацией новой ревизии материала.
Private Sub TestWriteNativeWindowAcceptance(ByVal mode As Long, ByVal width As Double, ByVal current As Double, _
        ByVal use As Double, ByVal moved As Double, ByVal forward As Double, ByVal done As Boolean)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestWindowPhase.csv" For Append As #channel
    Write #channel, mFields.Count, mode, 0, 1, width, current, use, mSolver.CandidateEquilibriumUse(mAbsolute, mRelative), _
        moved, forward, Abs(CLng(done)), mBudget.ElapsedSeconds, Abs(CLng(mWindowUseLastStep))
    Close #channel
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Записывает порядок после короткой оконной пробы.
Private Sub TestWriteNativeWindowOrder(ByVal cut As Long, ByVal arcCalls As Long, ByVal arcNorm As Double, ByVal ordinaryFirst As Boolean)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestAdaptiveArcOrder.csv" For Append As #channel
    Write #channel, mFields.Count, cut, mWindowArcCalls, mWindowArcNorm, arcCalls, arcNorm, _
        Abs(CLng(mWindowTurned)), Abs(CLng(ordinaryFirst)), mBudget.ElapsedSeconds
    Close #channel
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Записывает вынужденный отказ до принятия пробной ревизии.
Private Sub TestWriteNativeWindowRejection(ByVal revision As Long, ByVal factor As Double, ByVal current As Double, ByVal use As Double)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestWindowRejectedCandidate.csv" For Append As #channel
    Write #channel, mFields.Count, revision, factor, current, mSolver.CandidateEquilibriumUse(mAbsolute, mRelative), use, mBudget.ElapsedSeconds
    Close #channel
End Sub
'@
