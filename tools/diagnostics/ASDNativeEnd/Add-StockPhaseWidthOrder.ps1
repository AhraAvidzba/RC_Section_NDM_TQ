# ДЛЯ ТЕСТОВ. Сначала пробует штатные деления недавней успешной ширины.
param([Parameter(Mandatory)][string]$Source, [switch]$RequireContraction)

function Replace-SingleFragment([string]$Text, [string]$Before, [string]$After) {
    if ($Text.Split([string[]]@($Before), [StringSplitOptions]::None).Length -ne 2) {
        throw "Нет уникальной замены $Before"
    }
    return $Text.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Source=$Source.Replace("`r`n","`n")
$marker='        For attempt = firstAttempt To lastAttempt'
$loop=@'
        Dim testOrderedAttempt As Long, testExtra As Long, testPreferredCut As Long
        Dim testFirstWidth As Double, testWidthLimit As Double, testChannel As Long
        testExtra = 0: testFirstWidth = STEP_GROWTH * nominal
        If sweep = fsTangent And firstAttempt = 0 And mTryOrdinary And mDesignIndex > 0 And _
                previousFraction = 1# And factor > previousLoad And mPreviousPhaseWidth > 0# And _
                material Is Nothing And deferredMaterial Is Nothing Then
            testWidthLimit = Sqr(STEP_GROWTH) * mPreviousPhaseWidth
            testPreferredCut = 0
            Do While testPreferredCut <= lastAttempt
                If testFirstWidth / (2# ^ testPreferredCut) <= testWidthLimit Then Exit Do
                testPreferredCut = testPreferredCut + 1
            Loop
            If testPreferredCut > 0 And testPreferredCut <= lastAttempt Then
                testExtra = lastAttempt - testPreferredCut + 1
                testChannel = FreeFile
                Open ThisWorkbook.Path & "\TestStockPhaseOrder.tsv" For Append As #testChannel
                Print #testChannel, mFields.Count & vbTab & testFirstWidth & vbTab & mPreviousPhaseWidth & _
                    vbTab & testWidthLimit & vbTab & testPreferredCut & vbTab & mBudget.ElapsedSeconds
                Close #testChannel
            End If
        End If
        For testOrderedAttempt = firstAttempt To lastAttempt + testExtra
            attempt = testOrderedAttempt
            If testExtra > 0 Then
                If testOrderedAttempt < testExtra Then
                    attempt = testPreferredCut + testOrderedAttempt
                Else
                    attempt = testOrderedAttempt - testExtra
                    ' На отказе начальные бюджеты и исходный порядок доступны полностью.
                    If attempt = 0 Then
                        Erase availableCalls: Erase deferredSeed
                        tangentStep = 0#
                        testChannel = FreeFile
                        Open ThisWorkbook.Path & "\TestStockPhaseFallback.tsv" For Append As #testChannel
                        Print #testChannel, mFields.Count & vbTab & mBudget.ElapsedSeconds
                        Close #testChannel
                    End If
                End If
            End If
'@
$Source=Replace-SingleFragment $Source $marker $loop
$end='NextCut:'+"`n"+'        Next attempt'
$Source=Replace-SingleFragment $Source $end ('NextCut:'+"`n"+'        Next testOrderedAttempt')
$marker='                    probeFraction = 0.01 * priorDistance / h'
$before=@'
                    Dim testPredictionWidth As Double: testPredictionWidth = h
                    ' Перестановка делений не меняет точку построения первой касательной.
                    If testOrderedAttempt < testExtra Then testPredictionWidth = testFirstWidth
                    probeFraction = 0.01 * priorDistance / testPredictionWidth
'@
$Source=Replace-SingleFragment $Source $marker $before
$Source=Replace-SingleFragment $Source 'anchor, factor, h, probeFraction, forecast, guess, tangentPhase' 'anchor, factor, testPredictionWidth, probeFraction, forecast, guess, tangentPhase'
$Source=Replace-SingleFragment $Source 'tangentStep = h: tangentRevision = mSolver.AcceptedRevision' 'tangentStep = testPredictionWidth: tangentRevision = mSolver.AcceptedRevision'
if ($RequireContraction) {
    $marker='Private mPreviousPhaseWidth As Double'
    $Source=Replace-SingleFragment $Source $marker ($marker+"`n"+'Private mTestPreviousStepContracted As Boolean')
    $marker='    Dim tangentOrigin As Double, tangentRevision As Long, stepScale As Double'
    $begin=@'
    Dim testRejectedAtStart As Long, testHadRecentContraction As Boolean
    testRejectedAtStart = mRejected
    testHadRecentContraction = mTestPreviousStepContracted: mTestPreviousStepContracted = False
'@
    $Source=Replace-SingleFragment $Source $marker ($marker+"`n"+$begin)
    $marker='        If sweep = fsTangent And firstAttempt = 0 And mTryOrdinary And mDesignIndex > 0 And _'
    $Source=Replace-SingleFragment $Source $marker '        If testHadRecentContraction And sweep = fsTangent And firstAttempt = 0 And mTryOrdinary And mDesignIndex > 0 And _'
    $marker='                        If material Is Nothing Then mPreviousPhaseWidth = h'
    $accept=@'
                        ' Сужаем предстоящую пробу только после фактического отказа на предыдущем шаге.
                        mTestPreviousStepContracted = (material Is Nothing And mRejected > testRejectedAtStart)
'@
    $Source=Replace-SingleFragment $Source $marker ($marker+"`n"+$accept)
}
return $Source
