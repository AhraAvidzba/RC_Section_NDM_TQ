# ДЛЯ ТЕСТОВ. Сначала пробует штатные деления недавней успешной ширины.
param(
    [Parameter(Mandatory)][string]$Source,
    [switch]$RequireContraction,
    [ValidateRange(1,2)][int]$RejectionLookback=1,
    [switch]$ConfirmSpeculativeDrop,
    [switch]$RetainVerifiedDrop,
    [switch]$RespectMaterialProbeOrder
)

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
    $Source=Replace-SingleFragment $Source $marker ($marker+"`n"+'Private mTestWidthMemory As Long')
    $marker='    mPreviousPhaseWidth = 0#: mPhaseStepOnBranch = False'+"`n"+'    mCompressionAdvanceActive = False: mCompressionSignPlanes = False: mCompressionAdvances = 0'
    $Source=Replace-SingleFragment $Source $marker ($marker+"`n"+'    mTestWidthMemory = 0')
    $marker='    Dim tangentOrigin As Double, tangentRevision As Long, stepScale As Double'
    $begin=@'
    Dim testRejectedAtStart As Long, testHadRecentContraction As Boolean
    testRejectedAtStart = mRejected
    testHadRecentContraction = (mTestWidthMemory > 0)
    If testHadRecentContraction Then mTestWidthMemory = mTestWidthMemory - 1
'@
    $Source=Replace-SingleFragment $Source $marker ($marker+"`n"+$begin)
    $marker='        If sweep = fsTangent And firstAttempt = 0 And mTryOrdinary And mDesignIndex > 0 And _'
    $Source=Replace-SingleFragment $Source $marker '        If testHadRecentContraction And sweep = fsTangent And firstAttempt = 0 And mTryOrdinary And mDesignIndex > 0 And _'
    $marker='                        If material Is Nothing Then mPreviousPhaseWidth = h'
    $accept=@'
                        ' При отказе запоминаем малую ширину на ограниченное число следующих шагов.
                        If Not material Is Nothing Then
                            mTestWidthMemory = 0
                        ElseIf mRejected > testRejectedAtStart Then
                            mTestWidthMemory = {REJECTION_LOOKBACK}
                        End If
'@
    $Source=Replace-SingleFragment $Source $marker ($marker+"`n"+$accept.Replace('{REJECTION_LOOKBACK}', [string]$RejectionLookback))
}
if ($RespectMaterialProbeOrder) {
    $site = '                material Is Nothing And deferredMaterial Is Nothing Then'
    $Source = Replace-SingleFragment $Source $site `
        '                material Is Nothing And deferredMaterial Is Nothing And lastTangentCut = middleCut Then'
}
if ($ConfirmSpeculativeDrop) {
    $marker='                    '' На самом максимуме сохраняем штатную проверку спада. Поправка сжатия нужна при развороте после восстановления нагрузки ниже максимума.'
    $guard=@'
                    ' Первый спад после перестановки ширин проверяем исходной очередностью.
                    If testOrderedAttempt < testExtra And found < factor And use < bandFloor Then
                        testChannel = FreeFile
                        Open ThisWorkbook.Path & "\TestStockSpeculativeDrop.tsv" For Append As #testChannel
                        Print #testChannel, mFields.Count & vbTab & factor & vbTab & found & vbTab & h
                        Close #testChannel
                        mSolver.DiscardStep
                        mRejected = mRejected + 1
                        testOrderedAttempt = testExtra - 1
                        GoTo NextCut
                    End If
'@
    if ($RetainVerifiedDrop) {
        $marker='                        If endVerified Then mEndPhysicalLimit = material.LimitValue'
        $guard=@'
                        ' Сохраняем поле, которое уже прошло проверки допустимости и направления.
                        If testOrderedAttempt < testExtra And found < factor And use < bandFloor And _
                                material Is Nothing And Not endVerified Then
                            testRetainedField = field: testRetainedPhase = phase
                            testRetainedLoad = found: testRetainedTarget = desiredCoordinate: testRetainedWidth = h
                            testRetainedRevision = mSolver.AcceptedRevision: testRetainedReady = True
                            testChannel = FreeFile
                            Open ThisWorkbook.Path & "\TestStockSpeculativeDrop.tsv" For Append As #testChannel
                            Print #testChannel, mFields.Count & vbTab & factor & vbTab & found & vbTab & h
                            Close #testChannel
                            mSolver.DiscardStep
                            mRejected = mRejected + 1
                            testOrderedAttempt = testExtra - 1
                            GoTo NextCut
                        End If
'@
        $decl='        Dim testOrderedAttempt As Long, testExtra As Long, testPreferredCut As Long'
        $retained=@'
        Dim testRetainedField() As Double, testRetainedPhase() As Double, testRetainedReady As Boolean
        Dim testRetainedLoad As Double, testRetainedTarget As Double, testRetainedWidth As Double
        Dim testRetainedRevision As Long, testRetainedRestored As Boolean
'@
        $Source=Replace-SingleFragment $Source $decl ($decl+"`n"+$retained)
        $end='NextCut:'+"`n"+'        Next testOrderedAttempt'
        $resume=@'
NextCut:
            ' После проверенных широких делений повторяем приёмку сохранённого поля.
            If testRetainedReady And testOrderedAttempt = testExtra + testPreferredCut - 1 Then
                testRetainedReady = False
                If Not mBudget.IsExpired And testRetainedRevision = mSolver.AcceptedRevision Then
                    testRetainedRestored = mSolver.TryRestoreControlledTrial(mOffset, mDirection, _
                        testRetainedPhase, testRetainedTarget, testRetainedLoad, testRetainedField, mAbsolute, mRelative)
                    testChannel = FreeFile
                    Open ThisWorkbook.Path & "\TestStockRestoredDrop.tsv" For Append As #testChannel
                    Print #testChannel, mFields.Count & vbTab & testPreferredCut & vbTab & testRetainedLoad & _
                        vbTab & CLng(testRetainedRestored) & vbTab & mBudget.ElapsedSeconds
                    Close #testChannel
                    If testRetainedRestored Then
                        phase = testRetainedPhase: desiredCoordinate = testRetainedTarget
                        found = testRetainedLoad: h = testRetainedWidth: solved = True
                        Set plane = New CCoupledFieldPhaseControl: plane.Initialize phase, desiredCoordinate: Set selected = plane
                        GoTo InspectSolvedTrial
                    End If
                End If
                mSolver.DiscardStep
            End If
        Next testOrderedAttempt
'@
        $Source=Replace-SingleFragment $Source $end $resume
    }
    $Source=Replace-SingleFragment $Source $marker ($guard+"`n"+$marker)
}
return $Source
