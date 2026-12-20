# ДЛЯ ТЕСТОВ. Добавляет замеры времени к копии класса продолжения.
param([Parameter(Mandatory)][string]$Source, [switch]$TraceTensilePhase,
      [switch]$PreferHalfTensilePhase, [switch]$KeepTensileTrustTrial)

function Replace-SingleFragment([string]$Text, [string]$Before, [string]$After) {
    if ($Text.Split([string[]]@($Before), [StringSplitOptions]::None).Length -ne 2) {
        throw "Нет уникальной замены $Before"
    }
    return $Text.Replace($Before, $After)
}

$Source=$Source.Replace("`r`n","`n")
$stepMethod = if ($Source.Contains('Private Function AdvanceContinuation(')) { 'AdvanceContinuation' } else { 'AdvanceField' }
$site="        If Not $stepMethod(factor) Then"
$before=@'
        Dim initialCount As Long, initialLambda As Double, advanceStarted As Double, advanced As Boolean
        initialCount = mFields.Count: initialLambda = factor: advanceStarted = mBudget.ElapsedSeconds
        advanced = {STEP_METHOD}(factor)
        TestReportFieldStep initialCount, initialLambda, factor, advanceStarted, advanced
        If Not advanced Then
'@
if ($Source.Split([string[]]@($site),[StringSplitOptions]::None).Length -ne 3) {
    throw 'Ожидались основной шаг и шаг подтверждения спада.'
}
$Source=$Source.Replace($site,$before.Replace('{STEP_METHOD}', $stepMethod).Replace("`r`n","`n"))

$site='    Dim guidedForecast() As Double, guidedGuess As Double, reusedForecast As Boolean'
$before=@'
    Dim testStarted As Double, testOrdinary As Double, testGuided As Double, testRetry As Double, testRectangular As Double, testPhase As Double
    testStarted = mBudget.ElapsedSeconds
'@
$Source=Replace-SingleFragment $Source $site ($before+[Environment]::NewLine+$site)

$site='        revision = mSolver.AcceptedRevision: mOrdinaryAttempts = mOrdinaryAttempts + 1'
$Source=Replace-SingleFragment $Source $site ('        testPhase = mBudget.ElapsedSeconds'+[Environment]::NewLine+$site)
$site='            mOrdinaryAccepted = mOrdinaryAccepted + 1: TryCorrection = True'+"`n"+'            Exit Function'
$replacement=@'
            mOrdinaryAccepted = mOrdinaryAccepted + 1: TryCorrection = True
            testOrdinary = mBudget.ElapsedSeconds - testPhase
            GoTo ProfileFieldExit
'@
$Source=Replace-SingleFragment $Source $site $replacement

$site='        mSolver.DiscardStep' + "`n"+'    End If'+"`n"+'    If stage = fcsOrdinaryOnly Then'
$before=@'
        mSolver.DiscardStep
        testOrdinary = mBudget.ElapsedSeconds - testPhase
    End If
    If stage = fcsOrdinaryOnly Then
'@
$Source=Replace-SingleFragment $Source $site $before
$site='        deferredSeed = Array(mSolver.AcceptedRevision, guidedForecast, guidedGuess, reusedForecast)' + "`n"+'        Exit Function'+"`n"+'    End If'+"`n"+'    If mBudget.IsExpired Then Exit Function'
$before=@'
        deferredSeed = Array(mSolver.AcceptedRevision, guidedForecast, guidedGuess, reusedForecast)
        GoTo ProfileFieldExit
    End If
    If mBudget.IsExpired Then GoTo ProfileFieldExit
'@
$Source=Replace-SingleFragment $Source $site $before

$site='    TryCorrection = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guidedGuess, found, guidedForecast, _'
$Source=Replace-SingleFragment $Source $site ('    testPhase = mBudget.ElapsedSeconds'+[Environment]::NewLine+$site)
$site='    If Not TryCorrection And reusedForecast And retryOriginalForecast And Not mBudget.IsExpired Then'
$before=@'
    testGuided = mBudget.ElapsedSeconds - testPhase
    If Not TryCorrection And reusedForecast And retryOriginalForecast And Not mBudget.IsExpired Then
        testPhase = mBudget.ElapsedSeconds
'@
$Source=Replace-SingleFragment $Source $site $before
$site='        If TryCorrection Then mOriginalForecastAccepted = mOriginalForecastAccepted + 1'
$Source=Replace-SingleFragment $Source $site ('        testRetry = mBudget.ElapsedSeconds - testPhase'+[Environment]::NewLine+$site)
$site='    If Not TryCorrection And retryOriginalForecast And Not mBudget.IsExpired Then'
if ($Source.Contains('Optional ByVal deferRectangular As Boolean = False')) {
    $site='    If Not TryCorrection And retryOriginalForecast And Not deferRectangular And Not mBudget.IsExpired Then'
}
$Source=Replace-SingleFragment $Source $site ($site+[Environment]::NewLine+'        testPhase = mBudget.ElapsedSeconds')
$site='        If TryCorrection Then mRectangularAccepted = mRectangularAccepted + 1'
$before=@'
        testRectangular = mBudget.ElapsedSeconds - testPhase
        If TryCorrection Then mRectangularAccepted = mRectangularAccepted + 1
    End If
ProfileFieldExit:
    TestReportCorrection acceptedFactor, h, maximumCalls, stage, reusedForecast, TryCorrection, testStarted, _
        testOrdinary, testGuided, testRetry, testRectangular
'@
$Source=Replace-SingleFragment $Source ($site+"`n"+'    End If') $before

$trace = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'FieldCost.txt'))
if (!$TraceTensilePhase -and !$PreferHalfTensilePhase) { return $Source+[Environment]::NewLine+$trace }

$start = $Source.IndexOf('Private Function TryProjectedOutgoing(')
if ($start -lt 0) { throw 'Недоступна поправка по исходящему направлению.' }
$end = $Source.IndexOf('End Function', $start)
if ($end -lt 0) { throw 'Недоступен конец поправки по исходящему направлению.' }
$outgoing = $Source.Substring($start, $end - $start)
$probes = $outgoing
$nativeTrustProbe = $outgoing.Contains('trustOnlyCalls:=trustProbeCalls')
$loopStart = if ($nativeTrustProbe) { '    For probeIndex = firstProbe To MAX_STEP_CUTS \ 2' } else { '    For cut = 1 To MAX_STEP_CUTS \ 2' }
$loopEnd = if ($nativeTrustProbe) { '    Next probeIndex' } else { '    Next cut' }
$site = $loopStart
$probes = Replace-SingleFragment $probes $site (
    '    Dim testStart As Double, testCalls As Long, testSolved As Boolean' + "`n" +
    '    Dim testFactor As Double, testDistance As Double, testAdvance As Double' + "`n" + $site)
if ($PreferHalfTensilePhase) {
    $site = '    For cut = 1 To MAX_STEP_CUTS \ 2'
    $order = @'
    Const TEST_WIDE_PROBE_CALLS As Long = 24
    Dim testSlot As Long, testFirstSlot As Long, testCallLimit As Long
    testFirstSlot = 1
    If tensilePhase And initialWidthFactor > 1# Then
        If TestTensileTurnWithinHalfStep(last, lastLength, slope, lastLength * initialWidthFactor) Then testFirstSlot = 0
    End If
    For testSlot = testFirstSlot To MAX_STEP_CUTS \ 2
        cut = testSlot: testCallLimit = 0
        If testSlot = 0 Then cut = 1: testCallLimit = {CALL_LIMIT}
        If testFirstSlot = 0 And testSlot >= 1 And testSlot <= 2 Then cut = 3 - testSlot
'@
    $callLimit = if ($KeepTensileTrustTrial) { '-TEST_WIDE_PROBE_CALLS' } else { 'TEST_WIDE_PROBE_CALLS' }
    $order = $order.Replace('{CALL_LIMIT}', $callLimit)
    if ($KeepTensileTrustTrial) {
        $siteTurn = 'TestTensileTurnWithinHalfStep(last, lastLength, slope, lastLength * initialWidthFactor)'
        $order = Replace-SingleFragment $order $siteTurn ($siteTurn + ' Or TestTensileFieldTurn(anchor, lastLength)')
    }
    $probes = Replace-SingleFragment $probes $site $order
}
$site = '        stepWidth = lastLength * initialWidthFactor / (2# ^ (cut - 1)): guess = factor + stepWidth * slope'
$probes = Replace-SingleFragment $probes $site ($site + "`n" +
    '        testStart = mBudget.ElapsedSeconds: testCalls = 0: testSolved = False' + "`n" +
    '        testFactor = 0#: testDistance = 0#: testAdvance = 0#')
$site = '            If mSolver.TryGuidedEquilibrium(mOffset, mDirection, plane, target, guess, trialFactor, predicted, stepWidth, _'
$probes = Replace-SingleFragment $probes $site $site.Replace('If mSolver.', 'testSolved = mSolver.')
$site = if ($nativeTrustProbe) { '                    trustOnlyCalls:=trustProbeCalls) Then' }
    else { '                    acceptedFieldRadius:=stepWidth, acceptedLambda:=factor, rectangularFieldCorrection:=True) Then' }
$guided = $site.Replace(' Then','')
if ($PreferHalfTensilePhase) { $guided = $guided.Replace('True)', 'True, maximumFieldCalls:=testCallLimit)') }
$probes = Replace-SingleFragment $probes $site ($guided + "`n" +
    '            testCalls = mSolver.CorrectionFunctionCalls' + "`n" + '            If testSolved Then')
$site = '                distance = mSolver.SpatialFieldDistance(anchor, field)'
$probes = Replace-SingleFragment $probes $site ($site + "`n" +
    '                testFactor = trialFactor: testDistance = distance')
$site = '                        If mSolver.SpatialIncrementAdvances(previous, anchor, field, advance, reference) Then'
$probes = Replace-SingleFragment $probes $site ($site + "`n" + '                            testAdvance = advance')
$site = '                                TryProjectedOutgoing = True'
$probes = Replace-SingleFragment $probes $site ($site + "`n" +
    '                                TestReportProjectedProbe tensilePhase, cut, stepWidth, guess, trialFactor, distance, advance, testCalls, testSolved, True, testStart')
$site = '            mSolver.DiscardStep' + "`n" + '        End If' + "`n" + $loopEnd
$probes = Replace-SingleFragment $probes $site ($site.Replace($loopEnd, (
    '        TestReportProjectedProbe tensilePhase, cut, stepWidth, guess, testFactor, testDistance, testAdvance, testCalls, testSolved, False, testStart' + "`n" + $loopEnd)))
if ($PreferHalfTensilePhase) {
    $probes = Replace-SingleFragment $probes '    Next cut' '    Next testSlot'
}
$Source = $Source.Remove($start, $end - $start).Insert($start, $probes)
if ($PreferHalfTensilePhase) {
    $trace += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Предпочитает половинную ширину, если секущие предсказывают поворот нагрузки в её пределах.
Private Function TestTensileTurnWithinHalfStep(ByVal prior As Double, ByVal lastLength As Double, _
        ByVal slope As Double, ByVal width As Double) As Boolean
    If slope >= 0# Or mFields.Count < mVariableStart + 3 Then Exit Function
    Dim earlier() As Double, previous() As Double, length As Double, older As Double, fraction As Double
    Dim oldSlope As Double, turningDistance As Double
    mTrace.ReadPoint mFields.Count - 2, fraction, older
    If fraction <> 1# Or older <= prior Then Exit Function
    earlier = mFields(mFields.Count - 2): previous = mFields(mFields.Count - 1)
    length = mSolver.SpatialFieldDistance(earlier, previous)
    If length <= 0# Then Exit Function
    oldSlope = (prior - older) / length
    If slope <= oldSlope Then Exit Function
    ' Наклоны секущих относим к серединам двух последних принятых приращений.
    turningDistance = -slope * (lastLength + length) / (2# * (slope - oldSlope)) - 0.5 * lastLength
    TestTensileTurnWithinHalfStep = (2# * turningDistance <= width)
End Function
'@
}
if ($KeepTensileTrustTrial) {
    $trace += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет, что после поворота поперечная составляющая приращения превысила продольную.
Private Function TestTensileFieldTurn(ByRef anchor() As Double, ByVal length As Double) As Boolean
    If mFields.Count < mVariableStart + 3 Then Exit Function
    Dim earlier() As Double, previous() As Double, advance As Double, reference As Double
    earlier = mFields(mFields.Count - 2): previous = mFields(mFields.Count - 1)
    If mSolver.SpatialIncrementAdvances(earlier, previous, anchor, advance, reference) Then
        TestTensileFieldTurn = (2# * advance * advance < length * length)
    End If
End Function
'@
}
return $Source+[Environment]::NewLine+$trace
