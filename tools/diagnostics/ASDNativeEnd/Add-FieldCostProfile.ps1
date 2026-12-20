# ДЛЯ ТЕСТОВ. Добавляет замеры времени к копии класса продолжения.
param([Parameter(Mandatory)][string]$Source)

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
return $Source+[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'FieldCost.txt'))
