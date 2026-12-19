# ДЛЯ ТЕСТОВ. Записывает ход квадратного корректора и сравнивает критерии локальной остановки.
param([Parameter(Mandatory)][string]$Hybrid, [Parameter(Mandatory)][string]$Newton, [switch]$ReuseExact,
      [switch]$UseContractionGate, [switch]$UseSlidingGate)
$site='        Optional ByVal maximumRestartSteps As Long = 0) As Boolean'
$Hybrid=Replace-SingleFragment $Hybrid $site ('        Optional ByVal maximumRestartSteps As Long = 0, Optional ByVal fieldTrace As Collection = Nothing, _'+[Environment]::NewLine+
    '        Optional ByVal checkContraction As Boolean = False) As Boolean')
$site='differenceObserver, reuseExactJacobian, acceptance)'
$Hybrid=Replace-SingleFragment $Hybrid $site 'differenceObserver, reuseExactJacobian, acceptance, fieldTrace, attempt, checkContraction)'
$site='        ByVal acceptance As ICoupledEquationAcceptance) As Boolean'
# Последний аргумент SolveFrom, вместе с предыдущей строкой, отличает его от прочих корректоров.
$Hybrid=$Hybrid.Replace("`r`n","`n")
$previous='        ByVal captureDifferenceBracket As Boolean, ByVal differenceObserver As ICoupledDifferenceObserver, ByVal reuseExactJacobian As Boolean, _'
$Hybrid=Replace-SingleFragment $Hybrid ($previous+"`n"+$site) ($previous+"`n"+'        ByVal acceptance As ICoupledEquationAcceptance, ByVal fieldTrace As Collection, ByVal restart As Long, _'+[Environment]::NewLine+
    '        ByVal checkContraction As Boolean) As Boolean')
$site='                residual = exactResidual: matrix = exactMatrix'
$Hybrid=Replace-SingleFragment $Hybrid $site ('                If Not fieldTrace Is Nothing Then fieldTrace.Add Array(0, restart, mSteps, mFunctionCalls, mJacobianCalls, norm, radius, 0#, 0#, 0#, 0#)'+[Environment]::NewLine+$site)
$site='            slowSteps = slowSteps + 1'
$before=@'
            If Not fieldTrace Is Nothing Then fieldTrace.Add Array(1, restart, mSteps, mFunctionCalls, mJacobianCalls, norm, radius, _
                actualReduction, predictedReduction, ratio, CLng(accepted))
'@
$Hybrid=Replace-SingleFragment $Hybrid $site ($before+[Environment]::NewLine+$site)
$site='                    mStopCode = 1: mAccepted = mAccepted + 1: Exit Do'
# Первое подтверждение находится после RecordTrustAcceptance в цикле HYBRJ.
$location='                If TrustConverged(acceptance, residualTolerance) Then'+"`n"+$site
$replacement=@'
                If TrustConverged(acceptance, residualTolerance) Then
                    If Not fieldTrace Is Nothing Then fieldTrace.Add Array(2, restart, mSteps, mFunctionCalls, mJacobianCalls, norm, radius, 0#, 0#, 0#, -1)
                    mStopCode = 1: mAccepted = mAccepted + 1: Exit Do
'@
$Hybrid=Replace-SingleFragment $Hybrid $location $replacement
if ($UseContractionGate) {
    $site='    Dim hasExactMatrix As Boolean, sameCoordinates As Boolean, degree As Long'
    $state=@'
    Dim windowNorm As Double, windowJacobian As Long, contraction As Double
    windowNorm = norm
'@
    if ($UseSlidingGate) {
        $state=@'
    Const WINDOW_LENGTH As Long = 5
    Const EARLIEST_STOP As Long = 10
    Dim windowNorm(0 To WINDOW_LENGTH - 1) As Double, windowJacobian(0 To WINDOW_LENGTH - 1) As Long
    Dim windowStep(0 To WINDOW_LENGTH - 1) As Long, slot As Long, contraction As Double
    windowNorm(0) = norm
'@
    }
    $Hybrid=Replace-SingleFragment $Hybrid $site ($state+[Environment]::NewLine+$site)
    $site='            If badRadius = 2 Then Exit Do'
    $gate=@'
            If checkContraction And mSteps Mod 10 = 0 Then
                ' Обновили полную матрицу, но совокупное уменьшение квадрата нормы меньше 10 процентов.
                ' Возвращаем локальный отказ регулятору ветви. Физических признаков предела здесь нет.
                contraction = 0#
                If norm > 0# And windowNorm > 0# Then contraction = (norm / windowNorm) ^ 2
                If contraction > 0.9 And mJacobianCalls > windowJacobian Then
                    If Not fieldTrace Is Nothing Then fieldTrace.Add Array(3, restart, mSteps, mFunctionCalls, mJacobianCalls, norm, radius, 1# - contraction, 0#, 0#, 0#)
                    mStopCode = 2: Exit Do
                End If
                windowNorm = norm: windowJacobian = mJacobianCalls
            End If
'@
    if ($UseSlidingGate) {
        $gate=@'
            If checkContraction Then
                ' Окно сдвигается на одну пробу. Условие свежей касательной и прежний темп убывания сохранены.
                slot = mSteps Mod WINDOW_LENGTH
                If mSteps >= EARLIEST_STOP And windowStep(slot) = mSteps - WINDOW_LENGTH Then
                    If norm > 0# And windowNorm(slot) > 0# And mJacobianCalls > windowJacobian(slot) Then
                        contraction = (norm / windowNorm(slot)) ^ 2
                        If contraction > Sqr(0.9) Then
                            If Not fieldTrace Is Nothing Then fieldTrace.Add Array(4, restart, mSteps, mFunctionCalls, mJacobianCalls, norm, radius, 1# - contraction, 0#, 0#, 0#)
                            mStopCode = 2: Exit Do
                        End If
                    End If
                End If
                windowNorm(slot) = norm: windowJacobian(slot) = mJacobianCalls: windowStep(slot) = mSteps
            End If
'@
    }
    $Hybrid=Replace-SingleFragment $Hybrid $site ($gate+[Environment]::NewLine+$site)
}

$Newton=$Newton.Replace("`r`n","`n")
$site='        If TypeOf mFieldConstraint Is CCoupledFieldPhaseControl Then restartSteps = 2'
$Newton=Replace-SingleFragment $Newton $site ('        Dim fieldTrace As New Collection, guidedStart As Double'+[Environment]::NewLine+
    '        guidedStart = Timer'+[Environment]::NewLine+$site)
$site='            0.0000001, 1#, squareResult, maxRestarts:=1, maximumRestartSteps:=restartSteps, acceptance:=acceptance)'
$use=if ($ReuseExact) {'True'} else {'False'}
$after=@'
        TestLogGuidedHybrid acceptedLambda, strainStep, mFieldConstraint, hybrid, fieldTrace, solved, PerformanceElapsedSeconds(guidedStart)
'@
$gateArgument=if ($UseContractionGate) {', checkContraction:=(restartSteps > 0)'} else {''}
$Newton=Replace-SingleFragment $Newton $site ($site.Replace('acceptance:=acceptance)','acceptance:=acceptance, _')+[Environment]::NewLine+
    '            reuseExactJacobian:='+$use+', fieldTrace:=fieldTrace'+$gateArgument+')'+[Environment]::NewLine+$after)
$Newton+=[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'GuidedHybridCost.txt'))
return @{Hybrid=$Hybrid;Newton=$Newton}
