# ДЛЯ ТЕСТОВ. Сокращает доверительный этап без преждевременного перехода к минимаксу.
param([Parameter(Mandatory)][string]$Source)

$Source = $Source.Replace("`r`n", "`n")
$site = @'
        solved = hybrid.TrySolveLeastSquaresTrust(squareSystem, normalized, GeomMax(1, remainingCalls \ 2), GeomMax(1, remainingSteps \ 2), 0.5, _
            squareResult, relativeDifferenceStep:=0#, acceptance:=acceptance, residualCount:=rows)
        Dim minimax As CCoupledHybridSolver, minimaxInitial() As Double, minimaxResult() As Double, minimaxDetails As String
        If Not solved And hybrid.HasBestPoint And remainingCalls > hybrid.FunctionCalls And remainingSteps > hybrid.Steps Then
'@
$replacement = @'
        Dim testTrustCalls As Long, testTrustSteps As Long
        testTrustCalls = GeomMax(1, remainingCalls \ 2): testTrustSteps = GeomMax(1, remainingSteps \ 2)
        If maximumCalls < 0 Then
            ' Отрицательное значение в стенде оставляет только начальный доверительный этап.
            testTrustCalls = GeomMin(testTrustCalls, -maximumCalls)
            testTrustSteps = GeomMin(testTrustSteps, -maximumCalls)
        End If
        solved = hybrid.TrySolveLeastSquaresTrust(squareSystem, normalized, testTrustCalls, testTrustSteps, 0.5, _
            squareResult, relativeDifferenceStep:=0#, acceptance:=acceptance, residualCount:=rows)
        If maximumCalls < 0 And Not solved Then
            mHybridSteps = mHybridSteps + hybrid.Steps: mHybridMatrices = mHybridMatrices + hybrid.JacobianCalls
            mHybridEvaluations = mHybridEvaluations + hybrid.FunctionCalls
            GoTo RestoreContext
        End If
        Dim minimax As CCoupledHybridSolver, minimaxInitial() As Double, minimaxResult() As Double, minimaxDetails As String
        If Not solved And hybrid.HasBestPoint And remainingCalls > hybrid.FunctionCalls And remainingSteps > hybrid.Steps Then
'@
$site = $site.Replace("`r`n", "`n")
if ($Source.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
    throw 'Недоступна граница доверительного этапа прямоугольной поправки.'
}
$Source.Replace($site, $replacement.Replace("`r`n", "`n"))
