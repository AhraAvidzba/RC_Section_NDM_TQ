# ДЛЯ ТЕСТОВ. Сверяет повторную линеаризацию минимакса при сужении радиуса без движения поля.
param([Parameter(Mandatory)][string]$Hybrid, [Parameter(Mandatory)][string]$Newton, [switch]$Verify)

function Replace-SingleFragment([string]$Text, [string]$Before, [string]$After) {
    if ($Text.Split([string[]]@($Before), [StringSplitOptions]::None).Length -ne 2) {
        throw "Нет уникальной замены $Before"
    }
    return $Text.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Hybrid = $Hybrid.Replace("`r`n", "`n")
$Newton = $Newton.Replace("`r`n", "`n")
$marker = 'Friend Function TrySolveMinimaxReserve('
$start = $Hybrid.IndexOf($marker, [StringComparison]::Ordinal)
if ($start -lt 0) { throw 'Не найден минимаксный резерв.' }
$prefix = $Hybrid.Substring(0, $start)
$method = $Hybrid.Substring($start)
$site = '        Optional ByVal requireNonnegativeLast As Boolean = False) As Boolean'
$method = Replace-SingleFragment $method $site @'
        Optional ByVal requireNonnegativeLast As Boolean = False, _
        Optional ByVal budget As CCoupledWallBudget = Nothing) As Boolean
'@
$site = '    Dim improved As Boolean, valid As Boolean, unavailable As Boolean'
$method = Replace-SingleFragment $method $site @'
    Dim improved As Boolean, valid As Boolean, unavailable As Boolean
    Dim rebuild As Boolean, reused As Long, compared As Long, channel As Long
    Dim oldResidual() As Double, oldMatrix() As Double, started As Double, reading As Double
    rebuild = True: started = Timer
'@
$site = @'
        mFunctionCalls = mFunctionCalls + 1: mJacobianCalls = mJacobianCalls + 1
        If Not equations.TryEvaluate(x, True, residual, matrix) Then mStopCode = -1: Exit Do
        If Not ValidDimensions(residual, matrix, count, residualCount) Then mStopCode = -1: Exit Do
        RecordTrustAcceptance acceptance, x, residual
        If mTrustAccepted Then mStopCode = 1: Exit Do
'@
$replacement = @'
        ' Сохраняем число проб для того же бюджета корректора при прежней точке.
        mFunctionCalls = mFunctionCalls + 1
        If Not budget Is Nothing Then budget.RequireAvailable
        If rebuild Or {VERIFY} Then
            If Not rebuild Then oldResidual = residual: oldMatrix = matrix
            mJacobianCalls = mJacobianCalls + 1
            If Not equations.TryEvaluate(x, True, residual, matrix) Then mStopCode = -1: Exit Do
            If Not ValidDimensions(residual, matrix, count, residualCount) Then mStopCode = -1: Exit Do
            RecordTrustAcceptance acceptance, x, residual
            If Not rebuild Then
                ' Истинная повторная сборка должна дать все те же числа и решение о приёмке.
                If mTrustAccepted Then Err.Raise 5, "TestMinimaxReserve", "Изменилась приёмка неизменной точки."
                For i = 1 To residualCount
                    If residual(i) <> oldResidual(i) Then Err.Raise 5, "TestMinimaxReserve", "Изменилась невязка."
                    For j = 1 To count
                        If matrix(j, i) <> oldMatrix(j, i) Then Err.Raise 5, "TestMinimaxReserve", "Изменилась касательная."
                    Next j
                Next i
                compared = compared + 1
            End If
            If mTrustAccepted Then mStopCode = 1: Exit Do
        Else
            reused = reused + 1
        End If
'@
$method = Replace-SingleFragment $method $site.Replace("`r`n", "`n") ($replacement.Replace('{VERIFY}', $(if ($Verify) {'True'} else {'False'})))
$site = '        If Not improved Then radius = radius * 0.25'
$method = Replace-SingleFragment $method $site ($site + "`n" + '        rebuild = improved')
$site = "Finished:`n    If mHasBest Then solution = mBest"
$method = Replace-SingleFragment $method $site @'
Finished:
    reading = Timer - started: If reading < 0# Then reading = reading + 86400#
    channel = FreeFile
    Open ThisWorkbook.Path & "\TestReserveLinearization.tsv" For Append As #channel
    Print #channel, mSteps & vbTab & mFunctionCalls & vbTab & mJacobianCalls & vbTab & mStopCode & vbTab & _
        reused & vbTab & compared & vbTab & reading
    Close #channel
    If mHasBest Then solution = mBest
'@
$Newton = Replace-SingleFragment $Newton 'acceptance, rows, requireNonnegativeLast:=True)' 'acceptance, rows, requireNonnegativeLast:=True, budget:=mWallBudget)'
$Newton = Replace-SingleFragment $Newton 'remainingSteps - hybrid.Steps, minimaxResult, acceptance, rows)' 'remainingSteps - hybrid.Steps, minimaxResult, acceptance, rows, budget:=mWallBudget)'
return @{ Hybrid = $prefix + $method; Newton = $Newton }
