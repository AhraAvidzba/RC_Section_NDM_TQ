# ДЛЯ ТЕСТОВ. Допускает одну хордовую поправку после точного прогноза изменения невязки.
param([Parameter(Mandatory)][string]$Hybrid, [Parameter(Mandatory)][string]$Newton)

function Replace-Fragment([string]$Code, [string]$Marker, [string]$Replacement) {
    $Marker = $Marker.Replace("`r`n", "`n")
    $index = $Code.IndexOf($Marker, [StringComparison]::Ordinal)
    if ($index -lt 0 -or $Code.IndexOf($Marker, $index + $Marker.Length, [StringComparison]::Ordinal) -ge 0) {
        throw "Неоднозначная точка хордовой поправки: $Marker"
    }
    return $Code.Replace($Marker, $Replacement.Replace("`r`n", "`n"))
}

$Hybrid = $Hybrid.Replace("`r`n", "`n")
$Newton = $Newton.Replace("`r`n", "`n")
$start = $Hybrid.IndexOf('Friend Function TrySolveLeastSquaresTrust(', [StringComparison]::Ordinal)
if ($start -lt 0) { throw 'Доверительный решатель не найден.' }
$end = $Hybrid.IndexOf("`nEnd Function", $start, [StringComparison]::Ordinal)
if ($end -lt 0) { throw 'Конец доверительного решателя не найден.' }
$method = $Hybrid.Substring($start, $end - $start)
$method = Replace-Fragment $method '    Dim originalResidual() As Double, trialUnavailable As Boolean' @'
    Dim originalResidual() As Double, trialUnavailable As Boolean
    Dim testReuseNext As Boolean, testUsingChord As Boolean, testRefresh As Boolean
    Dim testModelError() As Double: ReDim testModelError(1 To rowCount)
    mTestChordProbes = 0: mTestChordAccepted = 0: mTestChordRejected = 0
'@
$fresh = @'
        mJacobianCalls = mJacobianCalls + 1
        If relativeDifferenceStep > 0# Then
            If Not BuildDifferenceJacobian(equations, x, residual, relativeDifferenceStep, maxEvaluations, matrix, count, False, Nothing, rowCount) Then Exit Do
        Else
            originalResidual = residual
            mFunctionCalls = mFunctionCalls + 1
            If Not equations.TryEvaluate(x, True, residual, matrix) Then mStopCode = -1: Exit Do
            If Not ValidDimensions(residual, matrix, count, rowCount) Then mStopCode = -1: Exit Do
            For i = 1 To rowCount
                If residual(i) <> originalResidual(i) Then mStopCode = -1: Exit Do
            Next i
            If mStopCode <> 0 Then Exit Do
        End If
        mStopCode = TrustStopCode(acceptance, residualTolerance, restartOnRejectedAcceptance): If mStopCode <> 0 Then Exit Do
        If Not ValidDimensions(residual, matrix, count, rowCount) Then mStopCode = -1: Exit Do
        ScaleJacobianColumns matrix, diagonal, work, count, scalingReady, algebra, rowCount
'@
$retain = @'
        testUsingChord = testReuseNext: testReuseNext = False: testRefresh = False
        If testUsingChord Then
            ' Матрица и масштаб оставлены от предыдущего нелинейного шага. Правая часть QR уже новая.
            mTestChordProbes = mTestChordProbes + 1
        Else
{FRESH}
        End If
'@
$method = Replace-Fragment $method $fresh ($retain.Replace('{FRESH}', (($fresh -split '\r?\n' | ForEach-Object { '    ' + $_ }) -join "`n")))
$method = Replace-Fragment $method '            nextRadius = radius' @'
            If testUsingChord Then
                mStopCode = TrustStopCode(acceptance, residualTolerance, restartOnRejectedAcceptance)
                If mStopCode <> 0 Then
                    If mTrustAccepted Then mTestChordAccepted = mTestChordAccepted + 1
                    Exit Do
                End If
                If Not valid Or actualReduction <= 0# Or ratio < 0.25 Then testRefresh = True: Exit Do
                mTestChordAccepted = mTestChordAccepted + 1
            End If
            nextRadius = radius
'@
$method = Replace-Fragment $method @'
             If accepted Then
                x = trial: residual = nextResidual: mAccepted = mAccepted + 1
            End If
'@ @'
            If accepted Then
                If Not testUsingChord And relativeDifferenceStep = 0# And ratio >= 0.75 And total > 0# Then
                    ' Повторяем касательную только при малой ошибке всего вектора, включая шесть усилий.
                    For i = 1 To rowCount
                        testModelError(i) = (nextResidual(i) - residual(i)) - model(i)
                    Next i
                    testReuseNext = (algebra.VectorNorm(testModelError, 1, rowCount) <= 0.1 * total)
                End If
                x = trial: residual = nextResidual: mAccepted = mAccepted + 1
            End If
'@
$method = Replace-Fragment $method @'
        If mStopCode <> 0 Then Exit Do
    Loop
Finished:
'@ @'
        If testUsingChord And (testRefresh Or mStopCode = 3) Then
            ' Плохой прогноз расходует одну фактическую пробу. Поле и радиус не изменяются.
            mTestChordRejected = mTestChordRejected + 1: mStopCode = 0
        End If
        If mStopCode <> 0 Then Exit Do
    Loop
Finished:
'@
$Hybrid = $Hybrid.Substring(0, $start) + $method + $Hybrid.Substring($end)
$Hybrid = Replace-Fragment $Hybrid 'Private mTrustAccepted As Boolean' @'
Private mTrustAccepted As Boolean
Private mTestChordProbes As Long, mTestChordAccepted As Long, mTestChordRejected As Long
'@
$Hybrid += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Накапливает счётчики диагностического повтора касательной одного вызова.
Friend Sub TestAddChordCounts(ByRef probes As Long, ByRef accepted As Long, ByRef rejected As Long)
    probes = probes + mTestChordProbes: accepted = accepted + mTestChordAccepted: rejected = rejected + mTestChordRejected
End Sub
'@
$Newton = Replace-Fragment $Newton 'Private mTestAssemblyFrequency As Currency' @'
Private mTestAssemblyFrequency As Currency
Private mTestTrustChordProbes As Long, mTestTrustChordAccepted As Long, mTestTrustChordRejected As Long
'@
$site = @'
        solved = hybrid.TrySolveLeastSquaresTrust(squareSystem, normalized, trustCalls, trustSteps, 0.5, _
            squareResult, relativeDifferenceStep:=0#, acceptance:=acceptance, residualCount:=rows)
'@
$Newton = Replace-Fragment $Newton $site ($site.Replace("`r`n", "`n") + "`n" + @'
        hybrid.TestAddChordCounts mTestTrustChordProbes, mTestTrustChordAccepted, mTestTrustChordRejected
'@)
$Newton = Replace-Fragment $Newton '    If mTestAssemblyFrequency = 0 Then Exit Property' @'
    TestPerformanceDetails = TestPerformanceDetails & "; trust_chord_probes=" & CStr(mTestTrustChordProbes) & _
        "; trust_chord_accepted=" & CStr(mTestTrustChordAccepted) & "; trust_chord_rejected=" & CStr(mTestTrustChordRejected)
    If mTestAssemblyFrequency = 0 Then Exit Property
'@
return @{ Hybrid = $Hybrid; Newton = $Newton }
