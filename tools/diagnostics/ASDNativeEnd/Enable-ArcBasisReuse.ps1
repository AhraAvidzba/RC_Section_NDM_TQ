# ДЛЯ ТЕСТОВ. Расширяет проверенный повтор базиса на геометрические ограничения изолированной поправки.
param([Parameter(Mandatory)][string]$Source)

$optIn = 'mReuseBasis And planeCount = 0'
$call = 'TryPreviousBasis(matrix, residual, widths, norm, correction, predictedNorm)'
$signature = 'ByRef widths() As Double, ByVal norm As Double, ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean'
$check = '    If Abs(maximum / norm - (1# - values(mVariables))) > CHECK_TOL Then Exit Function'
$start = '    Erase correction: predictedNorm = 0#: mHasPausedTrial = False'
foreach ($anchor in $optIn, $call, $signature, $check, $start) {
    if (!$Source.Contains($anchor)) { throw "Недоступно расширение повтора базиса: $anchor" }
}
$reuseReturned = "If $call Then`n                Solve = True: Exit Function"
if (!$Source.Contains($reuseReturned)) { throw 'Недоступна регистрация повторно принятого базиса.' }
$Source = $Source.Replace($reuseReturned, $reuseReturned.Replace('Solve = True:', 'mTestReusedArcBasis = mArcBasisProbe: Solve = True:'))
$Source = $Source.Replace($optIn, 'mReuseBasis And (planeCount = 0 Or mArcBasisProbe)').Replace(
    $call, 'TryPreviousBasis(matrix, residual, widths, norm, correction, predictedNorm, planes, bounds, planeCount)').Replace(
    $signature, ('ByRef widths() As Double, ByVal norm As Double, ByRef correction() As Double, ByRef predictedNorm As Double, _' +
        "`n" + '        ByRef planes() As Double, ByRef bounds() As Double, ByVal planeCount As Long) As Boolean'))
$Source = $Source.Replace($start, $start + ': mTestReusedArcBasis = False').Replace(
    'Private mArcBasisProbe As Boolean', 'Private mArcBasisProbe As Boolean, mTestReusedArcBasis As Boolean')
$planeCheck = @'
    For row = 1 To planeCount
        value = -bounds(row)
        For j = 1 To UBound(trial): value = value + planes(j, row) * trial(j): Next j
        If value / mPlaneScale(row) > CHECK_TOL Then Exit Function
    Next row
'@
$Source = $Source.Replace($check, $check + "`n" + $planeCheck.Replace("`r`n", "`n"))
$Source + "`n" + @'
Friend Property Get TestReusedArcBasis() As Boolean
    TestReusedArcBasis = mTestReusedArcBasis
End Property
'@
