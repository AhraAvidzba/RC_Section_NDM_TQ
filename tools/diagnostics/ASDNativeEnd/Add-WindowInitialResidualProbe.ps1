# -------------------- ДЛЯ ТЕСТОВ --------------------
# Сравнивает раннее сужение по невязке прогноза без повторной прямой поправки.
param(
    [Parameter(Mandatory)][string]$Continuation,
    [Parameter(Mandatory)][string]$Corrector
)

function Edit-Unique([string]$Text, [string]$Site, [string]$Replacement) {
    if ($Text.Split([string[]]@($Site), [StringSplitOptions]::None).Length -ne 2) {
        throw "Недоступна точка проверки исходной невязки: $Site"
    }
    return $Text.Replace($Site, $Replacement.Replace("`r`n", "`n"))
}

$Corrector = $Corrector.Replace("`r`n", "`n")
$site = 'Private mEvaluations As Long, mResultantRejections As Long, mInitialNorm As Double'
$Corrector = Edit-Unique $Corrector $site ($site + "`n" + 'Private mTestInitialNormCeiling As Double')
$site = '    mEvaluations = 1: mDefect = residual: mInitialNorm = MaximumResidual(residual)'
$Corrector = Edit-Unique $Corrector $site ($site + "`n" +
    '    If mTestInitialNormCeiling > 0# And mInitialNorm > mTestInitialNormCeiling Then Exit Function')
$Corrector += "`n" + @'

' Порог относится только к очередности проб. При нуле выполняется обычная поправка.
Friend Property Let TestInitialNormCeiling(ByVal ceiling As Double)
    mTestInitialNormCeiling = ceiling
End Property
'@

$Continuation = $Continuation.Replace("`r`n", "`n")
$site = '    For cut = 0 To WINDOW_CUTS'
$order = @'
    Dim testNominalWidth As Double, testNormCeiling As Double, testFirstCut As Long, testDeferred As Boolean
    testNominalWidth = width
    If mWindowUseLastStep And Not splitArc And maximumCalls > WINDOW_DIRECT_CALLS And _
            mWindowArcCalls > WINDOW_DIRECT_CALLS And mWindowArcNorm > 0# Then testFirstCut = -2
    For cut = testFirstCut To WINDOW_CUTS
        If cut = -1 Then
            If Not testDeferred Then GoTo NextInitialResidualWidth
            width = 0.25 * testNominalWidth
        ElseIf cut = 0 And testFirstCut = -2 Then
            width = testNominalWidth
            If Not testDeferred Then GoTo NextInitialResidualWidth
        End If
'@
$Continuation = Edit-Unique $Continuation $site $order
$site = "`n" + '            calls = maximumCalls' + "`n"
$guard = @'
            If cut = -1 And choice > 1 Then Exit For
            calls = maximumCalls: testNormCeiling = 0#
            If cut = -2 And choice = 1 Then testNormCeiling = 4# * mWindowArcNorm
'@
$Continuation = Edit-Unique $Continuation $site ("`n" + $guard + "`n")
$site = '                (maximumWidth > WINDOW_WIDTH), arcCalls, arcNorm)'
$Continuation = Edit-Unique $Continuation $site '                (maximumWidth > WINDOW_WIDTH), arcCalls, arcNorm, testNormCeiling)'
$site = '            mSolver.DiscardStep' + "`n" + 'NextChoice:'
$exitWide = @'
            mSolver.DiscardStep
            If testNormCeiling > 0# And arcNorm > testNormCeiling Then
                testDeferred = True
                Exit For
            End If
NextChoice:
'@
$Continuation = Edit-Unique $Continuation $site $exitWide
$site = "NextChoice:`n" + '        Next choice'
$Continuation = Edit-Unique $Continuation $site ($site + "`n" + 'NextInitialResidualWidth:')
$site = '        ByVal calls As Long, ByVal postPeak As Boolean, ByRef arcCalls As Long, ByRef arcNorm As Double) As Boolean'
$header = @'
        ByVal calls As Long, ByVal postPeak As Boolean, ByRef arcCalls As Long, ByRef arcNorm As Double, _
        Optional ByVal testNormCeiling As Double = 0#) As Boolean
'@
$Continuation = Edit-Unique $Continuation $site $header
$site = '    corrector.Configure WINDOW_SPAN, (mode <> wcStages), (mode <> wcDirect), postPeak'
$Continuation = Edit-Unique $Continuation $site ($site + "`n" + '    corrector.TestInitialNormCeiling = testNormCeiling')

@{ Continuation = $Continuation; Corrector = $Corrector }
