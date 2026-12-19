# ДЛЯ ТЕСТОВ. Сравнивает порядок подключения ограничений по участкам диаграмм ASD.
param([Parameter(Mandatory)][string]$Continuation, [Parameter(Mandatory)][string]$Newton)

function Replace-SingleFragment([string]$Text, [string]$Before, [string]$After) {
    if ($Text.Split([string[]]@($Before), [StringSplitOptions]::None).Length -ne 2) {
        throw "Нет уникальной замены $Before"
    }
    return $Text.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Continuation = $Continuation.Replace("`r`n", "`n")
$Newton = $Newton.Replace("`r`n", "`n")
$site = 'Private mCompressionAdvanceActive As Boolean, mCompressionSignPlanes As Boolean'
$Continuation = Replace-SingleFragment $Continuation $site ($site + "`n" + 'Private mTestBackboneAvailable As Boolean')
$site = 'Private Function AdvanceField(ByRef factor As Double) As Boolean'
$Continuation = Replace-SingleFragment $Continuation $site ($site + "`n" + '    mTestBackboneAvailable = False')
$site = "NextSweep:`n    Next sweep`nEnd Function"
$Continuation = Replace-SingleFragment $Continuation $site @'
NextSweep:
    Next sweep
    ' Ограничения участков диаграмм проверяем после штатных направлений и ширин на той же истории.
    If mTestBackboneAvailable And Not mBudget.IsExpired Then
        Dim testChannel As Long
        testChannel = FreeFile
        Open ThisWorkbook.Path & "\TestBackboneFallback.tsv" For Append As #testChannel
        Print #testChannel, mFields.Count & vbTab & factor & vbTab & mBudget.ElapsedSeconds
        Close #testChannel
        AdvanceField = TryAdvanceCompression(factor, backboneOnly:=True)
    End If
End Function
'@
$site = 'Private Function TryAdvanceCompression(ByRef factor As Double, Optional ByVal recheckTurn As Boolean = False) As Boolean'
$Continuation = Replace-SingleFragment $Continuation $site @'
Private Function TryAdvanceCompression(ByRef factor As Double, Optional ByVal recheckTurn As Boolean = False, _
        Optional ByVal backboneOnly As Boolean = False) As Boolean
'@
$site = "    lastAttempt = 6`n    If recheckTurn Then"
$Continuation = Replace-SingleFragment $Continuation $site @'
    lastAttempt = 6
    If backboneOnly Then first = 4: earlyGuard = False
    If recheckTurn Then
'@
$site = '        ok = mSolver.TryCompressionAdvanceTrial(mOffset, mDirection, previous, factor, prior, width, mAbsolute, mRelative, trial, nextFactor, guard)'
$Continuation = Replace-SingleFragment $Continuation $site @'
        Dim testBackboneAvailable As Boolean
        testBackboneAvailable = False
        ok = mSolver.TryCompressionAdvanceTrial(mOffset, mDirection, previous, factor, prior, width, mAbsolute, mRelative, _
            trial, nextFactor, guard, backboneOnly, testBackboneAvailable)
        If testBackboneAvailable Then mTestBackboneAvailable = True
'@
$site = '        ByRef field() As Double, ByRef factor As Double, ByVal guard As Boolean) As Boolean'
$Newton = Replace-SingleFragment $Newton $site @'
        ByRef field() As Double, ByRef factor As Double, ByVal guard As Boolean, _
        ByVal withBackbone As Boolean, ByRef backboneAvailable As Boolean) As Boolean
'@
$site = '        If guard And ratio < 0.1 Then'
$Newton = Replace-SingleFragment $Newton $site ($site + "`n" + '            backboneAvailable = True')
$site = '                If Not measuredOK Or pass > 1 Then'
$Newton = Replace-SingleFragment $Newton $site '                If withBackbone And (Not measuredOK Or pass > 1) Then'
return @{ Continuation = $Continuation; Newton = $Newton }
