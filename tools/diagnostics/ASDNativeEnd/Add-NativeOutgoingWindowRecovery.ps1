# ДЛЯ ТЕСТОВ. Сравнивает исходящую касательную с обычным сокращением оконного шага.
param([Parameter(Mandatory)][string]$Source, [switch]$PrimeRecordedAnchor, [switch]$ReleaseAfterRecovery)

function Edit-Once([string]$Code, [string]$Before, [string]$After) {
    if ([regex]::Matches($Code, [regex]::Escape($Before)).Count -ne 1) {
        throw "Недоступна точка резерва исходящей касательной: $Before"
    }
    return $Code.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Source = $Source.Replace("`r`n", "`n")
$site = 'Private mWindowResultantRejections As Long'
$Source = Edit-Once $Source $site ($site + "`n" + 'Private mTestOutgoingNextAnchor As Long')
$site = '        width = 0.5 * width' + "`n" + '    Next cut' + "`n" + 'End Function' + "`n`n" +
    "' Оценивает секущую по физической длине принятых приращений, сохраняя знак спада."
$reserve = @'
        If cut = 0 Then
            If TestTryOutgoingWindow(factor, width) Then AdvanceWindow = True: Exit Function
        End If
'@
$Source = Edit-Once $Source $site ($reserve + "`n" + $site)
if ($PrimeRecordedAnchor) {
    $site = 'Private mTestOutgoingNextAnchor As Long'
    $Source = Edit-Once $Source $site ($site + "`n" + 'Private mTestOutgoingStarted As Boolean')
    $site = 'Private Function AdvanceContinuation(ByRef factor As Double) As Boolean'
    $entry = @'
Private Function AdvanceContinuation(ByRef factor As Double) As Boolean
    If Not mTestOutgoingStarted Then
        mTestOutgoingStarted = True
        If TestTryOutgoingWindow(factor, WINDOW_WIDTH) Then AdvanceContinuation = True: Exit Function
    End If
'@
    $Source = Edit-Once $Source $site $entry
}

$helper = @'

' ДЛЯ ТЕСТОВ. Пробует фиксированную фазу по касательной с другой стороны материального перехода.
Private Function TestTryOutgoingWindow(ByRef factor As Double, ByVal requested As Double) As Boolean
    If mBudget.IsExpired Or Not mUsePhaseWindow Or mDesignIndex <= 0 Then Exit Function
    Dim index As Long: index = mFields.Count
    If index < mTestOutgoingNextAnchor Or index <= mDesignIndex Then Exit Function
    Dim previous() As Double, anchor() As Double, phase() As Double, field() As Double
    Dim spacing As Double, width As Double, origin As Double, aim As Double, guess As Double, reached As Double
    Dim moved As Double, forward As Double, referenceWidth As Double, change As Double, degree As Long, passes As Long
    Dim revision As Long, predicted As Boolean, ready As Boolean, oriented As Boolean, first As Double
    previous = mFields(index - 1): anchor = mFields(index)
    spacing = mSolver.SpatialFieldDistance(previous, anchor)
    width = GeomMin(requested, spacing)
    If width <= 0# Then Exit Function
    mTestOutgoingNextAnchor = index + 3
    revision = mSolver.AcceptedRevision: first = factor
    mSolver.DiscardStep
    predicted = mSolver.PredictJointArcPlane(mOffset, mDirection, previous, anchor, factor, width, 8# * spacing / width, _
        field, guess, phase, aim, passes, change, singlePass:=True)
    Dim corrector As New CCoupledWindowCorrector, control As New CCoupledFieldPhaseControl
    If predicted And Not mBudget.IsExpired Then
        For degree = 1 To UBound(phase): origin = origin + phase(degree) * anchor(degree): Next degree
        aim = origin + width
        control.Initialize phase, aim
        corrector.Configure 1#, True, True, False, orthogonalTrust:=True
        ready = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, aim, guess, reached, field, width, _
            mAbsolute, mRelative, 24, constraint:=control, refinedControl:=True, acceptedFieldRadius:=2# * width, _
            acceptedLambda:=factor, maximumFieldCalls:=120, rectangularFieldCorrection:=True, windowCorrector:=corrector)
        If ready Then oriented = mSolver.SpatialIncrementAdvances(previous, anchor, field, forward, referenceWidth)
        If ready And oriented Then
            ready = AcceptWindowTrial(previous, anchor, phase, origin, aim, width, spacing, factor, field, _
                reached, wcCombined, revision, moved, forward)
        Else
            ready = False
        End If
    End If
    If ready Then
        factor = reached
{WINDOW_AFTER_RECOVERY}
        mWindowUseLastStep = True: mWindowTurned = False: mStableWindowSteps = 0
        mWindowArcCalls = corrector.Evaluations: mWindowArcNorm = corrector.InitialNorm
        mWindowAccepted = mWindowAccepted + 1
        If mWindowFirstIndex = 0 Then mWindowFirstIndex = index
        mLastFailure = vbNullString: mLastTrialAboveMaximum = False
    Else
        If mSolver.AcceptedRevision <> revision Then InvalidInput "Отказ исходящей пробы изменил историю материала."
        mSolver.DiscardStep
    End If
    Dim output As Integer: output = FreeFile
    Open ThisWorkbook.Path & "\TestOutgoingWindow.tsv" For Append As #output
    Print #output, CStr(index) & vbTab & Trim$(Str$(first)) & vbTab & Trim$(Str$(width)) & vbTab & _
        CStr(Abs(CLng(predicted))) & vbTab & CStr(Abs(CLng(ready))) & vbTab & CStr(corrector.Evaluations) & vbTab & _
        Trim$(Str$(reached)) & vbTab & Trim$(Str$(moved)) & vbTab & Trim$(Str$(forward))
    Close #output
    TestTryOutgoingWindow = ready
End Function
'@
if ($ReleaseAfterRecovery) {
    $handoff = '        mWindowWidth = 0#: mWindowRearmIndex = index + 3'
} else {
    $handoff = '        mWindowWidth = 1.3 * forward'
}
$Source + "`n" + $helper.Replace('{WINDOW_AFTER_RECOVERY}', $handoff)
