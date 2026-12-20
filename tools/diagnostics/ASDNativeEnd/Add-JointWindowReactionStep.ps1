# ДЛЯ ТЕСТОВ. Сравнивает оконную поправку при совместном выборе поля, нагрузки и реакций.
param(
    [Parameter(Mandatory)][string]$Corrector,
    [Parameter(Mandatory)][string]$Window,
    [Parameter(Mandatory)][string]$Equations
)

$Corrector = $Corrector.Replace("`r`n", "`n")
$site = '    If mDirectTrial Then'
if ([regex]::Matches($Corrector, [regex]::Escape($site)).Count -ne 1) {
    throw 'Недоступна точка совместной оконной пробы.'
}
$trial = @'
    If mDirectTrial And mSpan > 1# And mInitialNorm > 1# And maximumCalls > mEvaluations + 3 Then
        cap = CLng(GeomMin(DIRECT_CALLS, maximumCalls - mEvaluations))
        solved = TestTryJointWindow(mMapped, cap, used)
        mEvaluations = mEvaluations + used
        If solved Then solution = mMapped: TrySolve = True: Exit Function
        used = 0
    End If
'@
$Corrector = $Corrector.Replace($site, $trial.Replace("`r`n", "`n") + "`n" + $site)
$Corrector += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Реакции и множитель остаются свободными в линейной поправке. Границы окна относятся к полю.
Private Function TestTryJointWindow(ByRef seed() As Double, ByVal limit As Long, ByRef used As Long) As Boolean
    Dim value() As Double, trial() As Double, residual() As Double, derivative() As Double, correction() As Double
    Dim reaction() As Double, trialReaction() As Double, columns() As Double, widths() As Double
    Dim matrix() As Double, planes() As Double, bounds() As Double, windowPlanes() As Double, unused() As Double
    Dim coordinates As Long, fields As Long, rows As Long, gauges As Long, total As Long
    Dim pass As Long, cut As Long, j As Long, i As Long, count As Long
    Dim startNorm As Double, candidateNorm As Double, predicted As Double, fraction As Double
    Dim accepted As Boolean, optimizer As New CCoupledMinimaxStep
    value = seed: coordinates = UBound(value): fields = coordinates - 1
    mWindow.TestCopyWindowReactionColumns columns
    gauges = UBound(columns, 1): total = coordinates + gauges
    ReDim reaction(1 To gauges), trialReaction(1 To gauges)
    ReDim widths(1 To total)
    For j = 1 To fields: widths(j) = 0.6: Next j
    For j = coordinates To total: widths(j) = -1#: Next j
    For pass = 1 To 4
        If used + 1 >= limit Then Exit Function
        used = used + 1
        If Not mWindow.TryEvaluate(value, True, residual, derivative) Then Exit Function
        If mWindow.TestHasWindowExpired Then Exit Function
        rows = UBound(residual)
        ReDim matrix(1 To total, 1 To rows)
        For i = 1 To rows
            For j = 1 To coordinates: matrix(j, i) = derivative(j, i): Next j
            If i <= UBound(columns, 2) Then
                For j = 1 To gauges: matrix(coordinates + j, i) = columns(j, i): Next j
            End If
        Next i
        startNorm = TestWindowResidualWithReactions(residual, columns, reaction)
        If mWindow.IsConverged(value) Then mMapped = value: TestTryJointWindow = True: Exit Function
        ReDim unused(1 To fields)
        For j = 1 To fields: unused(j) = widths(j): Next j
        If Not mWindow.TryLinearize(value, unused, windowPlanes, bounds, count) Then Exit Function
        ReDim planes(1 To total, 1 To 3)
        For i = 1 To count
            For j = 1 To fields: planes(j, i) = windowPlanes(j, i): Next j
        Next i
        If Not optimizer.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, count, correction, predicted) Then Exit Function
        If mWindow.TestHasWindowExpired Then Exit Function
        fraction = 1#: accepted = False
        For cut = 0 To 4
            If used >= limit Then Exit Function
            trial = value
            For j = 1 To coordinates: trial(j) = trial(j) + fraction * correction(j): Next j
            If mWindow.Contains(trial) Then
                used = used + 1
                If mWindow.TryEvaluate(trial, False, residual, unused) Then
                    If mWindow.IsConverged(trial) Then
                        TestWriteJointWindowStep pass, used, startNorm, predicted, fraction
                        mMapped = trial: TestTryJointWindow = True: Exit Function
                    End If
                    For j = 1 To gauges: trialReaction(j) = reaction(j) + fraction * correction(coordinates + j): Next j
                    candidateNorm = TestWindowResidualWithReactions(residual, columns, trialReaction)
                    If candidateNorm < startNorm Then
                        value = trial: reaction = trialReaction: accepted = True: Exit For
                    End If
                End If
            End If
            fraction = 0.5 * fraction
        Next cut
        If Not accepted Then Exit Function
    Next pass
End Function

' Учитывает аффинную часть остатка без изменения материальной истории.
Private Function TestWindowResidualWithReactions(ByRef residual() As Double, ByRef columns() As Double, _
        ByRef reactions() As Double) As Double
    Dim i As Long, j As Long
    For i = 1 To UBound(columns, 2)
        For j = 1 To UBound(reactions): residual(i) = residual(i) + columns(j, i) * reactions(j): Next j
    Next i
    TestWindowResidualWithReactions = MaximumResidual(residual)
End Function

' Сохраняет только пробы с полной физической приёмкой.
Private Sub TestWriteJointWindowStep(ByVal pass As Long, ByVal used As Long, ByVal before As Double, _
        ByVal predicted As Double, ByVal fraction As Double)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestJointWindowReactionStep.csv" For Append As #channel
    Write #channel, pass, used, before, predicted, fraction
    Close #channel
End Sub
'@
$Window += @'

' Передаёт масштабированные реакции в том же порядке, что и слабые строки.
Friend Sub TestCopyWindowReactionColumns(ByRef columns() As Double)
    mEquations.TestCopyWeakReactionColumns columns
End Sub

Friend Function TestHasWindowExpired() As Boolean
    TestHasWindowExpired = mOwner.WallTimeExpired
End Function
'@
$Equations += @'

' Копирует действие реакций только на слабые строки, без физических усилий и фазы.
Friend Sub TestCopyWeakReactionColumns(ByRef columns() As Double)
    Dim i As Long, j As Long
    ReDim columns(1 To mGauges, 1 To mPhysical)
    For i = 1 To mPhysical
        For j = 1 To mGauges: columns(j, i) = mTestReactionColumns(j, i) / mForceTolerance: Next j
    Next i
End Sub
'@
return @{ Corrector = $Corrector; Window = $Window; Equations = $Equations }
