# ДЛЯ ТЕСТОВ. Сравнивает прямое фазовое окно и штатное продолжение от общей опоры.
param([Parameter(Mandatory)][string]$Source, [ValidateSet('1.5','2')][string]$Span = '1.5')
$ErrorActionPreference = 'Stop'

function Edit-Once([string]$Code, [string]$Before, [string]$After) {
    if ([regex]::Matches($Code, [regex]::Escape($Before)).Count -ne 1) {
        throw 'Не найдена единственная точка подключения резерва окна.'
    }
    return $Code.Replace($Before, $After.Replace("`r`n", "`n"))
}

$site = 'Private mWindowResultantRejections As Long'
$Source = Edit-Once $Source $site (@'
Private mWindowResultantRejections As Long
Private mTestReserveWidth As Double, mTestWindowNextAnchor As Long
'@)

if ($Span -ne '1.5') {
    $site = 'Private Const WINDOW_SPAN As Double = 1.5'
    $Source = Edit-Once $Source $site "Private Const WINDOW_SPAN As Double = $Span"
}

$site = 'Private Function AdvanceContinuation(ByRef factor As Double) As Boolean'
$Source = Edit-Once $Source $site (@'
Private Function AdvanceContinuation(ByRef factor As Double) As Boolean
    If mTestReserveWidth > 0# Then
        If TestTryRecordedWindow(factor, mTestReserveWidth) Then AdvanceContinuation = True: Exit Function
        mTestReserveWidth = 0#: mTestWindowNextAnchor = mFields.Count + 3
    End If
'@)

$site = '            '' После отказа геометрических поправок на спаде пробуем фазу по растягивающей координате ASD.'
$Source = Edit-Once $Source $site (@'
            If Not solved And predictor = 0 And cut = 2 And stage = fcsUsual And material Is Nothing Then
                If previousFraction = 1# And factor < mPeak And lastLength > 0# And mFields.Count >= mTestWindowNextAnchor Then
                    If TestTryRecordedWindow(factor, GeomMin(lastLength, h)) Then AdvanceField = True: Exit Function
                    mTestWindowNextAnchor = mFields.Count + 3
                End If
            End If
            ' После отказа геометрических поправок на спаде пробуем фазу по растягивающей координате ASD.
'@)

$Source + "`n" + @'
' -------------------- ДЛЯ ТЕСТОВ --------------------
' Пробует узкое окно вдоль последнего принятого шага, сохраняя физическую приёмку штатного окна.
Private Function TestTryRecordedWindow(ByRef factor As Double, ByVal requested As Double) As Boolean
    If mBudget.IsExpired Or Not mUsePhaseWindow Or mDesignIndex <= 0 Then Exit Function
    Dim index As Long: index = mFields.Count
    Dim last() As Double, anchor() As Double, movement() As Double, phase() As Double, forecast() As Double
    Dim origin As Double, spacing As Double, width As Double, stepScale As Double, aim As Double, guess As Double
    Dim fraction As Double, lastLoad As Double, current As Double, moved As Double, forward As Double
    Dim i As Long, revision As Long, arcCalls As Long, arcNorm As Double, ready As Boolean
    anchor = mFields(index): last = mFields(index - 1): movement = anchor
    For i = 1 To UBound(anchor): movement(i) = anchor(i) - last(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(last, anchor, movement, phase, origin, spacing) Then Exit Function
    mTrace.ReadPoint index - 1, fraction, lastLoad
    If fraction <> 1# Then Exit Function
    width = GeomMin(requested, WindowWidthLimit(factor)): aim = origin + width
    stepScale = WINDOW_SPAN * width / spacing: forecast = anchor
    For i = 1 To UBound(anchor): forecast(i) = anchor(i) + stepScale * movement(i): Next i
    guess = factor + stepScale * (factor - lastLoad)
    If guess <= 0# Then Exit Function
    revision = mSolver.AcceptedRevision
    mSolver.DiscardStep: arcNorm = -1#
    ready = SolveWindowTrial(wcDirect, phase, aim, width, guess, factor, current, forecast, _
        WINDOW_DIRECT_CALLS, False, arcCalls, arcNorm)
    If ready Then ready = AcceptWindowTrial(last, anchor, phase, origin, aim, width, spacing, factor, _
        forecast, current, wcDirect, revision, moved, forward)
    If Not ready Then
        If mSolver.AcceptedRevision <> revision Then InvalidInput "Резерв окна изменил историю до приёмки."
        mSolver.DiscardStep
    End If
    Dim outputFile As Integer: outputFile = FreeFile
    Open ThisWorkbook.Path & "\TestRecordedWindowReserve.tsv" For Append As #outputFile
    Print #outputFile, CStr(index) & vbTab & Trim$(Str$(factor)) & vbTab & Trim$(Str$(width)) & vbTab & _
        CStr(Abs(CInt(ready))) & vbTab & CStr(arcCalls) & vbTab & Trim$(Str$(current)) & vbTab & Trim$(Str$(forward))
    Close #outputFile
    If ready Then
        factor = current: mTestReserveWidth = 1.3 * forward
        mWindowAccepted = mWindowAccepted + 1
        If mWindowFirstIndex = 0 Then mWindowFirstIndex = index
    End If
    TestTryRecordedWindow = ready
End Function
'@
