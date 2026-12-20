# ДЛЯ ТЕСТОВ. Проверяет прямое фазовое окно от принятой опоры или при холодном старте.
param([Parameter(Mandatory)][string]$Source, [ValidateSet('1.5','2')][string]$Span = '1.5',
    [switch]$NearPeakOnly, [switch]$FirstRefusal, [switch]$ContractedBeforeCorrection, [switch]$RetryContractedWidth)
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

if (!$NearPeakOnly -and $Span -ne '1.5') {
    $site = 'Private Const WINDOW_SPAN As Double = 1.5'
    $Source = Edit-Once $Source $site "Private Const WINDOW_SPAN As Double = $Span"
}

$site = '        ByVal calls As Long, ByVal postPeak As Boolean, ByRef arcCalls As Long, ByRef arcNorm As Double) As Boolean'
$Source = Edit-Once $Source $site ($site.Replace('arcNorm As Double)', 'arcNorm As Double, _' + "`n" +
    '        Optional ByVal opening As Double = WINDOW_SPAN)'))
$Source = Edit-Once $Source '    corrector.Configure WINDOW_SPAN,' '    corrector.Configure opening,'

$site = '        ByVal revision As Long, ByRef moved As Double, ByRef forward As Double) As Boolean'
$Source = Edit-Once $Source $site ($site.Replace('forward As Double)', 'forward As Double, _' + "`n" +
    '        Optional ByVal opening As Double = WINDOW_SPAN)'))
$Source = $Source.Replace('WindowTrialFits(anchor, phase, width, field, current, mode, actual, moved, forward, use, point, side, kind)',
    'WindowTrialFits(anchor, phase, width, field, current, mode, actual, moved, forward, use, point, side, kind, opening)')
$site = @'
        ByRef kind As ECoupledPhysicalLimitKind) As Boolean
    If current <= 0# Or current > mMaximum Then Exit Function
'@
$Source = Edit-Once $Source $site ($site.Replace('kind As ECoupledPhysicalLimitKind)',
    'kind As ECoupledPhysicalLimitKind, ByVal opening As Double)'))
$Source = Edit-Once $Source 'roundoff = 0.0000000001 * WINDOW_SPAN * width' 'roundoff = 0.0000000001 * opening * width'
$Source = Edit-Once $Source 'forward <= WINDOW_SPAN * width + roundoff' 'forward <= opening * width + roundoff'

$site = 'Private Function AdvanceContinuation(ByRef factor As Double) As Boolean'
$Source = Edit-Once $Source $site (@'
Private Function AdvanceContinuation(ByRef factor As Double) As Boolean
    If mTestReserveWidth > 0# Then
        If TestTryRecordedWindow(factor, mTestReserveWidth) Then AdvanceContinuation = True: Exit Function
        mTestReserveWidth = 0#: mTestWindowNextAnchor = mFields.Count + 3
    End If
'@)

if ($ContractedBeforeCorrection) {
    $site = '        mTestReserveWidth = 0#: mTestWindowNextAnchor = mFields.Count + 3' + "`n" + '    End If'
    $Source = Edit-Once $Source $site ($site + "`n" +
        '    If TestOpenContractedWindow(factor) Then AdvanceContinuation = True: Exit Function')
}
if ($RetryContractedWidth) {
    $site = 'If TestTryRecordedWindow(factor, mTestReserveWidth) Then'
    $Source = Edit-Once $Source $site 'If TestRecordedWindowWithSubdivision(factor, mTestReserveWidth) Then'
}

$site = '            '' После отказа геометрических поправок на спаде пробуем фазу по растягивающей координате ASD.'
$admission = @'
            If Not solved And predictor = 0 And cut = 2 And stage = fcsUsual And material Is Nothing Then
                If previousFraction = 1# And factor < mPeak And lastLength > 0# And mFields.Count >= mTestWindowNextAnchor{ADMISSION} Then
                    If TestTryRecordedWindow(factor, GeomMin(lastLength, h)) Then AdvanceField = True: Exit Function
                    mTestWindowNextAnchor = mFields.Count + 3
                End If
            End If
            ' После отказа геометрических поправок на спаде пробуем фазу по растягивающей координате ASD.
'@
if ($NearPeakOnly) {
    $minimumIndex = 'mPeakIndex + 1'
    if ($FirstRefusal) {
        $minimumIndex = 'mPeakIndex'
        $admission = $admission.Replace('cut = 2 And stage = fcsUsual', 'cut = 0 And stage <> fcsDeferredGuided')
    }
    $admission = $admission.Replace('{ADMISSION}', ' And _' + "`n" +
        "                        mFields.Count > $minimumIndex And lastLength <= h And mPeak - factor <= mPolicy.PeakTolerance(mPeak)")
} else {
    $admission = $admission.Replace('{ADMISSION}', '')
}
$Source = Edit-Once $Source $site $admission

$helper = @'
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
    stepScale = {SPAN} * width / spacing: forecast = anchor
    For i = 1 To UBound(anchor): forecast(i) = anchor(i) + stepScale * movement(i): Next i
    guess = factor + stepScale * (factor - lastLoad)
    If guess <= 0# Then Exit Function
    revision = mSolver.AcceptedRevision
    mSolver.DiscardStep: arcNorm = -1#
    ready = SolveWindowTrial(wcDirect, phase, aim, width, guess, factor, current, forecast, _
        WINDOW_DIRECT_CALLS, False, arcCalls, arcNorm, opening:={SPAN})
    If ready Then ready = AcceptWindowTrial(last, anchor, phase, origin, aim, width, spacing, factor, _
        forecast, current, wcDirect, revision, moved, forward, opening:={SPAN})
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
if ($ContractedBeforeCorrection) {
    $earlyHelper = @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' На поздней ветви переносит короткое окно перед перебором длинных фаз после заметного сокращения принятого шага.
Private Function TestOpenContractedWindow(ByRef factor As Double) As Boolean
    Dim index As Long: index = mFields.Count
    If mPolicy.StopAfterFirstPeak Or mPeakIndex < mDesignIndex Or mDesignIndex <= 0 Then Exit Function
    If index < mPeakIndex + 2 Or index < mTestWindowNextAnchor Or factor >= mPeak Then Exit Function
    If mPeak - factor > mPolicy.PeakTolerance(mPeak) Then Exit Function
    Dim last() As Double, anchor() As Double, previous() As Double, incoming As Double, earlier As Double
    Dim fraction As Double, prior As Double
    mTrace.ReadPoint index - 1, fraction, prior
    If fraction <> 1# Or factor <= prior Then Exit Function
    anchor = mFields(index): last = mFields(index - 1): previous = mFields(index - 2)
    incoming = mSolver.SpatialFieldDistance(last, anchor)
    earlier = mSolver.SpatialFieldDistance(previous, last)
    If incoming <= 0# Or incoming > earlier / (2# ^ (MAX_STEP_CUTS \ 2)) Then Exit Function
    TestOpenContractedWindow = TestTryRecordedWindow(factor, incoming)
    If Not TestOpenContractedWindow Then mTestWindowNextAnchor = index + 3
End Function
'@
    if ($RetryContractedWidth) {
        $earlyHelper = Edit-Once $earlyHelper 'TestOpenContractedWindow = TestTryRecordedWindow(factor, incoming)' `
            'TestOpenContractedWindow = TestRecordedWindowWithSubdivision(factor, incoming)'
    }
    $helper += $earlyHelper
}
if ($RetryContractedWidth) {
    $helper += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Перед возвратом к штатным фазам пробует два меньших окна на той же принятой истории.
Private Function TestRecordedWindowWithSubdivision(ByRef factor As Double, ByVal width As Double) As Boolean
    Dim cut As Long
    For cut = 0 To 2
        If mBudget.IsExpired Then Exit Function
        If TestTryRecordedWindow(factor, width / (2# ^ cut)) Then
            TestRecordedWindowWithSubdivision = True
            Exit Function
        End If
    Next cut
End Function
'@
}
$Source + "`n" + $helper.Replace('{SPAN}', $Span)
