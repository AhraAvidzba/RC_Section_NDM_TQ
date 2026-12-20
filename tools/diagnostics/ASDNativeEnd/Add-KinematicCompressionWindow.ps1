# ДЛЯ ТЕСТОВ. Сравнивает оконную фазу по деформациям сжимаемого бетона со штатной секущей.
param(
    [Parameter(Mandatory)][string]$Continuation,
    [Parameter(Mandatory)][string]$Newton,
    [switch]$PrimeRecordedAnchor
)

function Edit-Once([string]$Code, [string]$Before, [string]$After) {
    if ([regex]::Matches($Code, [regex]::Escape($Before)).Count -ne 1) {
        throw "Недоступна точка проверки фазы сжатия: $Before"
    }
    return $Code.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Continuation = $Continuation.Replace("`r`n", "`n")
$Newton = $Newton.Replace("`r`n", "`n")
$site = '    revision = mSolver.AcceptedRevision' + "`n" + '    For cut ='
$Continuation = Edit-Once $Continuation $site @'
    If mWindowUseLastStep And mStableWindowSteps = 0 Then
        If TestTryKinematicWindow(factor, width) Then AdvanceWindow = True: Exit Function
    End If
    revision = mSolver.AcceptedRevision
    For cut =
'@
if ($PrimeRecordedAnchor) {
    $site = 'Private mWindowResultantRejections As Long'
    $Continuation = Edit-Once $Continuation $site ($site + "`n" + 'Private mTestKinematicStarted As Boolean')
    $site = 'Private Function AdvanceContinuation(ByRef factor As Double) As Boolean'
    $Continuation = Edit-Once $Continuation $site @'
Private Function AdvanceContinuation(ByRef factor As Double) As Boolean
    If Not mTestKinematicStarted Then
        mTestKinematicStarted = True
        If TestTryKinematicWindow(factor, WINDOW_WIDTH) Then AdvanceContinuation = True: Exit Function
    End If
'@
}
$Continuation += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Меняет скалярную фазу, сохраняя физическое продвижение и полную проверку кандидата.
Private Function TestTryKinematicWindow(ByRef factor As Double, ByVal requested As Double) As Boolean
    If mBudget.IsExpired Or Not mUsePhaseWindow Or mDesignIndex <= 0 Then Exit Function
    Dim index As Long: index = mFields.Count
    If index < 3 Or index <= mDesignIndex Then Exit Function
    Dim previous() As Double, anchor() As Double, motion() As Double, recent() As Double, phase() As Double, field() As Double
    Dim length As Double, origin As Double, spacing As Double, alignment As Double, width As Double, target As Double
    Dim guess As Double, reached As Double, moved As Double, forward As Double, physicalAdvance As Double
    Dim rate As Double, channel As Long, i As Long, revision As Long, arcCalls As Long, arcNorm As Double
    Dim ready As Boolean, oriented As Boolean, before As Double
    previous = mFields(index - 1): anchor = mFields(index): motion = anchor
    For i = 1 To UBound(anchor): motion(i) = anchor(i) - previous(i): Next i
    If Not mSolver.SelectSpatialDirectionControl(previous, anchor, motion, recent, origin, length) Then Exit Function
    If Not mSolver.TestKinematicCompressionPhase(anchor, motion, recent, length, phase, alignment) Then Exit Function
    origin = 0#
    For i = 1 To UBound(anchor): origin = origin + phase(i) * anchor(i): Next i
    spacing = alignment * length
    width = alignment * GeomMin(requested, length)
    If width <= 0# Then Exit Function
    target = origin + width
    field = anchor
    For i = 1 To UBound(field): field(i) = anchor(i) + (width / spacing) * motion(i): Next i
    rate = WindowLoadRate(index - 1)
    guess = GeomMax(factor * 0.1, factor + width / alignment * rate)
    revision = mSolver.AcceptedRevision: before = mBudget.ElapsedSeconds
    mSolver.DiscardStep
    ready = SolveWindowTrial(wcDirect, phase, target, width, guess, factor, reached, field, WINDOW_DIRECT_CALLS, _
        False, arcCalls, arcNorm)
    If ready Then
        moved = mSolver.SpatialFieldDistance(anchor, field)
        For i = 1 To UBound(field): physicalAdvance = physicalAdvance + recent(i) * (field(i) - anchor(i)): Next i
        oriented = (physicalAdvance >= 0.5 * moved And moved <= 2.5 * width / alignment)
    End If
    If ready And oriented Then
        ready = AcceptWindowTrial(previous, anchor, phase, origin, target, width, spacing, factor, _
            field, reached, wcDirect, revision, moved, forward)
    Else
        ready = False
    End If
    If ready Then
        factor = reached: mWindowWidth = 1.3 * physicalAdvance
        mWindowUseLastStep = True: mWindowTurned = False: mStableWindowSteps = 0
        mWindowArcCalls = arcCalls: mWindowArcNorm = arcNorm
        mWindowAccepted = mWindowAccepted + 1
        If mWindowFirstIndex = 0 Then mWindowFirstIndex = index
        mLastFailure = vbNullString: mLastTrialAboveMaximum = False
    Else
        If mSolver.AcceptedRevision <> revision Then InvalidInput "Отказ фазы сжатия изменил историю материала."
        mSolver.DiscardStep
    End If
    channel = FreeFile
    Open ThisWorkbook.Path & "\TestKinematicCompressionWindow.csv" For Append As #channel
    Write #channel, index, alignment, width, arcCalls, arcNorm, Abs(CLng(ready)), reached, moved, physicalAdvance, _
        before, mBudget.ElapsedSeconds
    Close #channel
    TestTryKinematicWindow = ready
End Function
'@

$site = 'Private mFieldMetric As CCoupledSpatialMetric'
$Newton = Edit-Once $Newton $site ($site + "`n" + 'Private mTestCompressionMetric As CCoupledLinearSystem')
$site = '    Set mSection = section: Set mFieldMetric = Nothing: Set mResponse = response: Set mTensionEquation = Nothing'
$Newton = Edit-Once $Newton $site ($site + "`n" + '    Set mTestCompressionMetric = Nothing')
$Newton += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Собирает координату из градиентов главной деформации в бетоне, где сжатие растёт по секущей.
Friend Function TestKinematicCompressionPhase(ByRef field() As Double, ByRef movement() As Double, _
        ByRef recent() As Double, ByVal length As Double, ByRef phase() As Double, ByRef alignment As Double) As Boolean
    Dim physical As Long, point As Long, side As Long, i As Long, z As Double, area As Double, x As Double, y As Double
    Dim strain(1 To 6) As Double, change(1 To 6) As Double, gradient(1 To 6) As Double, dual() As Double
    Dim slope As Double, norm As Double, advance As Double
    physical = mGaugeStart - 1
    ReDim phase(1 To mDegreeCount)
    For point = 1 To mSection.ConcretePointCount
        If WallTimeExpired Then Exit Function
        mSection.Point point, x, y, area
        If area > 0# Then
            For side = -1 To 1
                z = side * SPATIAL_HALF_STEP
                mSection.PointStrainAtStation point, field, z, strain
                If TestPrincipalCompressionGradient(strain, gradient) Then
                    mSection.PointStrainAtStation point, movement, z, change
                    slope = 0#
                    For i = 1 To 6: slope = slope + gradient(i) * change(i): Next i
                    If slope > 0# Then
                        For i = 1 To 6: gradient(i) = area * slope * gradient(i): Next i
                        mSection.AddStationStrainGradient point, z, gradient, phase
                    End If
                End If
            Next side
        End If
    Next point
    For i = 1 To physical: advance = advance + phase(i) * movement(i): Next i
    If advance <= 0# Or length <= 0# Then Exit Function
    If Not TestPrepareCompressionPhaseMetric() Then Exit Function
    dual = phase
    If Not mTestCompressionMetric.SolveFactored(dual) Then Exit Function
    For i = 1 To physical: norm = norm + phase(i) * dual(i): Next i
    If norm <= 0# Then Exit Function
    norm = Sqr(norm)
    alignment = GeomMin(1#, advance / (norm * length))
    For i = 1 To physical: phase(i) = phase(i) / norm: Next i
    If alignment < 0.5 Then
        ' Биссектор единичных фаз удерживает исходный прогноз в допустимом конусе.
        norm = Sqr(2# + 2# * alignment)
        For i = 1 To physical: phase(i) = (phase(i) + recent(i)) / norm: Next i
        alignment = Sqr(0.5 * (1# + alignment))
    End If
    TestKinematicCompressionPhase = True
End Function

' Факторизует тензорную метрику с неизменными геометрическими связями один раз.
Private Function TestPrepareCompressionPhaseMetric() As Boolean
    If mTestCompressionMetric Is Nothing Then
        Dim zero() As Double, residual() As Double, metric() As Double, i As Long, j As Long
        ReDim zero(1 To mDegreeCount)
        mSection.StartEquations zero, zero, residual, metric, True
        PrepareSpatialArcMetric
        For j = 1 To mGaugeStart - 1
            For i = 1 To mGaugeStart - 1: metric(i, j) = mSpatialArcMetric(i, j): Next i
        Next j
        Dim factor As New CCoupledLinearSystem
        If Not factor.Factor(metric, mDegreeCount) Then Exit Function
        Set mTestCompressionMetric = factor
    End If
    TestPrepareCompressionPhaseMetric = True
End Function

' Проектор простого наименьшего главного значения тензора в инженерных компонентах.
Private Function TestPrincipalCompressionGradient(ByRef strain() As Double, ByRef gradient() As Double) As Boolean
    Dim tensor(1 To 6) As Double, trace As Double, equivalent As Double, hi As Double, mid As Double, lo As Double
    Dim magnitude As Double, denominator As Double, i As Long, xy As Double, xz As Double, yz As Double
    For i = 1 To 3: tensor(i) = strain(i): Next i
    For i = 4 To 6: tensor(i) = 0.5 * strain(i): Next i
    CoupledStressInvariants tensor, trace, equivalent, hi, mid, lo
    If lo >= 0# Then Exit Function
    magnitude = GeomMax(Abs(lo), Abs(hi))
    If mid - lo <= 0.00000001 * magnitude Then Exit Function
    denominator = (lo - mid) * (hi - lo)
    xy = tensor(4): xz = tensor(5): yz = tensor(6)
    gradient(1) = ((tensor(1) - mid) * (tensor(1) - hi) + xy * xy + xz * xz) / denominator
    gradient(2) = ((tensor(2) - mid) * (tensor(2) - hi) + xy * xy + yz * yz) / denominator
    gradient(3) = ((tensor(3) - mid) * (tensor(3) - hi) + xz * xz + yz * yz) / denominator
    gradient(4) = (xy * (tensor(1) + tensor(2) - mid - hi) + xz * yz) / denominator
    gradient(5) = (xz * (tensor(1) + tensor(3) - mid - hi) + xy * yz) / denominator
    gradient(6) = (yz * (tensor(2) + tensor(3) - mid - hi) + xy * xz) / denominator
    TestPrincipalCompressionGradient = True
End Function
'@

return @{ Continuation = $Continuation; Newton = $Newton }
