# ДЛЯ ТЕСТОВ. Использует точное восстановление реакций и λ после нелинейной фазовой поправки.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][ValidateSet('CCoupledFieldContinuation','CCoupledNewtonSolver')][string]$Module,
    [switch]$Adaptive
)

$sourceText = $Source.Replace("`r`n", "`n")
function Edit-Method([string]$Name,[scriptblock]$Edit) {
    $pattern = '(?ms)^(Friend|Private) Function ' + $Name + '\(.*?^End Function(?=\n|\z)'
    $matches = [regex]::Matches($sourceText,$pattern)
    if ($matches.Count -ne 1) {throw "Ожидался один метод $Name."}
    $body = $matches[0].Value
    $sourceText.Replace($body,(& $Edit $body))
}

function Replace-Site([string]$Body,[string]$Anchor,[string]$Replacement) {
    if ($Body.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Ожидалась одна точка правки. $Anchor"
    }
    $Body.Replace($Anchor,$Replacement.Replace("`r`n","`n"))
}

if ($Module -eq 'CCoupledFieldContinuation') {
    $sourceText = Edit-Method 'TryAdvanceAfterCompression' {
        param($body)
        $body = Replace-Site $body ('    sweeps = 2' + "`n" + '    If mPolicy.IsMaterialStrainLocalized(previousUse) Then sweeps = 1 ' + "' Около материала сохраняем исходный порядок поправок.") '    sweeps = 1'
        $body = Replace-Site $body '            For mode = 1 To 2' '            For mode = 1 To 1'
        $body = Replace-Site $body '                phaseIterations = 12' '                phaseIterations = 18'
        $body = Replace-Site $body '                    mAbsolute, mRelative, phaseIterations, fullSectionCorrection:=True, useStrainMetric:=(mode = 2), scaledTrustRegion:=(mode = 1))' @'
                    mAbsolute, mRelative, phaseIterations, fullSectionCorrection:=True, useStrainMetric:=True, testEliminateLinearPhase:=True)
'@
        $body
    }
    if ($Adaptive) {
        $sourceText = Edit-Method 'AdvanceField' {
            param($body)
            $site = '    If mCompressionAdvanceActive Then' + "`n" + '        If TryAdvanceCompression(factor) Then AdvanceField = True: Exit Function'
            Replace-Site $body $site @'
    If mCompressionAdvanceActive Then
        If Not TestApproachesPhaseTurn(factor) Then
            If TryAdvanceCompression(factor) Then AdvanceField = True: Exit Function
        End If
'@
        }
        $sourceText += "`n`n" + @'
' ДЛЯ ТЕСТОВ. Две секущие оценивают расстояние до точки с нулевой скоростью падения нагрузки.
Private Function TestApproachesPhaseTurn(ByVal factor As Double) As Boolean
    If mFields.Count < 3 Or factor <= 1# Then Exit Function
    Dim last() As Double, previous() As Double, earlier() As Double, recent As Double, preceding As Double
    Dim previousFactor As Double, earlierFactor As Double, fraction As Double, slope As Double, priorSlope As Double, distance As Double
    Dim channel As Long
    mTrace.ReadPoint mFields.Count - 1, fraction, previousFactor
    If fraction <> 1# Or previousFactor <= factor Then Exit Function
    mTrace.ReadPoint mFields.Count - 2, fraction, earlierFactor
    If fraction <> 1# Or earlierFactor <= previousFactor Then Exit Function
    last = mFields(mFields.Count): previous = mFields(mFields.Count - 1): earlier = mFields(mFields.Count - 2)
    recent = mSolver.SpatialFieldDistance(previous, last): preceding = mSolver.SpatialFieldDistance(earlier, previous)
    If recent <= 0# Or preceding <= 0# Then Exit Function
    slope = (previousFactor - factor) / recent: priorSlope = (earlierFactor - previousFactor) / preceding
    If priorSlope <= slope Then Exit Function
    distance = 0.5 * (recent + preceding) * slope / (priorSlope - slope)
    If distance > recent Then Exit Function
    channel = FreeFile
    Open ThisWorkbook.Path & "\TestExactPhaseTurn.csv" For Append As #channel
    Write #channel, mFields.Count, factor, previousFactor, earlierFactor, recent, preceding, distance, mBudget.ElapsedSeconds
    Close #channel
    TestApproachesPhaseTurn = True
End Function
'@
    }
} else {
    $sourceText = Edit-Method 'TryGuidedEquilibrium' {
        param($body)
        $body = Replace-Site $body 'Optional ByVal requireNondecreasingLoad As Boolean = False) As Boolean' @'
Optional ByVal requireNondecreasingLoad As Boolean = False, _
        Optional ByVal testEliminateLinearPhase As Boolean = False) As Boolean
'@
        Replace-Site $body 'TryStrainMetricCorrection(solution, maxIterations, increment)' 'TryStrainMetricCorrection(solution, maxIterations, increment, testEliminateLinearPhase)'
    }
    $sourceText = Edit-Method 'TryStrainMetricCorrection' {
        param($body)
        $body = Replace-Site $body 'ByVal width As Double) As Boolean' @'
ByVal width As Double, _
        Optional ByVal testEliminateLinear As Boolean = False) As Boolean
'@
        $body = Replace-Site $body '    Const GOAL As Double = 0.25000000, MAX_RADIUS As Double = 0.7' @'
    Const MAX_RADIUS As Double = 0.7
    Dim goal As Double, testPasses As Long
    goal = 0.25: testPasses = GeomMin(iterations, 14)
    If testEliminateLinear Then
        If mArcLoadProjection <> 0# Or Not mFieldConstraint Is Nothing Then Exit Function
        goal = 0.95: testPasses = GeomMin(iterations, 24)
    End If
'@
        $body = Replace-Site $body '    For pass = 1 To GeomMin(iterations, 14)' '    For pass = 1 To testPasses'
        $body = Replace-Site $body '        If pass < GeomMin(iterations, 14) Then' '        If pass < testPasses Then'
        $body = Replace-Site $body '    If Not ReadEquationSystem(solution, True, raw, tangent, False) Then Exit Function' @'
    If Not ReadEquationSystem(solution, True, raw, tangent, testEliminateLinear, centeredProbe:=testEliminateLinear) Then Exit Function
'@
        $body = Replace-Site $body '    mSection.CopyResultantResidualProjection projection' @'
    mSection.CopyResultantResidualProjection projection
    Dim testAuxiliary As CCoupledNullSpace, testColumns() As Double, testRead As Boolean
    If testEliminateLinear Then
        Set testAuxiliary = New CCoupledNullSpace
        If Not TestPreparePhaseLinearColumns(tangent, projection, testColumns, testAuxiliary) Then Exit Function
        If Not TestBalancePhaseTrial(solution, plane, pivot, offset, area, length, residual, good, field, testColumns, testAuxiliary) Then Exit Function
    End If
'@
        $body = Replace-Site $body '            If ReadProjectedSectionEquations(trial, plane, pivot, offset, area, length, candidate, candidateOK, field) Then' @'
            testRead = False
            If testEliminateLinear Then
                testRead = TestBalancePhaseTrial(trial, plane, pivot, offset, area, length, candidate, candidateOK, field, testColumns, testAuxiliary)
            Else
                testRead = ReadProjectedSectionEquations(trial, plane, pivot, offset, area, length, candidate, candidateOK, field)
            End If
            If testRead Then
'@
        $body = Replace-Site $body '                    If candidateScore < score Or (score > 1# And candidateScore <= 1.02 * score And candidateSquares < 0.64 * sumSquares) Then' @'
                    If testEliminateLinear Then
                        testRead = (candidateSquares < sumSquares)
                    Else
                        testRead = (candidateScore < score Or (score > 1# And candidateScore <= 1.02 * score And candidateSquares < 0.64 * sumSquares))
                    End If
                    If testRead Then
'@
        $body = Replace-Site $body '            If Not ReadEquationSystem(solution, True, raw, tangent, False) Then Exit For' @'
            If Not ReadEquationSystem(solution, True, raw, tangent, testEliminateLinear, centeredProbe:=testEliminateLinear) Then Exit For
'@
        $body
    }
    $sourceText += "`n`n" + [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ExactLinearPhase.txt'))
}
$sourceText
