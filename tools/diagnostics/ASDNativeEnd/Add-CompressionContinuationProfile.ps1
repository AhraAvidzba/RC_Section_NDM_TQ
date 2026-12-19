# ДЛЯ ТЕСТОВ. Измеряет штатное продолжение ASD в отдельной книге.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][ValidateSet('CCoupledNewtonSolver','CCoupledFieldContinuation','CCoupledFieldPeakSearch','CCoupledMinimaxStep')][string]$Module,
    [switch]$ProbeFeasibleCorrection,
    [switch]$ProbeWiderPhase,
    [switch]$ReuseCompressionBounds
)

if ($ReuseCompressionBounds -and $ProbeFeasibleCorrection) {throw 'Нужен проверенный оптимум перед сужением границ.'}

$sourceText=$Source.Replace("`r`n","`n")
function Edit-Method([string]$Name,[scriptblock]$Edit) {
    $pattern='(?ms)^(Friend|Private) Function '+$Name+'\(.*?^End Function(?=\n|\z)'
    $matches=[regex]::Matches($sourceText,$pattern)
    if ($matches.Count -ne 1) {throw "Ожидался один метод $Name."}
    $original=$matches[0].Value
    $updated=& $Edit $original
    $sourceText.Replace($original,$updated)
}

function Replace-Site([string]$Body,[string]$Anchor,[string]$Replacement) {
    if ($Body.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Ожидалась одна точка измерения. $Anchor"
    }
    $Body.Replace($Anchor,$Replacement.Replace("`r`n","`n"))
}

if ($Module -eq 'CCoupledFieldPeakSearch') {
    $writerSource=[IO.File]::ReadAllText((Join-Path $PSScriptRoot '../Prepare-CoupledBranchTrace.ps1'))
    $writer=[regex]::Match($writerSource,'(?ms)^Private Sub TestWriteAcceptedBranch\(.*?^End Sub(?=\r?\n)').Value
    if (!$writer) {throw 'Нет общей записи принятой ветви.'}
    $sourceText=Edit-Method 'Confirm' {
        param($body)
        $check='        If fields.Count <> trace.Count Or fields.Count = 0 Then Exit Function'
        Replace-Site $body $check ($check+"`n"+'        TestWriteAcceptedBranch fields, trace')
    }
    $sourceText+="`n`n' -------------------- ДЛЯ ТЕСТОВ --------------------`n"+$writer
} elseif ($Module -eq 'CCoupledMinimaxStep') {
    if (!$ProbeFeasibleCorrection) {throw 'Дополнительная проба минимакса должна быть включена.'}
    $sourceText=Edit-Method 'TryMinimizeConstrained' {
        param($body)
        $body=Replace-Site $body 'ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean' @'
ByRef correction() As Double, ByRef predictedNorm As Double, _
        Optional ByVal sufficientNorm As Double = 0#, Optional ByRef paused As Boolean = False) As Boolean
'@
        $body=Replace-Site $body 'planeCount, correction, predictedNorm)' @'
planeCount, correction, predictedNorm, sufficientNorm)
    paused = mHasPausedTrial
'@
        $body+"`n`n"+@'
' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возобновляет те же ограниченные уравнения, если достаточная линейная проба не дала нелинейного равновесия.
Friend Function TestResumeConstrained(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef planes() As Double, ByRef bounds() As Double, ByVal planeCount As Long, _
        ByRef correction() As Double, ByRef predictedNorm As Double) As Boolean
    If Not mHasPausedTrial Then Err.Raise 5, "CCoupledMinimaxStep", "Нет приостановленной ограниченной поправки."
    TestResumeConstrained = Solve(matrix, residual, widths, planes, bounds, planeCount, correction, predictedNorm, resumeTrial:=True)
End Function
'@
    }
} elseif ($Module -eq 'CCoupledNewtonSolver') {
    $sourceText=Edit-Method 'TryCompressionAdvanceTrial' {
        param($body)
        $head=@'
    Dim testStart As Double, testAt As Double, testTangentTime As Double, testProbeTime As Double, testLPTime As Double
    Dim testPlanesTime As Double, testTangents As Long, testProbes As Long, testLP As Long, testPivots As Long
    Dim testChannel As Long, testOK As Boolean, testGuarded As Long, testPauses As Long, testEarly As Long
    testStart = mWallBudget.ElapsedSeconds
'@
        $anchor='    ResetSolveState'
        $body=Replace-Site $body $anchor ($head+"`n"+$anchor)
        $body=Replace-Site $body '            If Not ReadCompressionAdvanceSystem(x, True, stepSize, tolerance, limit, projection, score, residual, matrix) Then GoTo Finish' @'
            testAt = mWallBudget.ElapsedSeconds
            testOK = ReadCompressionAdvanceSystem(x, True, stepSize, tolerance, limit, projection, score, residual, matrix)
            testTangents = testTangents + 1: testTangentTime = testTangentTime + mWallBudget.ElapsedSeconds - testAt
            If Not testOK Then GoTo Finish
'@
        $body=Replace-Site $body '        If Not optimizer.TryMinimizeConstrained(matrix, residual, trust, planes, bounds, 4, delta, predicted) Then Exit For' @'
        testAt = mWallBudget.ElapsedSeconds
        testOK = optimizer.TryMinimizeConstrained(matrix, residual, trust, planes, bounds, 4, delta, predicted)
        testLP = testLP + 1: testPivots = testPivots + optimizer.PivotCount
        testLPTime = testLPTime + mWallBudget.ElapsedSeconds - testAt
        If Not testOK Then Exit For
'@
        foreach ($site in @(@('        ','GoTo Finish'),@('                ','Exit For'))) {
            $pad=$site[0]; $stop=$site[1]
            $read='ReadCompressionAdvanceSystem(trial, False, stepSize, tolerance, limit, projection, nextScore, trialResidual, matrix)'
            $body=Replace-Site $body ($pad+'If Not '+$read+' Then '+$stop) ((@(
                'testAt = mWallBudget.ElapsedSeconds',
                ('testOK = '+$read),
                'testProbes = testProbes + 1: testProbeTime = testProbeTime + mWallBudget.ElapsedSeconds - testAt',
                ('If Not testOK Then '+$stop)
            ) | ForEach-Object {$pad+$_}) -join "`n")
        }
        $anchor='                measuredOK = AppendCrossedPrincipalPlanes(x, trial, stepSize, planes, bounds, count, touched, _'+"`n"+
            '                    originStress, originSpectrum, originRead)'
        $body=Replace-Site $body $anchor ('                testAt = mWallBudget.ElapsedSeconds'+"`n"+$anchor+"`n"+
            '                testPlanesTime = testPlanesTime + mWallBudget.ElapsedSeconds - testAt')
        $anchor='                measuredOK = optimizer.TryExtendConstrainedWithReserve(reserve, matrix, residual, trust, planes, bounds, count, delta, predicted, reserveUsed)'
        $body=Replace-Site $body $anchor ('                testAt = mWallBudget.ElapsedSeconds'+"`n"+$anchor+"`n"+@'
                testGuarded = testGuarded + 1: testLPTime = testLPTime + mWallBudget.ElapsedSeconds - testAt
'@)
        if ($ReuseCompressionBounds) {
            $anchor='    Dim reserve As New CCoupledMinimaxStep, savedBasis As CCoupledMinimaxStep'
            $body=Replace-Site $body $anchor ($anchor+"`n"+@'
    Dim testBaseSnapshot As Variant, testBase As CCoupledMinimaxStep, testReuses As Long, testReuseAttempts As Long, testCopies As Long
    Dim testWarmSeconds As Double, testCopySeconds As Double, testWarmAt As Double
'@)
            $anchor='        testOK = optimizer.TryMinimizeConstrained(matrix, residual, trust, planes, bounds, 4, delta, predicted)'
            $body=Replace-Site $body $anchor @'
        testOK = False
        If sameOrigin Then
            testReuseAttempts = testReuseAttempts + 1
            testOK = optimizer.TestShrinkConstrainedBounds(matrix, residual, trust, planes, bounds, delta, predicted, 4)
            testWarmSeconds = testWarmSeconds + mWallBudget.ElapsedSeconds - testAt
            If testOK Then testReuses = testReuses + 1
        End If
        If Not testOK And Not WallTimeExpired Then _
            testOK = optimizer.TryMinimizeConstrained(matrix, residual, trust, planes, bounds, 4, delta, predicted)
'@
            $anchor='                measuredOK = optimizer.TryExtendConstrainedWithReserve(reserve, matrix, residual, trust, planes, bounds, count, delta, predicted, reserveUsed)'
            $body=Replace-Site $body $anchor (@'
                If pass = 1 Then
                    testWarmAt = mWallBudget.ElapsedSeconds
                    Set testBase = optimizer
                    testBaseSnapshot = optimizer.TestSaveConstrainedTable()
                    testCopySeconds = testCopySeconds + mWallBudget.ElapsedSeconds - testWarmAt
                    testCopies = testCopies + 1
                End If
'@+"`n"+$anchor)
            $anchor='            trial = best: nextScore = bestScore: ratio = bestRatio'
            $body=Replace-Site $body $anchor (@'
            If Not IsEmpty(testBaseSnapshot) Then
                testWarmAt = mWallBudget.ElapsedSeconds
                If Not optimizer Is testBase Then Set reserve = optimizer: Set optimizer = testBase
                optimizer.TestRestoreConstrainedTable testBaseSnapshot
                testBaseSnapshot = Empty: Set testBase = Nothing
                testCopySeconds = testCopySeconds + mWallBudget.ElapsedSeconds - testWarmAt
            End If
'@+"`n"+$anchor)
        }
        if ($ProbeFeasibleCorrection) {
            $anchor='        testOK = optimizer.TryMinimizeConstrained(matrix, residual, trust, planes, bounds, 4, delta, predicted)'
            $body=Replace-Site $body $anchor @'
        Dim testPaused As Boolean, testTarget As Double
        testTarget = 0#
        If score > 1# Then testTarget = 0.7 ' Тот же запас линейного прогноза, что у обычной минимаксной поправки.
        testOK = optimizer.TryMinimizeConstrained(matrix, residual, trust, planes, bounds, 4, delta, predicted, testTarget, testPaused)
'@
            $anchor='        If Not testOK Then Exit For'+"`n"+'        gain = score - predicted'
            $body=Replace-Site $body $anchor @'
        If testPaused Then
            testPauses = testPauses + 1
            If testOK Then
                ' Линеаризация служит только для предложения. Стоп требует обычной нелинейной оценки.
                ReDim trialVector(1 To columns)
                For i = 1 To columns: trialVector(i) = delta(i): Next i
                mMinimaxBasis.Expand trialVector, stepSize, expanded
                trial = x
                For i = 1 To size: trial(i) = trial(i) + expanded(i): Next i
                testAt = mWallBudget.ElapsedSeconds
                testOK = ReadCompressionAdvanceSystem(trial, False, stepSize, tolerance, limit, projection, nextScore, trialResidual, matrix)
                testProbes = testProbes + 1: testProbeTime = testProbeTime + mWallBudget.ElapsedSeconds - testAt
                If testOK And nextScore <= 1# Then
                    proposed = mHybridSeed(size) + trial(size) * mHybridScales(size)
                    If proposed > 0# Then
                        SetControlledLoad proposed, load
                        actualTolerance = EquilibriumTolerance(absolute, relative)
                        If nextScore * tolerance <= actualTolerance Then
                            x = trial: score = nextScore: testEarly = testEarly + 1
                            Exit For
                        End If
                    End If
                End If
            End If
            If WallTimeExpired Then GoTo Finish
            Dim testBeforeResume As Long: testBeforeResume = optimizer.PivotCount
            testAt = mWallBudget.ElapsedSeconds
            testOK = optimizer.TestResumeConstrained(matrix, residual, trust, planes, bounds, 4, delta, predicted)
            testLPTime = testLPTime + mWallBudget.ElapsedSeconds - testAt
            testPivots = testPivots + optimizer.PivotCount - testBeforeResume
        End If
        If Not testOK Then Exit For
        gain = score - predicted
'@
        }
        $body=Replace-Site $body 'Finish:' @'
Finish:
    testChannel = FreeFile
    Open ThisWorkbook.Path & "\TestCompressionCosts.csv" For Append As #testChannel
    Write #testChannel, mAcceptedRevision, width, Abs(CLng(guard)), last, factor, Abs(CLng(TryCompressionAdvanceTrial)), _
        testStart, mWallBudget.ElapsedSeconds, testTangentTime, testProbeTime, testLPTime, testPlanesTime, _
        testTangents, testProbes, testLP, testGuarded, testPivots, testPauses, testEarly
    Close #testChannel
'@
        if ($ReuseCompressionBounds) {
            $anchor='Finish:'
            $body=Replace-Site $body $anchor ($anchor+"`n"+@'
    testChannel = FreeFile
    Open ThisWorkbook.Path & "\TestCompressionBoundReuse.csv" For Append As #testChannel
    Write #testChannel, mAcceptedRevision, width, testReuseAttempts, testReuses, testCopies, testWarmSeconds, testCopySeconds
    Close #testChannel
'@)
        }
        $body
    }
} else {
    $sourceText=Edit-Method 'TryAdvanceAfterCompression' {
        param($body)
        $anchor='                accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, width, _'+"`n"+
            '                    mAbsolute, mRelative, phaseIterations, fullSectionCorrection:=True, useStrainMetric:=(mode = 2), scaledTrustRegion:=(mode = 1))'
        $body=Replace-Site $body $anchor (@'
                Dim testStart As Double, testCorrected As Double, testSolved As Boolean, testChannel As Long
                testStart = mBudget.ElapsedSeconds
'@+"`n"+$anchor+"`n"+'                testCorrected = mBudget.ElapsedSeconds: testSolved = accepted')
        $anchor='                If mSolver.AcceptedRevision <> revision Then InvalidInput "Фазовая проба изменила принятую историю."'
        Replace-Site $body $anchor (@'
                testChannel = FreeFile
                Open ThisWorkbook.Path & "\TestCompressionPhaseCosts.csv" For Append As #testChannel
                Write #testChannel, mFields.Count, mode, cut, phaseSweep, Abs(CLng(testSolved)), Abs(CLng(accepted)), _
                    testStart, testCorrected, mBudget.ElapsedSeconds, width, current, use
                Close #testChannel
'@+"`n"+$anchor)
    }
    if ($ProbeWiderPhase) {
        $sourceText=Replace-Site $sourceText 'Private mPhaseAfterCompression As Boolean' @'
Private mPhaseAfterCompression As Boolean
Private mTestPostPeakEasy As Long
'@
        $sourceText=Edit-Method 'CurvatureStepLimit' {
            param($body)
            $body=Replace-Site $body 'ByVal factor As Double) As Double' 'ByVal factor As Double, Optional ByVal errorShare As Double = -1#) As Double'
            $body=Replace-Site $body '    CurvatureStepLimit = 1E+30' (@'
    If errorShare < 0# Then errorShare = mStepErrorShare
    CurvatureStepLimit = 1E+30
'@)
            Replace-Site $body '2# * mStepErrorShare * mPolicy.PeakTolerance(factor)' '2# * errorShare * mPolicy.PeakTolerance(factor)'
        }
        $sourceText=Edit-Method 'TryAdvanceAfterCompression' {
            param($body)
            $anchor='    For phaseSweep = 1 To sweeps'+"`n"+'        For cut = 0 To 3'+"`n"+
                '            share = 0.5 ^ cut: width = spacing * share: coordinate = origin + width'
            $body=Replace-Site $body $anchor @'
    Dim testWide As Double, testFirstCut As Long
    If mTestPostPeakEasy >= 2 And Not mPolicy.IsMaterialStrainLocalized(previousUse) Then
        If factor < mPeak - mPolicy.PeakTolerance(mPeak) Then
            testWide = GeomMin(Sqr(STEP_GROWTH) * spacing, CurvatureStepLimit(factor, 0.5))
            If testWide > 1.05 * spacing Then testFirstCut = -1
        End If
    End If
    For phaseSweep = 1 To sweeps
        For cut = testFirstCut To 3
            share = 0.5 ^ cut
            If cut < 0 Then share = testWide / spacing: mTestPostPeakEasy = 0
            width = spacing * share: coordinate = origin + width
'@
            $body=Replace-Site $body '                If phaseSweep = 2 And mode = 2 Then Exit For' @'
                If cut < 0 And mode = 2 Then Exit For
                If phaseSweep = 2 And mode = 2 Then Exit For
'@
            $anchor='                    If accepted And mPolicy.IsMaterialStrainLocalized(use) Then'
            $body=Replace-Site $body $anchor (@'
                    If cut < 0 And moved > 1.25 * width Then accepted = False
'@+"`n"+$anchor)
            $anchor='                    factor = current: TryAdvanceAfterCompression = True'
            $body=Replace-Site $body $anchor (@'
                    If phaseSweep = 1 And cut <= 0 And mode = 1 And moved <= 1.15 * width Then
                        mTestPostPeakEasy = mTestPostPeakEasy + 1
                    Else
                        mTestPostPeakEasy = 0
                    End If
'@+"`n"+$anchor)
            Replace-Site $body ('        Next cut'+"`n"+'    Next phaseSweep') @'
        Next cut
        testFirstCut = 0
    Next phaseSweep
'@
        }
    }
}
$sourceText
