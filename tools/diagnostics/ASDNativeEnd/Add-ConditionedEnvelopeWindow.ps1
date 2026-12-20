# ДЛЯ ТЕСТОВ. Временно подключает фазу по диссипации огибающих к штатному оконному корректору.
param(
    [Parameter(Mandatory)][System.Collections.IDictionary]$Codes,
    [switch]$AuditSeed,
    [switch]$RankSeeds,
    [switch]$ColdReserve,
    [switch]$ReopenWindow
)
$ErrorActionPreference = 'Stop'

function Edit-Once([string]$Code, [string]$Before, [string]$After) {
    if ([regex]::Matches($Code, [regex]::Escape($Before)).Count -ne 1) {
        throw "Недоступна точка подключения фазы диссипации: $Before"
    }
    return $Code.Replace($Before, $After.Replace("`r`n", "`n"))
}

$backbone = $Codes['CCoupledConcreteBackbone']
$site = 'Private mCachedInterval As Long'
$backbone = Edit-Once $backbone $site ($site + "`n" + 'Private mTestEnvelopeWork() As Double, mTestEnvelopeWorkReady As Boolean')
$Codes['CCoupledConcreteBackbone'] = $backbone + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Интегрирует заданную номинальную диаграмму, вычитая обратимую энергию в текущей точке.
Friend Function TestEnvelopeDissipation(ByVal coordinate As Double, ByVal modulus As Double) As Double
    If coordinate <= 0# Then Exit Function
    If Not mReady Or modulus <= 0# Then Err.Raise 5, , "Для огибающей нужны таблица и модуль упругости."
    Dim index As Long, left As Long, nominal As Double, effective As Double, x As Double, fraction As Double
    If Not mTestEnvelopeWorkReady Then
        ReDim mTestEnvelopeWork(1 To mCount)
        For index = 2 To mCount
            mTestEnvelopeWork(index) = mTestEnvelopeWork(index - 1) + _
                0.5 * (mNominal(index - 1) + mNominal(index)) * (mStrain(index) - mStrain(index - 1))
        Next index
        mTestEnvelopeWorkReady = True
    End If
    x = GeomMin(coordinate, mStrain(mCount))
    index = FindInterval(x)
    If x > mStrain(index) And index < mCount Then index = index + 1
    left = index - 1
    fraction = (x - mStrain(left)) / (mStrain(left + 1) - mStrain(left))
    nominal = mNominal(left) + fraction * (mNominal(left + 1) - mNominal(left))
    effective = mEffective(left) + fraction * (mEffective(left + 1) - mEffective(left))
    TestEnvelopeDissipation = mTestEnvelopeWork(left) + 0.5 * (mNominal(left) + nominal) * (x - mStrain(left)) _
        - nominal * effective / (2# * modulus)
End Function
'@

$Codes['CCoupledASDFlow'] += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Суммирует необратимые части работы двух одноосных огибающих.
Friend Function TestEnvelopeDensity(ByVal tension As Double, ByVal compression As Double) As Double
    TestEnvelopeDensity = mTension.TestEnvelopeDissipation(tension, modulus) + _
        mCompression.TestEnvelopeDissipation(compression, modulus)
End Function
'@

$Codes['CCoupledConcreteResponse'] += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает диссипацию пробного поля и принятой истории без пробной записи материала.
Friend Function TestReadEnvelopeDensity(ByVal point As Long, ByRef strain() As Double, _
        ByRef density As Double, Optional ByVal accepted As Boolean = False) As Boolean
    Dim tension As Double, compression As Double
    If accepted Then
        If Not TryReadAcceptedASDStrains(point, tension, compression) Then Exit Function
    Else
        If Not TryReadASDStrains(point, strain, tension, compression) Then Exit Function
    End If
    density = mASDFlow.TestEnvelopeDensity(tension, compression)
    TestReadEnvelopeDensity = True
End Function
'@

$newton = $Codes['CCoupledNewtonSolver']
$site = 'Private mFieldMetric As CCoupledSpatialMetric'
$newton = Edit-Once $newton $site ($site + "`n" + 'Private mTestEnvelopeMetric As CCoupledLinearSystem')
$site = '    Set mSection = section: Set mFieldMetric = Nothing: Set mResponse = response: Set mTensionEquation = Nothing'
$newton = Edit-Once $newton $site ($site + "`n" + '    Set mTestEnvelopeMetric = Nothing')
if ($RankSeeds) {
    $site = '        windowUpper = strainStep * windowCorrector.Span' + "`n" +
        '        If Not window.Prepare(Me, equations, normalized, right, strainStep, windowUpper, forceTolerance) Then'
    $newton = Edit-Once $newton $site @'
        windowUpper = strainStep * windowCorrector.Span
        Dim testSecantNorm As Double, testAffineNorm As Double, testSecantValid As Boolean, testAffineValid As Boolean
        testSecantValid = TestReadWindowSeedNorm(equations, secantCoordinates, right, strainStep, windowUpper, forceTolerance, testSecantNorm)
        testAffineValid = TestReadWindowSeedNorm(equations, seedCoordinates, right, strainStep, windowUpper, forceTolerance, testAffineNorm)
        If testSecantValid And testAffineValid Then
            useAffine = (testAffineNorm < testSecantNorm)
        ElseIf testSecantValid Or testAffineValid Then
            useAffine = testAffineValid
        End If
        If useAffine Then
            normalized = seedCoordinates: seedName = "аффинный прогноз"
        Else
            normalized = secantCoordinates: seedName = "секущий прогноз"
        End If
        Dim testChannel As Long: testChannel = FreeFile
        Open ThisWorkbook.Path & "\TestEnvelopeWindowSeedRanking.csv" For Append As #testChannel
        Write #testChannel, mAcceptedRevision, acceptedLambda, strainStep, Abs(CLng(testSecantValid)), testSecantNorm, _
            Abs(CLng(testAffineValid)), testAffineNorm, Abs(CLng(useAffine))
        Close #testChannel
        If Not window.Prepare(Me, equations, normalized, right, strainStep, windowUpper, forceTolerance) Then
'@
    $newton += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сравнивает реальную невязку при уже приложенной постоянной части, сохраняя геометрию окна.
Private Function TestReadWindowSeedNorm(ByVal equations As CCoupledProjectedEquations, ByRef coordinates() As Double, _
        ByRef right() As Double, ByVal lower As Double, ByVal upper As Double, ByVal tolerance As Double, _
        ByRef norm As Double) As Boolean
    If WallTimeExpired Then Exit Function
    Dim window As New CCoupledPhaseWindow, projection As New CCoupledLoadMinimaxProjection
    Dim residual() As Double, matrix() As Double, column() As Double, reduced() As Double, unused() As Double
    Dim i As Long, loadColumn As Long, shift As Double
    If Not window.Prepare(Me, equations, coordinates, right, lower, upper, tolerance) Then Exit Function
    If Not window.TryEvaluate(coordinates, True, residual, matrix) Then Exit Function
    loadColumn = UBound(coordinates): ReDim column(1 To UBound(residual))
    For i = 1 To UBound(residual): column(i) = matrix(loadColumn, i): Next i
    If Not projection.Prepare(column, loadColumn - 1) Then Exit Function
    If Not projection.TryReduce(residual, False, matrix, reduced, unused, shift) Then Exit Function
    norm = 0#
    For i = 1 To UBound(reduced): norm = GeomMax(norm, Abs(reduced(i))): Next i
    TestReadWindowSeedNorm = True
End Function
'@
}
$Codes['CCoupledNewtonSolver'] = $newton + "`n" +
    (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestConditionedEnvelopePhase.txt') -Raw -Encoding UTF8)

$continuation = $Codes['CCoupledFieldContinuation']
$site = 'Private mWindowResultantRejections As Long'
$continuation = Edit-Once $continuation $site ($site + "`n" + 'Private mTestEnvelopeStarted As Boolean, mTestEnvelopeWidth As Double')
if ($ReopenWindow) {
    $site = 'Private mTestEnvelopeStarted As Boolean, mTestEnvelopeWidth As Double'
    $continuation = Edit-Once $continuation $site ($site + "`n" + 'Private mTestEnvelopeRecall As Double, mTestEnvelopeNextReopen As Long')
}
if ($ColdReserve) {
    $site = 'Private Function AdvanceWindow(ByRef factor As Double) As Boolean'
    $continuation = Edit-Once $continuation $site @'
Private Function AdvanceWindow(ByRef factor As Double) As Boolean
    ' После смены направления один раз проверяем энергетическую нормаль с тем же материальным префиксом.
    If (mWindowUseLastStep And Not mTestEnvelopeStarted) Or mTestEnvelopeWidth > 0# Then
        mTestEnvelopeStarted = True
        If TestTryConditionedEnvelopeWindow(factor) Then AdvanceWindow = True: Exit Function
        mTestEnvelopeWidth = 0#
    End If
'@
} else {
    $site = 'Private Function AdvanceContinuation(ByRef factor As Double) As Boolean'
    $continuation = Edit-Once $continuation $site @'
Private Function AdvanceContinuation(ByRef factor As Double) As Boolean
    If Not mTestEnvelopeStarted Or mTestEnvelopeWidth > 0# Then
        mTestEnvelopeStarted = True
        If TestTryConditionedEnvelopeWindow(factor) Then AdvanceContinuation = True: Exit Function
        mTestEnvelopeWidth = 0#
    End If
'@
}
if ($AuditSeed) {
    $site = '        mTestEnvelopeStarted = True'
    $continuation = Edit-Once $continuation $site ('        If Not mTestEnvelopeStarted Then TestAuditEnvelopeSeed factor' + "`n" + $site)
    $continuation += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestEnvelopeSeedAudit.txt') -Raw -Encoding UTF8)
}
$continuation += "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestConditionedEnvelopeWindow.txt') -Raw -Encoding UTF8)
if ($ReopenWindow) {
    $continuation = $continuation.Replace("`r`n", "`n")
    $site = '    requested = GeomMin(WindowWidthLimit(factor), requested)' + "`n" +
        '    revision = mSolver.AcceptedRevision' + "`n" + '    For cut = 0 To 2'
    $continuation = Edit-Once $continuation $site @'
    requested = GeomMin(WindowWidthLimit(factor), requested)
    Dim testOriginalWidth As Double, testExpanded As Boolean, testLargeWidth As Double
    testOriginalWidth = requested
    If mTestEnvelopeRecall <= 0# Then mTestEnvelopeRecall = GeomMax(requested, MedianStep(SHORT_WINDOW))
    If requested <= WINDOW_SLOWDOWN * mTestEnvelopeRecall And index >= mTestEnvelopeNextReopen Then
        testLargeWidth = GeomMin(WindowWidthLimit(factor), 0.5 * mTestEnvelopeRecall)
        If testLargeWidth > requested Then
            testExpanded = True: requested = testLargeWidth
            mTestEnvelopeNextReopen = index + SHORT_WINDOW
        End If
    End If
    revision = mSolver.AcceptedRevision
    For cut = 0 To 2 + Abs(CLng(testExpanded))
'@
    $site = '            Write #channel, index, 0#, 0#, requested, 0, 0, 0#, 0#, 0#, before, mBudget.ElapsedSeconds' + "`n" +
        '            Close #channel' + "`n" + '            Exit Function'
    $continuation = Edit-Once $continuation $site @'
            Write #channel, index, 0#, 0#, requested, 0, 0, 0#, 0#, 0#, before, mBudget.ElapsedSeconds, Abs(CLng(testExpanded And cut = 0))
            Close #channel
            If testExpanded And cut = 0 Then GoTo ShortenEnvelopeTrial
            Exit Function
'@
    $site = '        Write #channel, index, alignment, share, requested, arcCalls, Abs(CLng(ready)), reached, moved, advance, before, mBudget.ElapsedSeconds'
    $continuation = Edit-Once $continuation $site ($site + ', Abs(CLng(testExpanded And cut = 0))')
    $site = '        If ready Then' + "`n" + '            factor = reached: mTestEnvelopeWidth = 1.15 * forward: mWindowWidth = mTestEnvelopeWidth'
    $continuation = Edit-Once $continuation $site @'
        If ready Then
            mTestEnvelopeRecall = GeomMax(mTestEnvelopeRecall, forward)
            factor = reached: mTestEnvelopeWidth = 1.15 * forward: mWindowWidth = mTestEnvelopeWidth
'@
    $site = '        requested = 0.5 * requested' + "`n" + '    Next cut'
    $continuation = Edit-Once $continuation $site @'
ShortenEnvelopeTrial:
        If testExpanded And cut = 0 Then
            requested = testOriginalWidth
        Else
            requested = 0.5 * requested
        End If
    Next cut
'@
}
$Codes['CCoupledFieldContinuation'] = $continuation
