# ДЛЯ ТЕСТОВ. Сверяет нижний вклад допуска и расходы на уточнение материальной точки.
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][ValidateSet('CCoupledFieldContinuation','CCoupledNewtonSolver','CCoupledMinimaxStep')][string]$Module,
    [switch]$ReplayPhase,
    [switch]$ResumeWidePhase,
    [switch]$DeferFrozenFloor,
    [switch]$AdvanceMaterialTarget,
    [switch]$CenterMaterialSlab,
    [switch]$ReuseMaterialBounds,
    [switch]$ReuseCompressionBounds
)

if ($CenterMaterialSlab -and ($AdvanceMaterialTarget -or $DeferFrozenFloor)) {throw 'Полоса цели проверяется отдельно от других поправок.'}

$sourceText=$Source.Replace("`r`n","`n")
function Edit-Method([string]$Name,[scriptblock]$Edit) {
    $pattern='(?ms)^(Friend|Private) (Function|Sub) '+$Name+'\(.*?^End \2(?=\n|\z)'
    $matches=[regex]::Matches($sourceText,$pattern)
    if ($matches.Count -ne 1) {throw "Ожидался один метод $Name."}
    $body=$matches[0].Value
    $sourceText.Replace($body,(& $Edit $body))
}

function Replace-Site([string]$Body,[string]$Anchor,[string]$Replacement) {
    if ($Body.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Ожидалась одна точка измерения. $Anchor"
    }
    $Body.Replace($Anchor,$Replacement.Replace("`r`n","`n"))
}

if ($Module -eq 'CCoupledMinimaxStep') {
    if (!$ReuseMaterialBounds -and !$ReuseCompressionBounds) {throw 'Нужен опыт повторного решения при сужении границ.'}
    $sourceText+="`n`n"+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'MaterialBoundsReuse.txt'))
} elseif ($Module -eq 'CCoupledNewtonSolver') {
    $sourceText=Edit-Method 'TryPrepareMaterialAdjoint' {
        param($body)
        $body=Replace-Site $body 'ByRef objective As Double) As Boolean' @'
ByRef objective As Double, _
        ByRef testFloor As Double) As Boolean
'@
        $anchor='    If Not adjoint.Solve(dual, weights, size) Then Exit Function'
        $body=Replace-Site $body $anchor ($anchor+"`n"+@'
    testFloor = 0#
    For i = 1 To size: testFloor = testFloor + absolute * Abs(weights(i)): Next i
'@)
        if ($AdvanceMaterialTarget) {
            $body=Replace-Site $body 'ByRef testFloor As Double) As Boolean' @'
ByRef testFloor As Double, ByVal testDrive As Double, ByVal testAim As Double, _
        ByVal testLimit As Double, ByVal testRemainderDerivative As Double) As Boolean
'@
            $old='        planes(j, row) = control: planes(j, row + 1) = -control'+"`n"+'    Next j'
            $body=Replace-Site $body $old @'
        planes(j, row) = control: planes(j, row + 1) = -control
        weighted(j, 1) = -testRemainderDerivative * control / (mReferenceModulus * cap * total)
    Next j
    bounds(row) = GeomMax(0#, (testLimit - testDrive) * mReferenceModulus)
    bounds(row + 1) = GeomMax(0#, (testDrive - testAim) * mReferenceModulus + absolute)
'@
        }
        if ($CenterMaterialSlab) {
            $body=Replace-Site $body 'ByRef testFloor As Double) As Boolean' @'
ByRef testFloor As Double, ByVal testDrive As Double, ByVal testAim As Double, ByVal testLimit As Double) As Boolean
'@
            $old='        planes(j, row) = control: planes(j, row + 1) = -control'+"`n"+'    Next j'
            $body=Replace-Site $body $old @'
        planes(j, row) = control: planes(j, row + 1) = -control
    Next j
    ' Нулевая поправка допустима в полосе уже действующего нелинейного контроля.
    ' Границы пересчитываются от текущей координаты, сохраняя центр исходной пробы.
    bounds(row) = GeomMax(0#, GeomMin(absolute + (testAim - testDrive) * mReferenceModulus, _
        (testLimit - testDrive) * mReferenceModulus))
    bounds(row + 1) = GeomMax(0#, absolute + (testDrive - testAim) * mReferenceModulus)
'@
        }
        $body
    }
    if ($ReuseMaterialBounds) {
        $sourceText=Edit-Method 'TryMaterialAdjointDirection' {
            param($body)
            $body=Replace-Site $body 'ByVal objective As Double) As Boolean' @'
ByVal objective As Double, _
        ByVal testOptimizer As CCoupledMinimaxStep, ByRef testPlanes() As Double, ByRef testBounds() As Double, _
        ByRef testReady As Boolean, ByRef testRadius As Double) As Boolean
'@
            $body=Replace-Site $body 'Dim optimizer As New CCoupledMinimaxStep, origin' 'Dim origin'
            $site='    Dim activePlanes() As Double, activeBounds() As Double'+"`n"+
                '    CopyReachablePrincipalPlanes planes, bounds, normals, margins, speeds, signCount, radius, activePlanes, activeBounds'+"`n"+
                '    If Not optimizer.TryMinimizeConstrained(weighted, origin, widths, activePlanes, activeBounds, UBound(activeBounds), delta, prediction) Then Exit Function'
            Replace-Site $body $site @'
    Dim testStarted As Double, testAt As Double, testElapsed As Double, testTried As Boolean, testSuccess As Boolean
    Dim testReused As Boolean, testChannel As Long, testPivots As Long, testCount As Long
    testStarted = mWallBudget.ElapsedSeconds
    If testReady And radius <= testRadius Then
        ' При сужении области ранее добавленные знаковые плоскости остаются действительными.
        ' Отсутствующие плоскости были недостижимы при большем радиусе.
        testTried = True
        testSuccess = testOptimizer.TestShrinkConstrainedBounds(weighted, origin, widths, testPlanes, testBounds, _
            delta, prediction, UBound(testBounds))
        testReused = testSuccess
    End If
    testAt = mWallBudget.ElapsedSeconds
    If Not testSuccess And Not WallTimeExpired Then
        CopyReachablePrincipalPlanes planes, bounds, normals, margins, speeds, signCount, radius, testPlanes, testBounds
        testSuccess = testOptimizer.TryMinimizeConstrained(weighted, origin, widths, testPlanes, testBounds, UBound(testBounds), delta, prediction)
    End If
    testElapsed = mWallBudget.ElapsedSeconds
    testReady = testSuccess: testRadius = radius
    If testSuccess Then testPivots = testOptimizer.PivotCount: testCount = UBound(testBounds)
    testChannel = FreeFile
    Open ThisWorkbook.Path & "\TestMaterialBoundReuse.csv" For Append As #testChannel
    Write #testChannel, mAcceptedRevision, radius, Abs(CLng(testTried)), Abs(CLng(testReused)), _
        Abs(CLng(testSuccess)), testCount, testPivots, testStarted, testAt, testElapsed
    Close #testChannel
    If Not testSuccess Or WallTimeExpired Then Exit Function
'@
        }
    }
} else {
    $sourceText=Edit-Method 'TryRefineMaterialAdjoint' {
        param($body)
        $body=Replace-Site $body '    Dim proposed As Boolean' @'
    Dim proposed As Boolean
    Dim testFloor As Double, testCap As Double, testStart As Double, testLP As Double, testLinear As Double
    Dim testLower As Double, testSpan As Double, testChannel As Long, testFirst As Double
'@
        $site='        If changed Then'+"`n"+'            If Not mSolver.TryPrepareMaterialAdjoint'
        $body=Replace-Site $body $site ('        testStart = mBudget.ElapsedSeconds: testFirst = initial'+"`n"+$site)
        $body=Replace-Site $body 'current, prior, remainderSlope, objective) Then Exit Function' 'current, prior, remainderSlope, objective, testFloor) Then Exit Function'
        $body=Replace-Site $body '            If Not mSolver.TryPrepareAdjointPrincipalPlanes(stepLength, normals, margins, speeds, signCount) Then Exit Function' @'
        End If
        testSpan = 12# * radius
        testCap = mPolicy.MaterialTolerance(current + testSpan, current + testSpan, verifiedDesignLoad:=True)
        testLower = testFloor + remainderSlope * GeomMax(0#, Abs(current - prior) - testSpan)
        ' Оценка относится к текущим сопряжённым весам и линейной целевой деформации.
        ' Приёмка по ней запрещена. После следующего поля веса вычисляются заново.
        If TEST_DEFER And current - testSpan > 1# And testLower > testCap Then
            testChannel = FreeFile
            Open ThisWorkbook.Path & "\TestMaterialCertificate.csv" For Append As #testChannel
            Write #testChannel, mFields.Count, attempt, current, radius, testFloor, testLower, testCap, _
                testFirst, initial, 0, 0, testStart, mBudget.ElapsedSeconds, mBudget.ElapsedSeconds, mBudget.ElapsedSeconds, 1
            Close #testChannel
            Exit Function
        End If
        If changed Then
            If Not mSolver.TryPrepareAdjointPrincipalPlanes(stepLength, normals, margins, speeds, signCount) Then Exit Function
'@
        $body=$body.Replace('TEST_DEFER',$(if($DeferFrozenFloor){'True'}else{'False'}))
        if ($AdvanceMaterialTarget) {
            if ($DeferFrozenFloor) {throw 'Нижняя оценка при фиксированной деформации неприменима к переменной материальной цели.'}
            $body=Replace-Site $body '    Dim testLower As Double, testSpan As Double, testChannel As Long, testFirst As Double' @'
    Dim testLower As Double, testSpan As Double, testChannel As Long, testFirst As Double
    Dim testDrive As Double, testLimit As Double, testAdvanceDerivative As Double
'@
            $site='        If changed Then'+"`n"+'            If Not mSolver.TryPrepareMaterialAdjoint'
            $body=Replace-Site $body $site @'
        If changed Then
            testLimit = material.LimitValue: testDrive = material.ValueAt(best)
            targetUse = testDrive / testLimit
            If targetUse <= referenceUse Or targetUse > 1# Then Exit Function
            remainderSlope = (1# - targetUse) / (targetUse - referenceUse)
            ' Производная оставшегося участка по деформации при данном множителе.
            ' Изменение модуля множителя по-прежнему описывают два линейных неравенства.
            testAdvanceDerivative = (1# - referenceUse) * Abs(current - prior) / (testLimit * (targetUse - referenceUse) ^ 2)
            If Not mSolver.TryPrepareMaterialAdjoint
'@
            $body=Replace-Site $body 'current, prior, remainderSlope, objective, testFloor) Then Exit Function' @'
current, prior, remainderSlope, objective, testFloor, testDrive, aim, testLimit, testAdvanceDerivative) Then Exit Function
'@
            $body=Replace-Site $body '                If Abs(value - aim) > strainTolerance Then GoTo Shorter' @'
                If value < aim - strainTolerance Or value > testLimit Then GoTo Shorter
'@
        }
        if ($CenterMaterialSlab) {
            $body=Replace-Site $body 'current, prior, remainderSlope, objective, testFloor) Then Exit Function' @'
current, prior, remainderSlope, objective, testFloor, material.ValueAt(best), aim, material.LimitValue) Then Exit Function
'@
        }
        $anchor='        proposed = mSolver.TryMaterialAdjointDirection(weighted, planes, bounds, widths, stepLength, radius, motion, normals, margins, speeds, signCount, objective)'
        $body=Replace-Site $body $anchor ('        testLinear = mBudget.ElapsedSeconds'+"`n"+$anchor+"`n"+
            '        testLP = mBudget.ElapsedSeconds')
        if ($ReuseMaterialBounds) {
            $body=Replace-Site $body '    Dim proposed As Boolean' @'
    Dim proposed As Boolean
    Dim testOptimizer As New CCoupledMinimaxStep, testPlanes() As Double, testBounds() As Double
    Dim testReady As Boolean, testRadius As Double
'@
            $guard='            If Not mSolver.TryPrepareAdjointPrincipalPlanes(stepLength, normals, margins, speeds, signCount) Then Exit Function'
            $body=Replace-Site $body $guard ($guard+"`n"+'            testReady = False')
            $body=Replace-Site $body $anchor ($anchor.TrimEnd(')')+', _'+"`n"+
                '            testOptimizer, testPlanes, testBounds, testReady, testRadius)')
        }
        $site='        If changed Then'+"`n"+'            If initial <= mPolicy.MaterialTolerance'
        Replace-Site $body $site (@'
        testChannel = FreeFile
        Open ThisWorkbook.Path & "\TestMaterialCertificate.csv" For Append As #testChannel
        Write #testChannel, mFields.Count, attempt, current, radius, testFloor, testLower, testCap, _
            testFirst, initial, Abs(CLng(proposed)), Abs(CLng(changed)), testStart, testLinear, testLP, mBudget.ElapsedSeconds, 0
        Close #testChannel
'@+"`n"+$site)
    }
    if ($ReplayPhase) {
        $sourceText=Edit-Method 'Follow' {
            param($body)
            $body=Replace-Site $body '    CopyInitial fields, trace' "    TestLoadCondensedPrefix fields, trace`n    CopyInitial fields, trace"
            $flag="    mSolver.UseJointSpectralTangent`n    mPhaseAfterCompression = True"
            if ($ResumeWidePhase) { $flag+="`n    mTestPostPeakEasy = 2" }
            Replace-Site $body '    mSolver.UseJointSpectralTangent' $flag
        }
        $sourceText+="`n`n"+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'CondensedPrefix.txt'))
    }
    $writerSource=[IO.File]::ReadAllText((Join-Path $PSScriptRoot '../Prepare-CoupledBranchTrace.ps1'))
    $writer=[regex]::Match($writerSource,'(?ms)^Private Sub TestWriteAcceptedBranch\(.*?^End Sub(?=\r?\n)').Value
    if (!$writer) {throw 'Нет общей записи принятой ветви.'}
    $sourceText=Edit-Method 'StopUnfinished' {
        param($body)
        $body.Replace("`nEnd Sub","`n    TestWriteAcceptedBranch mFields, mTrace`nEnd Sub")
    }
    $sourceText=Edit-Method 'FinishMaterialEnd' {
        param($body)
        Replace-Site $body '    FinishMaterialEnd = True' "    TestWriteAcceptedBranch mFields, mTrace`n    FinishMaterialEnd = True"
    }
    $sourceText=Edit-Method 'FinishPathOrigin' {
        param($body)
        Replace-Site $body '    FinishPathOrigin = True' "    TestWriteAcceptedBranch mFields, mTrace`n    FinishPathOrigin = True"
    }
    $sourceText+="`n`n' -------------------- ДЛЯ ТЕСТОВ --------------------`n"+$writer
}
$sourceText
