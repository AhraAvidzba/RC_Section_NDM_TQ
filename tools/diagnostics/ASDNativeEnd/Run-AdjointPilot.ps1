# ДЛЯ ТЕСТОВ. Записывает ход выбранного поиска из частной копии на D.
param([Parameter(Mandatory)][string]$Destination,
      [switch]$Replay,
      [switch]$ReuseResidual,
      [switch]$ExtendPlanes,
      [switch]$SelectiveRestart,
      [switch]$ReserveBasis,
      [switch]$GuardAdjointSigns,
      [switch]$ProfileFieldSearch,
      [switch]$ReuseAffineOrigin,
      [switch]$CheckAffineOrigin,
      [switch]$ReusePhaseWidth,
      [switch]$TraceGuidedHybrid,
      [switch]$ReuseGuidedJacobian,
      [switch]$GateGuidedContraction,
      [switch]$SlidingGuidedContraction,
      [switch]$ReuseForceResidual,
      [switch]$CheckForceResidual,
      [switch]$CompactBranchProbe,
      [switch]$CheckCompactBranchProbe,
      [switch]$FieldDifferenceTangent,
      [switch]$TraceSpectralTangent,
      [string]$CondensedWitness,
      [string]$CondensedPrefix,
      [string]$OutgoingPrefix,
      [string]$MaterialEndPrefix,
      [switch]$MaterialEndGuard,
      [switch]$PrincipalConeScreen,
      [switch]$CheckPrincipalConeScreen,
      [ValidateRange(0,10000)][int]$CondensedProbePoint,
      [switch]$CondensedSearch,
      [switch]$CachePeakSupportHistory,
      [ValidateSet('Circle','PointedSection','Rectangle','HollowRectangle','CompositeRectangles')][string]$Geometry,
      [ValidateRange(1,63)][int]$Mask,
      [ValidateSet('full','peak','both')][string]$Mode = 'full')
$ErrorActionPreference = 'Stop'
if (($ReserveBasis -and $SelectiveRestart) -or (($ReserveBasis -or $SelectiveRestart) -and !$ExtendPlanes)) {
    throw 'Для выбора способа перезапуска требуется ExtendPlanes и один вариант перезапуска.'
}
if ($CheckAffineOrigin -and !$ReuseAffineOrigin) {throw 'Для прямой сверки требуется ReuseAffineOrigin.'}
if ($ReuseGuidedJacobian -and !$TraceGuidedHybrid) {throw 'Для измерения повторного использования нужна отметка TraceGuidedHybrid.'}
if ($GateGuidedContraction -and !$TraceGuidedHybrid) {throw 'Для измерения сокращения проб нужна отметка TraceGuidedHybrid.'}
if ($SlidingGuidedContraction -and !$GateGuidedContraction) {throw 'Скользящее окно проверяется на включённом контроле убывания.'}
if ($CheckForceResidual -and !$ReuseForceResidual) {throw 'Для сверки остатка требуется его повторное использование.'}
if ($CheckCompactBranchProbe -and !$CompactBranchProbe) {throw 'Для сверки проб требуется сокращённая сборка.'}
if ($CondensedWitness -and ($Replay -or $Mode -ne 'peak')) {throw 'Готовое плечо проверяется в холодном быстром поиске.'}
if ($CondensedPrefix -and ($Replay -or $CondensedWitness -or $Mode -ne 'peak')) {throw 'Выберите один записанный префикс для быстрой проверки.'}
if ($OutgoingPrefix -and ($Replay -or $CondensedWitness -or $CondensedPrefix -or $CondensedProbePoint -or $CondensedSearch -or $Mode -ne 'full')) {
    throw 'Сравнение прогнозов использует одну записанную историю полного расчёта.'
}
if ($MaterialEndPrefix -and ($Replay -or $CondensedWitness -or $CondensedPrefix -or $OutgoingPrefix -or
    $CondensedProbePoint -or $CondensedSearch -or $Mode -ne 'full' -or !$GuardAdjointSigns)) {
    throw 'Сравнение материальных уточнений требует одну записанную историю и контроль знаков.'
}
if ($MaterialEndGuard -and !$MaterialEndPrefix) {throw 'Ограниченная проба требует записанную историю.'}
if ($CheckPrincipalConeScreen -and !$PrincipalConeScreen) {throw 'Сверка знаков требует предварительный отсев.'}
if ($CondensedProbePoint -and ($CondensedProbePoint -lt 3 -or $Replay -or $CondensedWitness -or $CondensedPrefix -or $Mode -ne 'peak')) {
    throw 'Номер пробной точки задаётся для отдельного холодного быстрого поиска.'
}
if ($CondensedSearch -and ($Replay -or $CondensedWitness -or $CondensedPrefix -or $CondensedProbePoint -or $Mode -ne 'peak')) {
    throw 'Автоматическое уточнение проверяется без готового поля и номера точки.'
}
if ($CachePeakSupportHistory -and !$CondensedWitness -and !$CondensedProbePoint -and !$CondensedSearch) {throw 'Окно снимков проверяется в холодном поиске спада.'}
$root = (Resolve-Path -LiteralPath 'D:\CodexScratch\RC_Section_NDM_TQ\ASDStandard035Steel025_20261217').Path
$target = [IO.Path]::GetFullPath($Destination)
if ([IO.Path]::GetDirectoryName($target) -ine $root -or (Test-Path -LiteralPath $target)) {throw 'Нужна новая отдельная папка серии.'}
$source = Join-Path $root 'HollowIncomingMaterialPeakPilot20261218'
$original = Join-Path $source 'docs/regression/Test.xlsm'
$production = 'workbook/output/RC_Section_NDM.xlsm'
$proof = Get-Content -LiteralPath (Join-Path $source 'docs/regression/CodeUpdate.json') -Raw | ConvertFrom-Json
$sentinel = Join-Path (Join-Path $root 'HollowAdaptiveTrialTolerance20261218') $production
if (!$proof.Compiled -or $proof.ProductionChanged -or (Get-FileHash -LiteralPath $original).Hash -cne $proof.WorkbookSHA256 -or
    (Get-FileHash -LiteralPath $sentinel).Hash -cne $proof.ProductionSHA256) {throw 'Нарушена контрольная сумма исходной книги.'}
function Replace-SingleFragment([string]$text, [string]$before, [string]$after) {
    if ($text.Split([string[]]@($before),[StringSplitOptions]::None).Length -ne 2) {throw "Нет уникальной замены $before"}
    return $text.Replace($before,$after)
}
$modules = @('CCoupledLoadContinuation','CCoupledSectionAnalysis','CCoupledFieldContinuation','CCoupledNewtonSolver')
$utf8 = [Text.UTF8Encoding]::new($true)
$sources = @{}
foreach ($module in $modules) {
    $sources[$module] = [IO.File]::ReadAllText((Resolve-Path -LiteralPath "src/Solver/$module.cls").Path)
}
# Читаем исходники контрольной сборки J из проверенного архива. В холодном режиме численные поля не читаются.
Add-Type -AssemblyName System.IO.Compression.FileSystem
$fixture=(Resolve-Path -LiteralPath 'tests/fixtures/CoupledStandardNativeCone20261218.zip').Path
if ((Get-FileHash -LiteralPath $fixture).Hash -ine '428b36e73ff2c1fed694306ec21f892a413b088ac5ecbfa4120c61c7dc6a34f9'){throw 'Изменён исходный архив J.'}
function Read-FixtureText([string]$name) {
    $stream=[IO.StreamReader]::new($archive.GetEntry("Checks/Native/$name").Open())
    try {return $stream.ReadToEnd()} finally {$stream.Dispose()}
}
$archive=[IO.Compression.ZipFile]::OpenRead($fixture)
try {
    $extra=Read-FixtureText 'Trace-ASDRateEvents20261218.txt'
    $driver=Read-FixtureText 'Test-NativeConeContinuationJ20261218.txt'
    $newton=Read-FixtureText 'Test-NativeConeNewtonJ20261218.txt'
} finally {$archive.Dispose()}
# Стенд вкладывает в ошибку стадию коррекции. Исключению таймера нужно сохранить исходный
# источник, иначе обработчик полевой ветви его пропустит и снаружи останется только силовая часть.
$site='    Dim number As Long, problem As String'
$newton=Replace-SingleFragment $newton $site ($site+', budgetSource As String'+[Environment]::NewLine+'    budgetSource = Err.Source')
$site='    Err.Raise number, "TestConeStep/" & reason, problem'
$preserve=@'
    If number = vbObjectError + 1874 And budgetSource = "CCoupledWallBudget" Then
        channel = FreeFile
        Open ThisWorkbook.Path & "\TestClock.tsv" For Append As #channel
        Print #channel, last & vbTab & prior & vbTab & reason & vbTab & budgetSource & vbTab & number
        Close #channel
        Err.Raise number, budgetSource, problem
    End If
'@
$newton=Replace-SingleFragment $newton $site ($preserve+[Environment]::NewLine+$site)
if ($ExtendPlanes) {
    $module='CCoupledMinimaxStep'
    $modules+=$module
    $sources[$module]=[IO.File]::ReadAllText((Resolve-Path -LiteralPath "src/Solver/$module.cls").Path)+[Environment]::NewLine+
        [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ExtendPlanes.txt'))
    if ($SelectiveRestart) {
        $site='    If mHasPausedTrial Or mVariables <> UBound(widths) + 1 Or added <= 0 Or oldRows <= original Then Exit Function'
        $restart=@'
    ' Когда новых ограничений больше, чем подвижных координат, начинаем с исходного базиса.
    ' Правило влияет только на стоимость решения. Проверки прямой и двойственной задач общие.
    If added > UBound(widths) Then dualSteps = -1: Exit Function
'@
        $sources[$module]=Replace-SingleFragment $sources[$module] $site ($site+[Environment]::NewLine+$restart)
    }
    $site='                measuredOK = optimizer.TryMinimizeConstrained(matrix, residual, trust, planes, bounds, count, delta, predicted)'
    $continuation=@'
                Dim dualSteps As Long, dualOK As Boolean, timeSolve As Double
                measuredOK = optimizer.TestExtendPlanes(matrix, residual, trust, planes, bounds, count, delta, predicted, dualSteps, dualOK)
                timeSolve = Timer - phaseTime
                channel = FreeFile
                Open ThisWorkbook.Path & "\TestDual.tsv" For Append As #channel
                Print #channel, last & vbTab & width & vbTab & iterations & vbTab & pass & vbTab & count & vbTab & _
                    CLng(dualOK) & vbTab & dualSteps & vbTab & optimizer.PivotCount & vbTab & CLng(measuredOK) & vbTab & predicted & vbTab & timeSolve
                Close #channel
                If measuredOK Then
                    channel = FreeFile
                    Open ThisWorkbook.Path & "\TestDual.bin" For Binary As #channel
                    Seek #channel, LOF(channel) + 1
                    Put #channel, , CLng(UBound(trust)): Put #channel, , CLng(UBound(residual)): Put #channel, , count
                    Put #channel, , CLng(UBound(bounds))
                    Put #channel, , matrix: Put #channel, , residual: Put #channel, , trust
                    Put #channel, , planes: Put #channel, , bounds: Put #channel, , delta: Put #channel, , predicted
                    Close #channel
                End If
'@
    $newton=Replace-SingleFragment $newton $site $continuation
    if ($ReserveBasis) {
        $site='    Dim basis As New CCoupledMinimaxBasis, optimizer As New CCoupledMinimaxStep, radius As Double, delta() As Double'
        $newton=Replace-SingleFragment $newton $site ($site+[Environment]::NewLine+'    Dim reserve As New CCoupledMinimaxStep, savedBasis As CCoupledMinimaxStep')
        $site='                measuredOK = optimizer.TestExtendPlanes(matrix, residual, trust, planes, bounds, count, delta, predicted, dualSteps, dualOK)'
        $withReserve=@'
                measuredOK = optimizer.TestExtendWithReserve(reserve, matrix, residual, trust, planes, bounds, count, delta, predicted, dualSteps, dualOK)
                If measuredOK And dualSteps = -1 Then
                    Set savedBasis = optimizer
                    Set optimizer = reserve
                    Set reserve = savedBasis
                    Set savedBasis = Nothing
                End If
'@
        $newton=Replace-SingleFragment $newton $site $withReserve
    }
}
if ($PrincipalConeScreen) {
    $newton=& (Join-Path $PSScriptRoot 'Add-PrincipalConeScreen.ps1') -Source $newton -Check:$CheckPrincipalConeScreen
}
$trial=$sources.CCoupledFieldContinuation
$start=@"
    If mTestConeMode Then
        If TestAdvanceCone(factor) Then AdvanceField = True: Exit Function
        mTestConeMode = False: mTestUseFaces = False
    End If
    If TryAdvanceToPathOrigin(factor) Then AdvanceField = True: Exit Function
"@
$trial=Replace-SingleFragment $trial '    If TryAdvanceToPathOrigin(factor) Then AdvanceField = True: Exit Function' $start
$trial=Replace-SingleFragment $trial 'Private mVariableStart As Long' ("Private mTestConeMode As Boolean, mTestUseFaces As Boolean"+[Environment]::NewLine+"Private mVariableStart As Long")
$site='                    If material Is Nothing And mDesignIndex > 0 And previousFraction = 1# And factor = mPeak And _'
$body=@"
                    If material Is Nothing And previousFraction = 1# And found < factor - mPolicy.PeakTolerance(factor) And use < bandFloor Then
                        If TestAbruptTurn(field, moved, h) Then
                            If TestAdvanceCone(factor) Then AdvanceField = True: Exit Function
                            If mBudget.IsExpired Then Exit Function
                            If Not mSolver.TryRestoreControlledTrial(mOffset, mDirection, phase, desiredCoordinate, found, field, mAbsolute, mRelative) Then GoTo RejectTrial
                        End If
                    End If
"@
$trial=Replace-SingleFragment $trial $site ($body+[Environment]::NewLine+$site)
$trial=Replace-SingleFragment $trial '        If Not mDesignBranch Is Nothing Then' ('        TestWriteAcceptedBranch mFields, mTrace'+[Environment]::NewLine+'        If Not mDesignBranch Is Nothing Then')
$old='                        If Not done Then done = TryRefineMaterialEvent(material, phase, target, factor, trial, nextFactor)'
$new='                        If Not done Then done = TestRefineAdjoint(material, phase, target, anchor, previous, factor, last, width, trial, nextFactor)'
$driver=Replace-SingleFragment $driver $old $new
if ($ReuseResidual) {
    # На поле после удачной коррекции оценка уже вычислена. Полная проверка поля при выходе сохраняется.
    $site='        If Not sameOrigin Then x = trial: score = nextScore'
    $reuse=@'
        If Not sameOrigin Then
            x = trial: score = nextScore
            If score <= 1# And iterations < 36 Then
                ' Оценка включает все механические строки и дополнительные условия.
                ' Если она целиком помещается в новый допуск, повторная касательная не нужна.
                proposed = mHybridSeed(size) + x(size) * mHybridScales(size)
                SetControlledLoad proposed, load
                actualTolerance = EquilibriumTolerance(absolute, relative)
                If score * tolerance <= actualTolerance Then
                    channel = FreeFile
                    Open ThisWorkbook.Path & "\TestReuse.tsv" For Append As #channel
                    Print #channel, last & vbTab & proposed & vbTab & score & vbTab & tolerance & vbTab & actualTolerance & vbTab & iterations
                    Close #channel
                    Exit For
                End If
            End If
        End If
'@
    $newton=Replace-SingleFragment $newton $site $reuse
}
if ($Replay) {
    if ($Geometry -ne 'PointedSection' -or $Mask -ne 59 -or $Mode -ne 'full'){throw 'История J относится только к своему испытанию.'}
    $site='    mLastTrialAboveMaximum = False'
    $trial=Replace-SingleFragment $trial $site ($site+[Environment]::NewLine+'    If mDesignIndex > 0 Then AdvanceField = TestLoadPrefix(factor): Exit Function')
    $driver+=[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ReplayPrefix.txt'))
}
if ($ProfileFieldSearch) {
    $trial=& (Join-Path $PSScriptRoot 'Add-FieldCostProfile.ps1') -Source $trial
}
if ($ReusePhaseWidth) {
    $trial=& (Join-Path $PSScriptRoot 'Add-PreviousPhaseWidth.ps1') -Source $trial
}
$adjointDriver=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'AdjointContinuation.txt'))
$adjointNewton=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'AdjointNewton.txt'))
if ($GuardAdjointSigns) {
    $site='    Dim remaining As Double, part As Double, advanced As Double, last As Double, distance As Double, value As Double'
    $adjointDriver=Replace-SingleFragment $adjointDriver $site ($site+[Environment]::NewLine+
        '    Dim normals() As Double, margins() As Double, speeds() As Double, signCount As Long, activeSigns As Long')
    $site='            If Not mSolver.TestPrepareAdjoint(stepLength, mAbsolute, mRelative, weighted, planes, bounds, widths, strainTolerance) Then Exit Function'
    $adjointDriver=Replace-SingleFragment $adjointDriver $site ($site+[Environment]::NewLine+
        '            If Not mSolver.TestPrepareAdjointSigns(stepLength, normals, margins, speeds, signCount) Then Exit Function')
    $site='radius, motion, pivots, prediction)'
    $adjointDriver=Replace-SingleFragment $adjointDriver $site 'radius, motion, pivots, prediction, normals, margins, speeds, signCount, activeSigns)'
    $site='current & vbTab & elapsed & vbTab & (mBudget.ElapsedSeconds - start)'
    $adjointDriver=Replace-SingleFragment $adjointDriver $site ($site+' & vbTab & activeSigns')
    $site='        ByRef pivots As Long, ByRef prediction As Double) As Boolean'
    $signature=@'
        ByRef pivots As Long, ByRef prediction As Double, ByRef normals() As Double, ByRef margins() As Double, _
        ByRef speeds() As Double, ByVal signCount As Long, ByRef activeSigns As Long) As Boolean
'@
    $adjointNewton=Replace-SingleFragment $adjointNewton $site $signature
    $site='    solved = optimizer.TryMinimizeConstrained(weighted, origin, widths, planes, bounds, UBound(bounds), delta, prediction)'
    $solve=@'
    Dim activePlanes() As Double, activeBounds() As Double
    activeSigns = TestAdjointSignPlanes(planes, bounds, normals, margins, speeds, signCount, radius, activePlanes, activeBounds)
    solved = optimizer.TryMinimizeConstrained(weighted, origin, widths, activePlanes, activeBounds, UBound(activeBounds), delta, prediction)
'@
    $adjointNewton=Replace-SingleFragment $adjointNewton $site $solve
    $adjointNewton+=[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'AdjointPrincipalPlanes.txt'))
}
$sources.CCoupledFieldContinuation=$trial+[Environment]::NewLine+$extra+[Environment]::NewLine+$driver+[Environment]::NewLine+$adjointDriver
$sources.CCoupledNewtonSolver+=[Environment]::NewLine+$newton+[Environment]::NewLine+$adjointNewton
if ($ReuseAffineOrigin) {
    $site='    Dim affine() As Double, affineScales() As Double, affineMatrix() As Double, affineQr As New CCoupledHybridFactorization'
    $old='    If Not system.TryEvaluate(seedCoordinates, True, residual, matrix) Then GoTo RestoreContext'
    $before=$sources.CCoupledNewtonSolver.Replace("`r`n","`n")
    $refresh=@'
    Dim reusedOrigin As Boolean, reuseChannel As Long, reuseStart As Double, reuseSeconds As Double, checkSeconds As Double
    If WallTimeExpired Then GoTo RestoreContext
    reuseStart = Timer
    If mScalarControl Is Nothing And mArcLoadProjection = 0# And mSpatialArcRadius = 0# And origin(size) = 0# Then
        TestRefreshAffineLoadColumn equations, forces, matrix, forceTolerance
        reusedOrigin = True
    End If
    reuseSeconds = PerformanceElapsedSeconds(reuseStart)
    If Not reusedOrigin Then
        If Not system.TryEvaluate(seedCoordinates, True, residual, matrix) Then GoTo RestoreContext
    End If
'@
    if ($CheckAffineOrigin) {
        $check=@'
    If reusedOrigin Then
        Dim expectedResidual() As Double, expectedMatrix() As Double
        reuseStart = Timer
        If Not system.TryEvaluate(seedCoordinates, True, expectedResidual, expectedMatrix) Then GoTo RestoreContext
        checkSeconds = PerformanceElapsedSeconds(reuseStart)
        For i = 1 To rows
            If residual(i) <> expectedResidual(i) Then Err.Raise 5, "TestAffineOrigin", "Изменилась невязка."
            For j = 1 To columns
                If matrix(j, i) <> expectedMatrix(j, i) Then Err.Raise 5, "TestAffineOrigin", "Изменилась проекция касательной."
            Next j
        Next i
    End If
'@
        $refresh+=[Environment]::NewLine+$check
    }
    $measurement=@'
    reuseChannel = FreeFile
    Open ThisWorkbook.Path & "\TestAffineOrigin.tsv" For Append As #reuseChannel
    Print #reuseChannel, mAcceptedRevision & vbTab & acceptedLambda & vbTab & strainStep & vbTab & _
        CLng(reusedOrigin) & vbTab & reuseSeconds & vbTab & checkSeconds
    Close #reuseChannel
'@
    $refresh+=[Environment]::NewLine+$measurement
    $sources.CCoupledNewtonSolver=Replace-SingleFragment $before ($old+"`n"+$site) ($refresh+"`n"+$site)
    $sources.CCoupledNewtonSolver+=[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'RefreshAffineLoadColumn.txt'))
}
if ($TraceGuidedHybrid) {
    $module='CCoupledHybridSolver'
    $modules+=$module
    $hybrid=[IO.File]::ReadAllText((Resolve-Path -LiteralPath "src/Solver/$module.cls").Path)
    $instrumented=& (Join-Path $PSScriptRoot 'Add-GuidedHybridTrace.ps1') -Hybrid $hybrid -Newton $sources.CCoupledNewtonSolver -ReuseExact:$ReuseGuidedJacobian -UseContractionGate:$GateGuidedContraction -UseSlidingGate:$SlidingGuidedContraction
    $sources[$module]=$instrumented.Hybrid
    $sources.CCoupledNewtonSolver=$instrumented.Newton
}
if ($ReuseForceResidual) {
    $sources.CCoupledNewtonSolver=& (Join-Path $PSScriptRoot 'Add-ForceResidualCache.ps1') -Newton $sources.CCoupledNewtonSolver -Verify:$CheckForceResidual
}
if ($CompactBranchProbe) {
    $module='CCoupledConcreteResponse'
    $modules+=$module
    $concrete=[IO.File]::ReadAllText((Resolve-Path -LiteralPath "src/Materials/$module.cls").Path)
    $instrumented=& (Join-Path $PSScriptRoot 'Add-CompactBranchProbe.ps1') -Concrete $concrete -Newton $sources.CCoupledNewtonSolver -Verify:$CheckCompactBranchProbe
    $sources[$module]=$instrumented.Concrete
    $sources.CCoupledNewtonSolver=$instrumented.Newton
}
if ($FieldDifferenceTangent) {
    $module='CCoupledFieldContinuation'
    $fieldCode=$sources[$module]
    $line='    mSolver.UseJointSpectralTangent'
    if ($fieldCode.Split([string[]]@($line),[StringSplitOptions]::None).Length -ne 3) {
        throw 'Ожидались два входа полевого продолжения.'
    }
    $sources[$module]=$fieldCode.Replace($line,$line+' 0')
    $module='CCoupledNewtonSolver'
    $newton=$sources[$module].Replace("`r`n","`n")
    $site='Friend Sub UseJointSpectralTangent(Optional ByVal stationMask As Long = 7)'
    $reset=@'
    If stationMask <> JointSpectralTangentMask Then
        ' При другом способе дифференцирования нельзя брать матрицу с прежнего способа даже на том же поле.
        mForceCount = 0: mForceNext = 0
    End If
'@
    $sources[$module]=Replace-SingleFragment $newton $site ($site+"`n"+$reset)
}
if ($TraceSpectralTangent) {
    $module='CCoupledConcreteResponse'
    if ($module -notin $modules) {
        $modules+=$module
        $sources[$module]=[IO.File]::ReadAllText((Resolve-Path -LiteralPath "src/Materials/$module.cls").Path)
    }
    $instrumented=& (Join-Path $PSScriptRoot 'Add-SpectralTangentTrace.ps1') -Concrete $sources[$module] -Newton $sources.CCoupledNewtonSolver
    $sources[$module]=$instrumented.Concrete
    $sources.CCoupledNewtonSolver=$instrumented.Newton
}
if ($CondensedWitness) {
    $module='CCoupledFieldPeakSearch'
    $modules+=$module
    $control=[IO.File]::ReadAllText((Resolve-Path -LiteralPath "src/Solver/$module.cls").Path)
    $site='Private mSupportPoint As Long, mSupportError As Double, mSupportLower As Double'
    $control=Replace-SingleFragment $control $site ($site+[Environment]::NewLine+
        'Private mTestCondensedCount As Long, mTestCondensedTried As Boolean')
    $site='        Dim tailActual() As Double'
    $control=Replace-SingleFragment $control $site ('        If TestCondensedDrop(branch, fields, trace, peak, top) Then Exit Do'+[Environment]::NewLine+$site)
    $sources[$module]=$control+[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'CondensedWitness.txt'))
}
if ($CachePeakSupportHistory) {
    $sources.CCoupledFieldContinuation=& (Join-Path $PSScriptRoot 'Add-PeakSupportHistory.ps1') -FieldCode $sources.CCoupledFieldContinuation
}
if ($CondensedPrefix -or $CondensedProbePoint -or $CondensedSearch) {
    $module='CCoupledFieldPeakSearch'
    $modules+=$module
    $control=[IO.File]::ReadAllText((Resolve-Path -LiteralPath "src/Solver/$module.cls").Path)
    $site='Option Explicit'
    $declaration='Private mTestCondensedModesDone As Boolean'+[Environment]::NewLine+"Private Const TestCondensedProbePoint As Long = $CondensedProbePoint"
    $probe=@'
        If Not mTestCondensedModesDone And (TestCondensedProbePoint = 0 Or fields.Count = TestCondensedProbePoint) Then
            mTestCondensedModesDone = True
            If TestCondensedAutoDrop(branch, fields, trace, peak, load, tailError) Then Exit Do
            If TestCondensedProbePoint = 0 Then Exit Function
        End If
'@
    if ($CondensedSearch) {
        $declaration=@'
Private mTestSupportPeak As Long, mTestSupportIndex As Long
Private mTestSupportFactor As Double, mTestSupportError As Double
'@
        $probe=@'
        If TestScheduleCondensation(branch, fields, trace, peak, top, estimate, load, tailError) Then
            If TestCondensedAutoDrop(branch, fields, trace, peak, load, tailError, _
                    mTestSupportIndex, mTestSupportFactor, mTestSupportError) Then Exit Do
        End If
'@
    }
    $control=Replace-SingleFragment $control $site ($site+[Environment]::NewLine+$declaration)
    $site='        If Not ReadAcceptedPoint(branch, fields, fields.Count, load, tailError, tailActual) Then Exit Function'
    $control=Replace-SingleFragment $control $site ($site+[Environment]::NewLine+$probe)
    $sources[$module]=$control+[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'CondensedAutoDrop.txt'))
    if ($CondensedSearch) {
        $sources[$module]+=[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ScheduleCondensedSearch.txt'))
    }
    $sources.CCoupledNewtonSolver+=[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'CondensedModes.txt'))
}
if ($CondensedPrefix -or $OutgoingPrefix -or $MaterialEndPrefix) {
    $site='    CopyInitial fields, trace'
    $hook='    TestLoadCondensedPrefix fields, trace'+[Environment]::NewLine+$site
    $sources.CCoupledFieldContinuation=Replace-SingleFragment $sources.CCoupledFieldContinuation $site $hook
    $sources.CCoupledFieldContinuation+=[Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'CondensedPrefix.txt'))
}
if ($OutgoingPrefix) {
    $site='    mSolver.UseJointSpectralTangent'
    $follow=$sources.CCoupledFieldContinuation.Replace("`r`n","`n")
    $entry=$site+"`n"+'    If FinishPathOrigin(factor) Then Exit Sub'
    $body=@'
    mSolver.UseJointSpectralTangent
    TestCompareOutgoingPredictions factor
    StopUnfinished mBudget.IsExpired, "Выполнены локальные пробы от сохранённой опоры."
    Exit Sub
    If FinishPathOrigin(factor) Then Exit Sub
'@
    $sources.CCoupledFieldContinuation=(Replace-SingleFragment $follow $entry $body)+[Environment]::NewLine+
        [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'OutgoingProbes.txt'))
}
if ($MaterialEndPrefix) {
    $follow=$sources.CCoupledFieldContinuation.Replace("`r`n","`n")
    $entry='    mSolver.UseJointSpectralTangent'+"`n"+'    If FinishPathOrigin(factor) Then Exit Sub'
    $body=@'
    mSolver.UseJointSpectralTangent
    mTestConeMode = True
    If Not TestAdvanceCone(factor) Then
        StopUnfinished mBudget.IsExpired, "Локальная проверка не подтвердила материальное ограничение."
    ElseIf Not FinishMaterialEnd Then
        StopUnfinished mBudget.IsExpired, "Локальная проверка не достигла материального ограничения."
    End If
    Exit Sub
    If FinishPathOrigin(factor) Then Exit Sub
'@
    $follow=Replace-SingleFragment $follow $entry $body
    $probe=if ($MaterialEndGuard) {5} else {2} # Обе пробы имеют одну ширину. Во второй действуют ограничения знаковых переходов.
    $follow=Replace-SingleFragment $follow '    For attempted = first To 6' "    For attempted = $probe To $probe"
    $begin='                        If Not done Then done = TestRefineAdjoint(material, phase, target, anchor, previous, factor, last, width, trial, nextFactor)'
    $end='                        If Not done Then done = TestCompareMaterialRefinements(material, phase, target, anchor, previous, factor, last, width, trial, nextFactor)'
    $follow=Replace-SingleFragment $follow $begin $end
    $sources.CCoupledFieldContinuation=$follow+[Environment]::NewLine+
        [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'MaterialEndProbes.txt'))
}
foreach ($directory in 'docs/regression','src','tests','tools/build_workbook','workbook/output','Temp') {
    [void](New-Item -ItemType Directory -Path (Join-Path $target $directory))
}
if ($Replay) {
    $archive=[IO.Compression.ZipFile]::OpenRead($fixture)
    try {
        $prefix=$archive.GetEntry('PointedNativeConeJ20261218/Cases/full-59-1/TestAcceptedBranch.bin')
        [IO.Compression.ZipFileExtensions]::ExtractToFile($prefix,(Join-Path $target 'docs/regression/Prefix.bin'))
    } finally {$archive.Dispose()}
}
if ($CondensedWitness) {
    $candidate=(Resolve-Path -LiteralPath $CondensedWitness).Path
    $copy=Join-Path $target 'docs/regression/CondensedWitness.bin'
    Copy-Item -LiteralPath $candidate -Destination $copy
    if ((Get-FileHash -LiteralPath $candidate).Hash -cne (Get-FileHash -LiteralPath $copy).Hash) {throw 'Копия уточнения повреждена.'}
}
if ($CondensedPrefix -or $OutgoingPrefix -or $MaterialEndPrefix) {
    $prefixPath=if ($MaterialEndPrefix) {$MaterialEndPrefix} elseif ($OutgoingPrefix) {$OutgoingPrefix} else {$CondensedPrefix}
    $candidate=(Resolve-Path -LiteralPath $prefixPath).Path
    $copy=Join-Path $target 'docs/regression/CondensedPrefix.bin'
    Copy-Item -LiteralPath $candidate -Destination $copy
    if ((Get-FileHash -LiteralPath $candidate).Hash -cne (Get-FileHash -LiteralPath $copy).Hash) {throw 'Копия префикса повреждена.'}
}
$book = Join-Path $target 'docs/regression/Test.xlsm'
Copy-Item -LiteralPath $original -Destination $book
Copy-Item -LiteralPath $sentinel -Destination (Join-Path $target $production)
foreach ($module in $modules) {[IO.File]::WriteAllText((Join-Path $target "src/$module.cls"),$sources[$module],$utf8)}
Get-ChildItem -LiteralPath (Join-Path $source 'tools/build_workbook') -File | Where-Object Extension -in '.ps1','.json' |
    ForEach-Object {Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $target 'tools/build_workbook')}
$compile = @'
$ErrorActionPreference='Stop'
& './tools/build_workbook/Update-PrivateWorkbookCode.ps1' -WorkbookPath 'docs/regression/Test.xlsm' -ModuleNames @('CCoupledLoadContinuation','CCoupledSectionAnalysis','CCoupledFieldContinuation','CCoupledNewtonSolver')
'@
if ($ExtendPlanes) {
    $compile=Replace-SingleFragment $compile "'CCoupledNewtonSolver')" "'CCoupledNewtonSolver','CCoupledMinimaxStep')"
}
if ($TraceGuidedHybrid) {
    $compile=Replace-SingleFragment $compile "'CCoupledNewtonSolver'" "'CCoupledNewtonSolver','CCoupledHybridSolver'"
}
if ($CompactBranchProbe -or $TraceSpectralTangent) {
    $compile=Replace-SingleFragment $compile "'CCoupledNewtonSolver'" "'CCoupledNewtonSolver','CCoupledConcreteResponse'"
}
if ($CondensedWitness -or $CondensedPrefix -or $CondensedProbePoint -or $CondensedSearch) {
    $compile=Replace-SingleFragment $compile "'CCoupledNewtonSolver'" "'CCoupledNewtonSolver','CCoupledFieldPeakSearch'"
}
[IO.File]::WriteAllText((Join-Path $target 'Compile.ps1'),$compile,$utf8)

$env:TEMP=Join-Path $target 'Temp'
$env:TMP=$env:TEMP
Push-Location -LiteralPath $target
try {
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File './Compile.ps1'
    if ($LASTEXITCODE -ne 0) {throw 'Не скомпилирована отдельная книга.'}
} finally {Pop-Location}
$built=Get-Content -LiteralPath (Join-Path $target 'docs/regression/CodeUpdate.json') -Raw | ConvertFrom-Json
if (!$built.Compiled -or $built.ProductionChanged -or $built.Modules.Count -ne $sources.Count -or
    (Get-FileHash -LiteralPath $book).Hash -ne $built.WorkbookSHA256 -or (Get-FileHash -LiteralPath $original).Hash -ne $proof.WorkbookSHA256) {throw 'Не подтверждена проверочная сборка.'}
python -B -X utf8 'tools/diagnostics/Run-CoupledWorksheetForcePointMatrix.py' --workbook $book --out (Join-Path $target 'Cases') --geometry $Geometry --mode $Mode --masks $Mask --workers 1 --points 100
exit $LASTEXITCODE
