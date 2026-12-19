# ДЛЯ ТЕСТОВ. Сохраняет полную принятую ветвь, включая состояния после опубликованного максимума.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SourceRoot,
    [Parameter(Mandatory)][string]$Destination,
    [string]$ProductionSentinel,
    [switch]$RoutePlanarToASD,
    [switch]$TraceAttempts,
    [switch]$UseCompiledContinuation,
    [string]$MaterialEndPrefix,
    [string]$MaterialEndWitness,
    [switch]$PolishMaterialWitness,
    [switch]$PrepareMaterialPolishBasis,
    [switch]$UseMaterialRemainderObjective,
    [switch]$TestMaterialPeakSupport,
    [switch]$TestPeakAdjointVariation,
    [switch]$TestPeakCompressionSwitch,
    [ValidateRange(3,100000)][int]$TestPeakSupportPoint,
    [string]$PeakSupportWitness,
    [switch]$PhaseOnlyAfterPrefix,
    [switch]$ProfilePhaseCorrections,
    [switch]$UseSpectralPhaseTangent,
    [switch]$UseQuadraticPhaseForecast,
    [switch]$UseRectangularPhaseQR,
    [switch]$TracePhaseContraction,
    [switch]$ReusePhaseResidual,
    [switch]$UseShortPhaseCorrection,
    [switch]$UsePhaseMinimaxRescue,
    [switch]$LocalPhaseAtTurn,
    [switch]$LocalTurnRectangular,
    [switch]$LocalTurnCompressionHandoff,
    [switch]$LeadCompressionTurn
)
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath 'D:\CodexScratch\RC_Section_NDM_TQ').Path+'\'
$source=(Resolve-Path -LiteralPath $SourceRoot).Path
$target=[IO.Path]::GetFullPath($Destination)
foreach ($path in $source,$target) {
    if (-not $path.StartsWith($root,[StringComparison]::OrdinalIgnoreCase)) {throw 'Для испытаний нужен отдельный каталог проекта на D.'}
}
if (Test-Path -LiteralPath $target) {throw 'Выберите новый каталог для испытания.'}
$build=Get-Content -LiteralPath (Join-Path $source 'docs/regression/CodeUpdate.json') -Raw | ConvertFrom-Json
$book='docs/regression/Test.xlsm'
$hash=(Get-FileHash -LiteralPath (Join-Path $source $book) -Algorithm SHA256).Hash
if (-not $build.Compiled -or $build.ProductionChanged -or $build.WorkbookSHA256 -ne $hash) {throw 'Не подтверждена исходная сборка.'}
if ($LeadCompressionTurn -and !$TraceAttempts) {throw 'Для испытания ранней поправки требуется запись попыток.'}
if ($LocalPhaseAtTurn -and (!$TraceAttempts -or !$UseCompiledContinuation -or $LeadCompressionTurn -or $MaterialEndPrefix)) {
    throw 'Локальная проба на повороте требует штатной собранной ветви и записи попыток.'
}
if ($LocalTurnRectangular -and !$LocalPhaseAtTurn) {throw 'Прямоугольная система относится к локальной пробе на повороте.'}
if ($LocalTurnCompressionHandoff -and (!$LocalPhaseAtTurn -or $LocalTurnRectangular)) {
    throw 'Переход после роста сжатия требует отдельной сборки локальной пробы.'
}
if ($ProfilePhaseCorrections -and !$PhaseOnlyAfterPrefix -and !$LocalTurnCompressionHandoff) {
    throw 'Для измерения фазовых поправок требуется продолжение по тензорной секущей.'
}
if (($UseSpectralPhaseTangent -or $UseQuadraticPhaseForecast -or $UseRectangularPhaseQR -or
    $TracePhaseContraction -or $ReusePhaseResidual -or $UseShortPhaseCorrection -or $UsePhaseMinimaxRescue) -and !$ProfilePhaseCorrections) {
    throw 'Для испытания фазового корректора требуется запись затрат.'
}
if ($UseCompiledContinuation -and (!$TraceAttempts -or 'CCoupledFieldContinuation' -notin $build.Modules)) {
    throw 'Для записи собранной ветви требуется её исходник в подтверждённой книге.'
}
if (($MaterialEndPrefix -or $MaterialEndWitness -or $PhaseOnlyAfterPrefix) -and
    (!$TraceAttempts -or !$UseCompiledContinuation -or !$MaterialEndPrefix -or
     ([bool]$MaterialEndWitness -eq [bool]$PhaseOnlyAfterPrefix) -or $LeadCompressionTurn)) {
    throw 'Для локальной проверки нужны точная сборка, префикс и один режим проверки.'
}
if ($PolishMaterialWitness -and !$MaterialEndWitness) {throw 'Для уточнения записанного поля нужна материальная проба.'}
if ($PrepareMaterialPolishBasis -and !$PolishMaterialWitness -and !$LocalTurnCompressionHandoff) {
    throw 'Базис материального уточнения проверяется на записанной или холодной ветви.'
}
if ($UseMaterialRemainderObjective -and !$PrepareMaterialPolishBasis) {throw 'Материальной цели нужна подготовка базиса.'}
if (($TestMaterialPeakSupport -or $PeakSupportWitness) -and !$MaterialEndWitness -and
    !(($PeakSupportWitness -or $TestPeakCompressionSwitch) -and $LocalTurnCompressionHandoff)) {
    throw 'Для проверки максимума нужна подтверждаемая материальная точка.'
}
if ($TestMaterialPeakSupport -and $PeakSupportWitness) {throw 'Выберите один вариант проверки максимума.'}
if (($TestPeakAdjointVariation -or $TestPeakCompressionSwitch -or $PSBoundParameters.ContainsKey('TestPeakSupportPoint')) -and !$TestMaterialPeakSupport) {
    throw 'Вариант поправки и номер точки относятся к самостоятельной проверке максимума.'
}
if ($TestPeakCompressionSwitch -and $TestPeakAdjointVariation) {throw 'Выберите один самостоятельный корректор максимума.'}
$production='workbook/output/RC_Section_NDM.xlsm'
$sentinel=if ($ProductionSentinel) {(Resolve-Path -LiteralPath $ProductionSentinel).Path} else {Join-Path $source $production}
if ((Get-FileHash -LiteralPath $sentinel -Algorithm SHA256).Hash -cne $build.ProductionSHA256) {
    throw 'Контрольный образ рабочей книги не согласован с исходной сборкой.'
}
$module='CCoupledFieldPeakSearch'
if ($module -notin $build.Modules) {throw 'Для записи требуется версия класса из проверенной сборки.'}
$code=[IO.File]::ReadAllText((Join-Path $source "src/$module.cls"),[Text.Encoding]::UTF8)
$anchor='material = branch.ReadMaterialEnd(kind, point, side, use, materialError)'
if ($code.Split([string[]]@($anchor),[StringSplitOptions]::None).Length -ne 2) {throw 'Изменилась точка чтения принятой ветви.'}
$code=$code.Replace($anchor,$anchor+[Environment]::NewLine+'        TestWriteAcceptedBranch fields, trace')
if ($TestMaterialPeakSupport -or $PeakSupportWitness) {
    $code=$code.Replace("`r`n","`n")
    $site='            Exit Do'+"`n"+'        End If'+"`n"+'        trace.ReadPoint trace.Count, fraction, load'
    if ($code.Split([string[]]@($site),[StringSplitOptions]::None).Length -ne 2) {throw 'Изменилась точка проверки максимума.'}
    $method=if ($PeakSupportWitness) {'TestCheckRecordedPeakSupport'} else {'TestFindPeakSupport'}
    $code=$code.Replace($site,('            If estimate >= Abs(top - 1#) Then ' + $method +
        ' branch, fields, trace, peak, top' + "`n" + $site))
    $note='        mDetails = "Материальное ограничение после максимума принятой ветви " & CStr(top) & "."'
    $code=$code.Replace($note,($note+"`n"+'        If mSupportLower > 0# Then mDetails = mDetails & " Опора проверена на той же истории."'))
    $support = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ASDNativeEnd/MaterialPeakSupport.txt'))
    if ($TestPeakAdjointVariation) {$support=$support.Replace('TestRefinePeakFixedLoad(', 'TestRefinePeakAdjoint(')}
    if ($TestPeakCompressionSwitch) {$support=$support.Replace('TestRefinePeakFixedLoad(', 'TestRefinePeakCompressionSwitch(')}
    if ($PSBoundParameters.ContainsKey('TestPeakSupportPoint')) {
        $support=$support.Replace('For index = peak To CLng(GeomMax(3, peak - WINDOW)) Step -1',
            ("If $TestPeakSupportPoint > peak Then Exit Sub" + [Environment]::NewLine +
             "    For index = $TestPeakSupportPoint To $TestPeakSupportPoint"))
    } elseif ($TestPeakCompressionSwitch) {
        $support=& (Join-Path $PSScriptRoot 'ASDNativeEnd/Add-PeakSupportRanking.ps1') -Source $support
    }
    $code += [Environment]::NewLine + $support
}
$code+=[Environment]::NewLine+@'
' -------------------- ДЛЯ ТЕСТОВ --------------------
' Перезаписывает историю при уточнении спада. Данные не участвуют в выборе шага и приёмке равновесия.
Private Sub TestWriteAcceptedBranch(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace)
    Dim path As String, channel As Long, n As Long, k As Long, i As Long, count As Long
    Dim fraction As Double, factor As Double, field() As Double
    path = ThisWorkbook.Path & "\TestAcceptedBranch.bin"
    channel = FreeFile
    Open path For Output As #channel
    Close #channel
    Open path For Binary Access Write As #channel
    count = fields.Count: field = fields(1): n = UBound(field)
    Put #channel, , count: Put #channel, , n
    For k = 1 To count
        trace.ReadPoint k, fraction, factor
        field = fields(k)
        If UBound(field) <> n Or LBound(field) <> 1 Then Err.Raise 5, "TestWriteAcceptedBranch", "Изменился размер поля."
        Put #channel, , fraction: Put #channel, , factor
        For i = 1 To n: Put #channel, , field(i): Next i
    Next k
    Close #channel
End Sub
'@
foreach ($folder in 'docs/regression','src','tests','tools/build_workbook','workbook/output','Temp') {
    [void](New-Item -ItemType Directory -Path (Join-Path $target $folder) -Force)
}
if ($PeakSupportWitness) {
    $inputPath=(Resolve-Path -LiteralPath $PeakSupportWitness).Path
    $copyPath=Join-Path $target 'docs/regression/PeakSupportWitness.bin'
    Copy-Item -LiteralPath $inputPath -Destination $copyPath
    if ((Get-FileHash -LiteralPath $inputPath).Hash -cne (Get-FileHash -LiteralPath $copyPath).Hash) {
        throw 'Скопированная опора максимума не совпала с исходной.'
    }
}
Copy-Item -LiteralPath (Join-Path $source $book) -Destination (Join-Path $target $book)
Copy-Item -LiteralPath $sentinel -Destination (Join-Path $target $production)
Get-ChildItem -LiteralPath (Join-Path $source 'tools/build_workbook') -File | Where-Object Extension -in '.ps1','.json' |
    ForEach-Object {Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $target 'tools/build_workbook')}
[IO.File]::WriteAllText((Join-Path $target "src/$module.cls"),$code+[Environment]::NewLine,[Text.UTF8Encoding]::new($true))
$compile=@'
$ErrorActionPreference='Stop'
& './tools/build_workbook/Update-PrivateWorkbookCode.ps1' -WorkbookPath 'docs/regression/Test.xlsm' -ModuleNames @('CCoupledFieldPeakSearch')
'@
if ($TestMaterialPeakSupport -or $PeakSupportWitness -or $ProfilePhaseCorrections -or $PrepareMaterialPolishBasis) {
    $module='CCoupledNewtonSolver'
    if ($module -notin $build.Modules) {throw 'Нужна проверенная сборка корректора.'}
    $original=[IO.File]::ReadAllText((Join-Path $source "src/$module.cls"))
    if ($ProfilePhaseCorrections) {
        $original=& (Join-Path $PSScriptRoot 'ASDNativeEnd/Add-PhaseCorrectionProfile.ps1') -Source $original `
            -UseSpectralPhaseTangent:$UseSpectralPhaseTangent -UseRectangularPhaseQR:$UseRectangularPhaseQR `
            -TracePhaseContraction:$TracePhaseContraction -ReusePhaseResidual:$ReusePhaseResidual `
            -UsePhaseMinimaxRescue:$UsePhaseMinimaxRescue
    }
    if ($PrepareMaterialPolishBasis) {
        $original=& (Join-Path $PSScriptRoot 'ASDNativeEnd/Add-MaterialPolishBasis.ps1') -Source $original
    }
    if ($UseMaterialRemainderObjective) {
        $original=& (Join-Path $PSScriptRoot 'ASDNativeEnd/Add-MaterialRemainderObjective.ps1') -Source $original
    }
    if ($TestMaterialPeakSupport -or $PeakSupportWitness) {
        $experimentName=if ($TestPeakCompressionSwitch) {'PeakCompressionSwitch.txt'} elseif ($TestPeakAdjointVariation) {'PeakAdjointVariation.txt'} else {'PeakFixedLoad.txt'}
        $original += [Environment]::NewLine + [IO.File]::ReadAllText((Join-Path $PSScriptRoot "ASDNativeEnd/$experimentName"))
    }
    [IO.File]::WriteAllText((Join-Path $target "src/$module.cls"),$original,[Text.UTF8Encoding]::new($true))
    $compile=$compile.Replace("@('CCoupledFieldPeakSearch')","@('CCoupledFieldPeakSearch','CCoupledNewtonSolver')")
}
if ($TraceAttempts) {
    # Только в копии для диагностики. Записывает путь и при остановке до вызова Confirm.
    $continuationPath=if ($UseCompiledContinuation) {Join-Path $source 'src/CCoupledFieldContinuation.cls'} else {
        (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../../src/Solver/CCoupledFieldContinuation.cls')).Path
    }
    $continuation = [IO.File]::ReadAllText($continuationPath)
    if ($MaterialEndPrefix) {
        $continuation=$continuation.Replace("`r`n","`n")
        $inputFiles=@(,@($MaterialEndPrefix,'CondensedPrefix.bin'))
        if ($MaterialEndWitness) {$inputFiles+=,@($MaterialEndWitness,'MaterialEndWitness.bin')}
        foreach ($inputFile in $inputFiles) {
            $inputPath=(Resolve-Path -LiteralPath $inputFile[0]).Path
            $copyPath=Join-Path $target ('docs/regression/'+$inputFile[1])
            Copy-Item -LiteralPath $inputPath -Destination $copyPath
            if ((Get-FileHash -LiteralPath $inputPath).Hash -cne (Get-FileHash -LiteralPath $copyPath).Hash) {
                throw 'Скопированные поля не совпали с исходными.'
            }
        }
        $follow='    mSolver.UseJointSpectralTangent'+"`n"+'    If FinishPathOrigin(factor) Then Exit Sub'
        $testMethod=if ($PhaseOnlyAfterPrefix) {'TestFollowPhaseOnly'} else {'TestVerifyMaterialWitness'}
        $testSource=if ($PhaseOnlyAfterPrefix) {'PhaseOnlyAfterPrefix.txt'} else {'MaterialEndWitness.txt'}
        $hooks = @(
            @('    CopyInitial fields, trace', ('    TestLoadCondensedPrefix fields, trace' + "`n" + '    CopyInitial fields, trace')),
            @($follow, ('    mSolver.UseJointSpectralTangent' + "`n" + "    $testMethod factor" + "`n" + '    Exit Sub'))
        )
        foreach ($hook in $hooks) {
            if ($continuation.Split([string[]]@($hook[0]),[StringSplitOptions]::None).Length -ne 2) {
                throw "Изменилась точка проверки записанного поля. $($hook[0])"
            }
            $continuation=$continuation.Replace($hook[0],$hook[1])
        }
        foreach ($name in 'CondensedPrefix.txt',$testSource) {
            $continuation += [Environment]::NewLine + [IO.File]::ReadAllText((Join-Path $PSScriptRoot "ASDNativeEnd/$name"))
        }
        if ($PolishMaterialWitness) {
            $continuation=& (Join-Path $PSScriptRoot 'ASDNativeEnd/Add-MaterialPolishTrace.ps1') -Source $continuation
            $signature='Private Function TestMeasureRecordedWitness(ByRef field() As Double, ByVal factor As Double,'
            $condition='        If estimate + remainder > mPolicy.MaterialTolerance(factor, factor) Then GoTo Logged'
            foreach ($site in $signature,$condition) {
                if ($continuation.Split([string[]]@($site),[StringSplitOptions]::None).Length -ne 2) {
                    throw "Изменилась точка уточнения записанного материального поля. $site"
                }
            }
            $polish=@'
        If estimate + remainder > mPolicy.MaterialTolerance(factor, factor) Then
            mUncertainty = estimate: mRemainder = remainder
            If Not TryRefineMaterialAdjoint(material, phase, coordinate, anchor, previous, _
                    prior, extent, advance / extent, trial, factor) Then GoTo Logged
            field = trial: estimate = mUncertainty: remainder = mRemainder
            norm = mSolver.CandidateEquilibriumUse(mAbsolute, mRelative)
            use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
            length = mSolver.SpatialFieldDistance(anchor, field)
            advance = 0#
            For i = 1 To UBound(phase): advance = advance + phase(i) * (field(i) - anchor(i)): Next i
        End If
'@
            $continuation=$continuation.Replace($signature,$signature.Replace('ByVal factor','ByRef factor'))
            $continuation=$continuation.Replace($condition,$polish)
        }
    }
    if ($LeadCompressionTurn) {
        $compiled=[IO.File]::ReadAllText((Join-Path $source 'src/CCoupledFieldContinuation.cls'))
        if ($continuation.Replace("`r`n","`n") -cne $compiled.Replace("`r`n","`n")) {
            throw 'Исходник связанной траектории отличается от проверочной сборки.'
        }
        $continuation=& (Join-Path $PSScriptRoot 'ASDNativeEnd/Add-LeadingCompressionTurn.ps1') -Source $continuation
    }
    if ($LocalPhaseAtTurn) {
        $site='                    If material Is Nothing And mDesignIndex > 0 And previousFraction = 1# And factor = mPeak And _'
        if ($continuation.Split([string[]]@($site),[StringSplitOptions]::None).Length -ne 2) {
            throw 'Изменилась точка проверки поворота поля.'
        }
        $local=@'
                    If material Is Nothing And mDesignIndex > 0 And previousFraction = 1# And factor > previousLoad And _
                            found < factor - mPolicy.PeakTolerance(factor) And priorDistance > 0# And use < bandFloor Then
                        If TestLargeFieldTurn(priorAccepted, anchor, field, moved, priorDistance) Then
                            If Not TestCheckLocalTurn(priorAccepted, anchor, factor, phase, desiredCoordinate, h, found, field) Then GoTo RejectTrial
                            mSolver.CopyTrial field, mActual
                            use = mSolver.GoverningMaterialUse(False, point, kind, criticalStation:=side)
                            moved = mSolver.SpatialFieldDistance(anchor, field)
                        End If
                    End If
'@
        if ($LocalTurnRectangular) {
            $local=$local.Replace('h, found, field) Then GoTo RejectTrial','h, found, field, useRectangular:=True) Then GoTo RejectTrial')
        }
        if ($LocalTurnCompressionHandoff) {
            $accept='                        If TestLargeFieldTurn(priorAccepted, anchor, field, moved, priorDistance) Then'
            $local=$local.Replace($accept,$accept+[Environment]::NewLine+
                '                            If TryAdvanceCompression(factor) Then AdvanceField = True: Exit Function')
            $state='Private mCompressionAdvanceActive As Boolean, mCompressionSignPlanes As Boolean'
            $continuation=$continuation.Replace($state,$state+[Environment]::NewLine+'Private mTestPhaseAfterCompression As Boolean')
            $failed='        mCompressionAdvanceActive = False: mCompressionSignPlanes = False'
            $continuation=$continuation.Replace($failed,$failed+[Environment]::NewLine+'        mTestPhaseAfterCompression = True')
            $probe='    If TryAdvanceToPathOrigin(factor) Then AdvanceField = True: Exit Function'
            $handoff=@'
    If mTestPhaseAfterCompression Then
        If TestAdvancePhaseOnly(factor) Then AdvanceField = True: Exit Function
        mTestPhaseAfterCompression = False
    End If
'@
            $continuation=$continuation.Replace($probe,$handoff+[Environment]::NewLine+$probe)
            $phaseCode=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ASDNativeEnd/PhaseOnlyAfterPrefix.txt'))
            $mark="' Сравнивает два штатных корректора в одной фазе"
            $phaseStart=$phaseCode.IndexOf($mark,[StringComparison]::Ordinal)
            if ($phaseStart -lt 0) {throw 'Не найдена фазовая поправка для продолжения после сжатия.'}
            $continuation += [Environment]::NewLine+"' -------------------- ДЛЯ ТЕСТОВ --------------------"+[Environment]::NewLine+$phaseCode.Substring($phaseStart)
        }
        $continuation=$continuation.Replace($site,$local+[Environment]::NewLine+$site)
        $continuation += [Environment]::NewLine + [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ASDNativeEnd/LocalPhaseAtTurn.txt'))
    }
    if ($ProfilePhaseCorrections) {
        $profile=@'
            Dim startCount() As Long, stopCount() As Long, startSeconds() As Double, stopSeconds() As Double
            Dim started As Double, time As Double, solved As Boolean, quadratic As Boolean, trialLoad As Double
            trialLoad = guess
            started = mBudget.ElapsedSeconds
            mSolver.TestReadPhaseCorrectionProfile startCount, startSeconds
'@
        $read=@'
            time = mBudget.ElapsedSeconds - started: solved = accepted
            mSolver.TestReadPhaseCorrectionProfile stopCount, stopSeconds
'@
        $write=@'
            channel = FreeFile
            Open ThisWorkbook.Path & "\TestPhaseCost.csv" For Append As #channel
            Write #channel, mFields.Count, mode, cut, Abs(CLng(solved)), Abs(CLng(accepted)), time, _
                stopCount(1) - startCount(1), stopCount(2) - startCount(2), _
                stopCount(3) - startCount(3), stopCount(4) - startCount(4), _
                stopSeconds(1) - startSeconds(1), stopSeconds(2) - startSeconds(2), Abs(CLng(quadratic))
            Close #channel
'@
        $sites=@(
            @('            accepted = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, coordinate, guess, current, field, width, _',$profile),
            @('                    mAbsolute, mRelative, 12, fullSectionCorrection:=True, useStrainMetric:=(mode = 2), scaledTrustRegion:=(mode = 1))',''),
            @('            If mSolver.AcceptedRevision <> revision Then InvalidInput "Фазовая проба изменила принятую историю."',$write)
        )
        # Снимаем второй отсчёт сразу после возврата корректора, до проверок события.
        $sites[1][0]=$sites[1][0].TrimStart()
        foreach ($site in $sites) {
            if ($continuation.Split([string[]]@($site[0]),[StringSplitOptions]::None).Length -ne 2) {
                throw "Изменилась точка измерения фазовой поправки. $($site[0])"
            }
            if ($site[1]) {
                $continuation=$continuation.Replace($site[0],$site[1]+[Environment]::NewLine+$site[0])
            } else {
                $continuation=$continuation.Replace($site[0],$site[0]+[Environment]::NewLine+$read)
            }
        }
        $phaseCall=$sites[0][0]
        $trialCall=$phaseCall.Replace('phase, coordinate, guess,','phase, coordinate, trialLoad,')
        $continuation=$continuation.Replace($phaseCall,$trialCall)
        if ($UseQuadraticPhaseForecast) {
            $quadratic=@'
            quadratic = False
            If mode = 1 And cut = 0 Then _
                quadratic = TestQuadraticPhaseForecast(phase, anchor, previous, width, spacing, factor, prior, field, trialLoad)
'@
            $continuation=$continuation.Replace('            trialLoad = guess',
                '            trialLoad = guess'+[Environment]::NewLine+$quadratic)
            $continuation += [Environment]::NewLine + [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ASDNativeEnd/QuadraticPhaseForecast.txt'))
        }
        if ($TracePhaseContraction) {
            # Контекст берётся до повторной проверки материала, которая открывает новый корректор.
            $continuation=$continuation.Replace('time = mBudget.ElapsedSeconds - started: solved = accepted',
                'Dim phaseContext As Long: phaseContext = mSolver.TestPhaseProfileContext'+[Environment]::NewLine+
                '            time = mBudget.ElapsedSeconds - started: solved = accepted')
            $continuation=$continuation.Replace('Abs(CLng(quadratic))','Abs(CLng(quadratic)), phaseContext')
        }
        if ($UseShortPhaseCorrection) {
            $continuation=& (Join-Path $PSScriptRoot 'ASDNativeEnd/Add-ShortPhaseCorrection.ps1') -Source $continuation
        }
    }
    if ($UseMaterialRemainderObjective) {
        $region=$continuation.IndexOf('Private Function TryRefineMaterialAdjoint(', [StringComparison]::Ordinal)
        if ($region -lt 0) {throw 'Нет материальной поправки для обновления цели.'}
        $end=$continuation.IndexOf('End Function',$region,[StringComparison]::Ordinal)
        if ($end -lt 0) {throw 'Не найдена граница материальной поправки.'}
        $body=$continuation.Substring($region,$end-$region)
        $anchor='    aim = material.ValueAt(field): best = field: current = factor'
        $measure=@'
    Dim referenceUse As Double, targetUse As Double, remainderSlope As Double, objective As Double
    targetUse = aim / material.LimitValue: referenceUse = material.ValueAt(anchor) / material.LimitValue
    If targetUse <= referenceUse Or targetUse > 1# Then Exit Function
    remainderSlope = (1# - targetUse) / (targetUse - referenceUse)
'@
        $prepare='mSolver.TryPrepareMaterialAdjoint(stepLength, mAbsolute, mRelative, weighted, planes, bounds, widths, strainTolerance)'
        $solve='mSolver.TryMaterialAdjointDirection(weighted, planes, bounds, widths, stepLength, radius, motion, normals, margins, speeds, signCount)'
        foreach ($site in $anchor,$prepare,$solve) {
            if ($body.Split([string[]]@($site),[StringSplitOptions]::None).Length -ne 2) {
                throw "Изменилась точка передачи цели материальной поправки. $site"
            }
        }
        $body=$body.Replace($anchor,$anchor+[Environment]::NewLine+$measure)
        $body=$body.Replace($prepare,$prepare.TrimEnd(')')+', _'+[Environment]::NewLine+'                    current, prior, remainderSlope, objective)')
        $body=$body.Replace($solve,$solve.TrimEnd(')')+', objective)')
        $continuation=$continuation.Substring(0,$region)+$body+$continuation.Substring($end)
    }
    $hooks = @(
        @('mSolver.AcceptStep: mFields.Add field: mTrace.Add 1#, found: mAccepted = mAccepted + 1',
          'TestAttempt True, predictor, cut, stage, h, found, use'),
        @('If Len(mLastFailure) = 0 Then mLastFailure = mSolver.ResultMeta.DiagnosticDetails',
          'TestAttempt False, predictor, cut, stage, h, factor, priorUse'),
        @('cause = "NumFail"',
          'TestWriteAcceptedBranch mFields, mTrace'),
        @('FinishPathOrigin = True',
          'TestWriteAcceptedBranch mFields, mTrace')
    )
    foreach ($hook in $hooks) {
        if ($continuation.Split([string[]]@($hook[0]),[StringSplitOptions]::None).Length -ne 2) {
            throw "Изменилась точка записи истории. $($hook[0])"
        }
        $continuation=$continuation.Replace($hook[0],$hook[0]+[Environment]::NewLine+'        '+$hook[1])
    }
    $continuation += [Environment]::NewLine + $code.Substring($code.IndexOf('Private Sub TestWriteAcceptedBranch'))
    $continuation += [Environment]::NewLine + @'
' ДЛЯ ТЕСТОВ. На отклонённых пробах записываются только принятые множитель и использование.
Private Sub TestAttempt(ByVal accepted As Boolean, ByVal predictor As Long, ByVal cut As Long, _
                        ByVal stage As Long, ByVal h As Double, ByVal factor As Double, ByVal use As Double)
    Dim channel As Long
    channel = FreeFile
    Open ThisWorkbook.Path & "\Attempts.csv" For Append As #channel
    Write #channel, mBudget.ElapsedSeconds, mFields.Count, Abs(CLng(accepted)), predictor, cut, stage, h, factor, use
    Close #channel
End Sub
'@
    [IO.File]::WriteAllText((Join-Path $target 'src/CCoupledFieldContinuation.cls'),$continuation+[Environment]::NewLine,[Text.UTF8Encoding]::new($true))
    $compile=$compile.Replace("@('CCoupledFieldPeakSearch'","@('CCoupledFieldPeakSearch','CCoupledFieldContinuation'")
}
if ($RoutePlanarToASD) {
    # В изолированной копии меняется только маршрутизация. Все нулевые компоненты остаются нулями.
    $batch=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../../src/Batch/CBatchSectionCalculator.cls')).Path
    $body=[IO.File]::ReadAllText($batch,[Text.Encoding]::UTF8)
    $route='HasSpatialLoads = (mInputs(index).torque <> 0# Or mInputs(index).qx <> 0# Or mInputs(index).qy <> 0#)'
    if ($body.Split([string[]]@($route),[StringSplitOptions]::None).Length -ne 2) {throw 'Не найдена единственная точка выбора решателя.'}
    $body=$body.Replace($route,"HasSpatialLoads = True ' ДЛЯ ТЕСТОВ. Все сочетания проходят через связанный расчёт.")
    [IO.File]::WriteAllText((Join-Path $target 'src/CBatchSectionCalculator.cls'),$body,[Text.UTF8Encoding]::new($true))
    $compile=$compile.Replace("@('CCoupledFieldPeakSearch'","@('CCoupledFieldPeakSearch','CBatchSectionCalculator'")
}
[IO.File]::WriteAllText((Join-Path $target 'Compile.ps1'),$compile,[Text.UTF8Encoding]::new($true))
$oldTemp=$env:TEMP
$oldTmp=$env:TMP
Push-Location -LiteralPath $target
try {
    $env:TEMP=Join-Path $target 'Temp'
    $env:TMP=$env:TEMP
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File './Compile.ps1'
    if ($LASTEXITCODE -ne 0) {throw 'Не удалось скомпилировать копию с записью ветви.'}
} finally {
    $env:TEMP=$oldTemp
    $env:TMP=$oldTmp
    Pop-Location
}
if ((Get-FileHash -LiteralPath (Join-Path $source $book) -Algorithm SHA256).Hash -ne $hash) {throw 'Изменилась исходная книга.'}
