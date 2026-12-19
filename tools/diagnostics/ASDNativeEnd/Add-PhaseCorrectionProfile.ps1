# ДЛЯ ТЕСТОВ. Считает сборки и фактическое время коррекции на неизменной фазовой плоскости.
param(
    [Parameter(Mandatory)][string]$Source,
    [switch]$UseSpectralPhaseTangent,
    [switch]$UseRectangularPhaseQR,
    [switch]$TracePhaseContraction,
    [switch]$ReusePhaseResidual,
    [switch]$UsePhaseMinimaxRescue
)

function Set-TestPhaseSource([string]$Text,[string]$Anchor,[string]$Replacement) {
    if ($Text.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Изменилась точка фазовой поправки. $Anchor"
    }
    $Text.Replace($Anchor,$Replacement)
}

$hooks=@(
    @('Private mTestProfileMatrices As Long, mTestProfileResiduals As Long, mTestProfileReplays As Long',
      'Private mTestPhaseTangents As Long, mTestPhaseDifferences As Long'),
    @('        If tryAnalytic Then usedAnalytic = TryProjectedSectionTangent(solution, plane, pivot, residual, matrix, diagonal, qr, spectralOnly)',
      '        If tryAnalytic Then mTestPhaseTangents = mTestPhaseTangents + 1'),
    @('            If spectralOnly Then Exit Function '' Следующая пространственная проба меняет шаг без разностной сборки всей матрицы.',
      '            mTestPhaseDifferences = mTestPhaseDifferences + 1')
)
foreach ($hook in $hooks) {
    $Source=Set-TestPhaseSource $Source $hook[0] ($hook[0]+[Environment]::NewLine+$hook[1])
}
if ($UseSpectralPhaseTangent) {
    $site='        If tryAnalytic Then usedAnalytic = TryProjectedSectionTangent(solution, plane, pivot, residual, matrix, diagonal, qr, spectralOnly)'
    $probe=@'
        If tryAnalytic And scaledTrustRegion And Not spectralOnly Then
            ' Сначала производная уточнённой ветви. Проверка остатка и полный разностный резерв сохраняются.
            usedAnalytic = TryProjectedSectionTangent(solution, plane, pivot, residual, matrix, diagonal, qr, _
                spectralOnly:=False, useRefinedDerivative:=True)
        End If
        If tryAnalytic And Not usedAnalytic Then usedAnalytic = TryProjectedSectionTangent(solution, plane, pivot, residual, matrix, diagonal, qr, spectralOnly)
'@
    $signature='ByVal qr As CCoupledHybridFactorization, ByVal spectralOnly As Boolean) As Boolean'
    $tangent='            centeredProbe:=Not spectralOnly) Then Exit Function'
    $Source=Set-TestPhaseSource $Source $site $probe
    $Source=Set-TestPhaseSource $Source $signature ('ByVal qr As CCoupledHybridFactorization, ByVal spectralOnly As Boolean, _'+[Environment]::NewLine+
        '        Optional ByVal useRefinedDerivative As Boolean = False) As Boolean')
    $Source=Set-TestPhaseSource $Source $tangent '            centeredProbe:=(Not spectralOnly And Not useRefinedDerivative)) Then Exit Function'
}
$modifyPhase=$UseRectangularPhaseQR -or $TracePhaseContraction -or $ReusePhaseResidual -or $UsePhaseMinimaxRescue
if ($modifyPhase) {
    $begin=$Source.IndexOf('Private Function TryProjectedSectionCorrection(', [StringComparison]::Ordinal)
    if ($begin -lt 0) {throw 'Фазовая поправка отсутствует.'}
    $end=$Source.IndexOf('End Function',$begin,[StringComparison]::Ordinal)
    if ($end -lt 0) {throw 'Не найдена граница фазовой поправки.'}
    $phase=$Source.Substring($begin,$end-$begin)
}
if ($UseRectangularPhaseQR) {
    $factor=@'
        ' В фазовой плоскости устранён один столбец. Шесть дополнительных строк остаются уравнениями.
        Dim freeCount As Long, activeColumn As Long, compact() As Double, compactStep() As Double
        freeCount = size - 1
        ReDim compact(1 To freeCount, 1 To count)
        activeColumn = 0
        For j = 1 To size
            If j <> pivot Then
                activeColumn = activeColumn + 1
                For i = 1 To count: compact(activeColumn, i) = matrix(j, i): Next i
            End If
        Next j
        qr.Factor compact, residual, freeCount, True, count
'@
    $move=@'
            If Not qr.TryLeastSquaresRadius(radius, damping, compactStep, adjust) Then Exit Function
            ReDim movement(1 To count)
            activeColumn = 0
            For j = 1 To size
                If j <> pivot Then
                    activeColumn = activeColumn + 1: movement(j) = compactStep(activeColumn)
                End If
            Next j
'@
    $phase=Set-TestPhaseSource $phase '        qr.Factor matrix, residual, count, True' $factor
    $phase=Set-TestPhaseSource $phase '            If Not qr.TryLeastSquaresRadius(radius, damping, movement, adjust) Then Exit Function' $move
}
if ($TracePhaseContraction) {
    $site='        norm = qr.VectorNorm(residual, 1, count)'
    $record=@'
        If scaledTrustRegion Then
            Dim forceUse As Double, measure As Double, channel As Long
            forceUse = mLastNorm
            For i = mGaugeStart To mDegreeCount: forceUse = GeomMax(forceUse, Abs(residual(i))): Next i
            measure = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
            channel = FreeFile
            Open ThisWorkbook.Path & "\TestPhaseContraction.csv" For Append As #channel
            Write #channel, EquationContext, mAcceptedRevision, pass, norm, forceUse / measure, radius
            Close #channel
        End If
'@
    $phase=Set-TestPhaseSource $phase $site ($site+[Environment]::NewLine+$record)
}
if ($ReusePhaseResidual) {
    $head=@'
        If Not ReadProjectedSectionEquations(solution, plane, pivot, offset, area, length, residual, good, acceptedField) Then Exit Function
        If good Then TryProjectedSectionCorrection = True: Exit Function
        norm = qr.VectorNorm(residual, 1, count)
'@
    $first=@'
        If pass = 1 Or Not scaledTrustRegion Then
            If Not ReadProjectedSectionEquations(solution, plane, pivot, offset, area, length, residual, good, acceptedField) Then Exit Function
            If good Then TryProjectedSectionCorrection = True: Exit Function
            norm = qr.VectorNorm(residual, 1, count)
        End If
'@
    $site='                            If ratio < 0.25 Then radius = 0.25 * stepNorm'
    $phase=$phase.Replace("`r`n","`n")
    $phase=Set-TestPhaseSource $phase ($head.Replace("`r`n","`n")) ($first.Replace("`r`n","`n"))
    # Переносится остаток только успешной пробы после всех проверок её направления и радиуса.
    $phase=Set-TestPhaseSource $phase $site ($site+[Environment]::NewLine+'                            residual = trial: norm = trialNorm')
}
if ($UsePhaseMinimaxRescue) {
    $site='        norm = qr.VectorNorm(residual, 1, count)'
    if ($ReusePhaseResidual) {$site='            norm = qr.VectorNorm(residual, 1, count)'}
    $scope=@'
        Dim phaseUse As Double, previousPhaseUse As Double, phaseTolerance As Double, previousPassUse As Double
        Dim triedPhaseMinimax As Boolean
        If scaledTrustRegion Then
            previousPassUse = previousPhaseUse: previousPhaseUse = phaseUse
            phaseTolerance = EquilibriumTolerance(mHybridAbsoluteTolerance, mHybridRelativeTolerance)
            phaseUse = mLastNorm
            For i = mGaugeStart To mDegreeCount: phaseUse = GeomMax(phaseUse, Abs(residual(i))): Next i
            If phaseTolerance > 0# Then phaseUse = phaseUse / phaseTolerance
        End If
'@
    if ($ReusePhaseResidual) {$site += "`n        End If"}
    $phase=Set-TestPhaseSource $phase $site ($site+[Environment]::NewLine+$scope)
    $site='        restoredRadius = radius'
    $rescue=@'
        If scaledTrustRegion And pass >= 6 And Not triedPhaseMinimax And usedAnalytic Then
            If phaseUse > 1# And phaseUse <= 2# And phaseUse >= 0.95 * previousPassUse Then
                triedPhaseMinimax = True
                Dim rescued As Boolean, channelMinimax As Long
                rescued = TestTryPhaseMinimax(solution, plane, pivot, offset, area, length, centered, width, radius, _
                    matrix, diagonal, residual, phaseTolerance, qr)
                channelMinimax = FreeFile
                Open ThisWorkbook.Path & "\TestPhaseMinimax.csv" For Append As #channelMinimax
                Write #channelMinimax, EquationContext, pass, phaseUse, radius, Abs(CLng(rescued))
                Close #channelMinimax
                If rescued Then TryProjectedSectionCorrection = True: Exit Function
            End If
        End If
'@
    $phase=Set-TestPhaseSource $phase $site ($rescue+[Environment]::NewLine+$site)
}
if ($modifyPhase) {
    $Source=$Source.Substring(0,$begin)+$phase+$Source.Substring($end)
}
if ($UsePhaseMinimaxRescue) {
    $Source += [Environment]::NewLine+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'PhaseMinimaxRescue.txt'))
}
$Source + [Environment]::NewLine + @'
' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает накопленные счётчики для сравнения до и после одной попытки, без чтения поля.
Friend Sub TestReadPhaseCorrectionProfile(ByRef counts() As Long, ByRef seconds() As Double)
    ReDim counts(1 To 4), seconds(1 To 2)
    counts(1) = mTestPhaseTangents: counts(2) = mTestPhaseDifferences
    counts(3) = mTestProfileMatrices: counts(4) = mTestProfileResiduals
    seconds(1) = mTestProfileMatrixSeconds: seconds(2) = mTestProfileResidualSeconds
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает номер последнего открытого контекста после выхода из поправки.
Friend Property Get TestPhaseProfileContext() As Long
    TestPhaseProfileContext = mEquationContext
End Property
'@
