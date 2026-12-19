# ДЛЯ ТЕСТОВ. Считает сборки и фактическое время коррекции на неизменной фазовой плоскости.
param([Parameter(Mandatory)][string]$Source,[switch]$UseSpectralPhaseTangent,[switch]$UseRectangularPhaseQR)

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
if ($UseRectangularPhaseQR) {
    $begin=$Source.IndexOf('Private Function TryProjectedSectionCorrection(', [StringComparison]::Ordinal)
    if ($begin -lt 0) {throw 'Фазовая поправка отсутствует.'}
    $end=$Source.IndexOf('End Function',$begin,[StringComparison]::Ordinal)
    if ($end -lt 0) {throw 'Не найдена граница фазовой поправки.'}
    $phase=$Source.Substring($begin,$end-$begin)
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
    $Source=$Source.Substring(0,$begin)+$phase+$Source.Substring($end)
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
'@
