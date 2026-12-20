# ДЛЯ ТЕСТОВ. Сверяет прогноз с полными силовыми допусками до проекции нагрузки.
param([Parameter(Mandatory)][string]$Source)
$ErrorActionPreference = 'Stop'
$site = '    If Not mLoadProjection.Prepare(slope, mCoordinateCount - 1) Then Exit Function'
if ([regex]::Matches($Source, [regex]::Escape($site)).Count -ne 1) {
    throw 'Не найдена точка проверки аффинных условий оконного прогноза.'
}
$probe = @'
    Dim testSeedCalls As Long
    If TestAcceptAffineWindowSeed(seed, residual, slope, maximumCalls, solution, testSeedCalls) Then
        mEvaluations = 1 + testSeedCalls: TrySolve = True: Exit Function
    End If
    If maximumCalls <= testSeedCalls Or mWindow.TestHasWindowExpired Then
        mEvaluations = testSeedCalls: Exit Function
    End If
'@
$Source = $Source.Replace($site, $probe.Replace("`r`n", "`n") + "`n" + $site)
$site = '    mEvaluations = 1: mDefect = residual: mInitialNorm = MaximumResidual(residual)'
if ([regex]::Matches($Source, [regex]::Escape($site)).Count -ne 1) {
    throw 'Не найдена точка учёта выполненных проб окна.'
}
$Source = $Source.Replace($site, $site.Replace('mEvaluations = 1:', 'mEvaluations = 1 + testSeedCalls:'))
$Source + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сначала сохраняет уже допустимую нагрузку. Затем проверяет совместную аффинную поправку λ и реакций.
Private Function TestAcceptAffineWindowSeed(ByRef seed() As Double, ByRef residual() As Double, ByRef slope() As Double, _
        ByVal limit As Long, ByRef solution() As Double, ByRef used As Long) As Boolean
    Dim originalNorm As Double: originalNorm = MaximumResidual(residual)
    If mWindow.IsConverged(seed) Then
        solution = seed: mInitialNorm = originalNorm
        TestWriteAffineWindowSeed originalNorm, 0#, 0#, 1
        TestAcceptAffineWindowSeed = True
        Exit Function
    End If
    If limit < 3 Or mWindow.TestHasWindowExpired Then Exit Function
    Dim columns() As Double, matrix() As Double, widths() As Double, correction() As Double
    Dim gauges As Long, rows As Long, i As Long, j As Long, predicted As Double
    Dim optimizer As New CCoupledMinimaxStep
    mWindow.TestCopyWindowReactionColumns columns
    gauges = UBound(columns, 1): rows = UBound(residual)
    ReDim matrix(1 To 1 + gauges, 1 To rows), widths(1 To 1 + gauges)
    For j = 1 To UBound(widths): widths(j) = -1#: Next j ' Аффинные координаты не входят в физический радиус.
    For i = 1 To rows: matrix(1, i) = slope(i): Next i
    For i = 1 To UBound(columns, 2)
        For j = 1 To gauges: matrix(1 + j, i) = columns(j, i): Next j
    Next i
    If Not optimizer.TryMinimize(matrix, residual, widths, correction, predicted) Then Exit Function
    If mWindow.TestHasWindowExpired Then Exit Function
    Dim candidate() As Double, checked() As Double, unused() As Double, ready As Boolean
    candidate = seed: candidate(UBound(candidate)) = candidate(UBound(candidate)) + correction(1)
    used = 1
    If mWindow.TryEvaluate(candidate, False, checked, unused) Then ready = mWindow.IsConverged(candidate)
    TestWriteAffineWindowSeed originalNorm, predicted, correction(1), 2 * Abs(CLng(ready))
    If Not ready Then Exit Function
    solution = candidate: mInitialNorm = originalNorm
    TestAcceptAffineWindowSeed = True
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет оценки для точного прогноза и поправки нагрузки без изменения поля.
Private Sub TestWriteAffineWindowSeed(ByVal before As Double, ByVal predicted As Double, ByVal shift As Double, ByVal status As Long)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestAffineWindowSeed.csv" For Append As #channel
    Write #channel, before, predicted, shift, status
    Close #channel
End Sub
'@
