# ДЛЯ ТЕСТОВ. Находит малую поправку до допустимой полосы исходных уравнений.
param([Parameter(Mandatory)][string]$Source)
$ErrorActionPreference = 'Stop'

$site = '    If maximumCalls <= testSeedCalls Or mWindow.TestHasWindowExpired Then'
if ([regex]::Matches($Source, [regex]::Escape($site)).Count -ne 1) {
    throw 'Не найдена точка подключения допустимой оконной поправки.'
}
$probe = @'
    If maximumCalls > testSeedCalls + 1 Then
        If TestClosestFeasibleWindowSeed(seed, residual, matrix, solution, testSeedCalls) Then
            mEvaluations = 1 + testSeedCalls: TrySolve = True: Exit Function
        End If
    End If
'@
$Source = $Source.Replace($site, $probe.Replace("`r`n", "`n") + "`n" + $site)
$Source + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Минимизирует изменение поля после снятия недопустимой части силовой невязки.
' Реакции и λ участвуют в ограничениях равновесия и свободны от штрафа поля.
Private Function TestClosestFeasibleWindowSeed(ByRef seed() As Double, ByRef residual() As Double, _
        ByRef tangent() As Double, ByRef solution() As Double, ByRef used As Long) As Boolean
    Const TARGET As Double = 0.999, WIDTH As Double = 0.15
    If mWindow.TestHasWindowExpired Then Exit Function
    Dim originalNorm As Double, slack As Double, penalty As Double
    originalNorm = MaximumResidual(residual): slack = originalNorm - TARGET
    If slack <= 0.00000001 Then Exit Function
    penalty = 1# / GeomMin(1#, slack)
    Dim coordinates As Long, fields As Long, gauges As Long, total As Long, rows As Long
    Dim i As Long, j As Long, count As Long, row As Long, reaction() As Double, fieldsWidth() As Double
    coordinates = UBound(seed): fields = coordinates - 1: rows = UBound(residual)
    mWindow.TestCopyWindowReactionColumns reaction
    gauges = UBound(reaction, 1): total = coordinates + gauges + 2
    ReDim fieldsWidth(1 To fields)
    For j = 1 To fields: fieldsWidth(j) = WIDTH: Next j
    Dim geometry() As Double, geometryBounds() As Double, objective() As Double, cost(1 To 1) As Double
    If Not mWindow.TryLinearize(seed, fieldsWidth, geometry, geometryBounds, count) Then Exit Function
    Dim planes() As Double, bounds() As Double, widths() As Double, slackIndex As Long, sizeIndex As Long
    slackIndex = total - 1: sizeIndex = total
    ReDim planes(1 To total, 1 To count + 2 * fields + 2 * rows), bounds(1 To UBound(planes, 2))
    ReDim objective(1 To total, 1 To 1), widths(1 To total)
    cost(1) = penalty * slack: objective(slackIndex, 1) = -penalty: objective(sizeIndex, 1) = 1#
    For j = 1 To fields: widths(j) = WIDTH: Next j
    For j = coordinates To coordinates + gauges: widths(j) = -1#: Next j
    widths(slackIndex) = slack: widths(sizeIndex) = WIDTH
    For i = 1 To count
        bounds(i) = geometryBounds(i)
        For j = 1 To fields: planes(j, i) = geometry(j, i): Next j
    Next i
    For j = 1 To fields
        count = count + 1: planes(j, count) = 1#: planes(sizeIndex, count) = -1#
        count = count + 1: planes(j, count) = -1#: planes(sizeIndex, count) = -1#
    Next j
    For i = 1 To rows
        row = count + i
        bounds(row) = originalNorm - residual(i): bounds(row + rows) = originalNorm + residual(i)
        For j = 1 To coordinates
            planes(j, row) = tangent(j, i): planes(j, row + rows) = -tangent(j, i)
        Next j
        If i <= UBound(reaction, 2) Then
            For j = 1 To gauges
                planes(coordinates + j, row) = reaction(j, i)
                planes(coordinates + j, row + rows) = -reaction(j, i)
            Next j
        End If
        planes(slackIndex, row) = 1#: planes(slackIndex, row + rows) = 1#
    Next i
    count = count + 2 * rows
    Dim optimizer As New CCoupledMinimaxStep, correction() As Double, score As Double
    If Not optimizer.TryMinimizeConstrained(objective, cost, widths, planes, bounds, count, correction, score) Then Exit Function
    If mWindow.TestHasWindowExpired Then Exit Function
    Dim trial() As Double, checked() As Double, unused() As Double, ready As Boolean
    trial = seed
    For j = 1 To coordinates: trial(j) = seed(j) + correction(j): Next j
    used = used + 1
    If mWindow.TryEvaluate(trial, False, checked, unused) Then ready = mWindow.IsConverged(trial)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestClosestFeasibleWindowSeed.csv" For Append As #channel
    Write #channel, originalNorm, slack - correction(slackIndex), correction(sizeIndex), correction(coordinates), Abs(CLng(ready))
    Close #channel
    If Not ready Then Exit Function
    solution = trial: mInitialNorm = originalNorm
    TestClosestFeasibleWindowSeed = True
End Function
'@
