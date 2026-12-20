# ДЛЯ ТЕСТОВ. Измеряет QR и совмещает вычисление точной нормы хвоста с обновлением столбца.
param([Parameter(Mandatory)][string]$Source, [Parameter(Mandatory)][string]$Newton,
      [Parameter(Mandatory)][ValidateSet('Profile','Fused','Audit','Minimax')][string]$Mode,
      [string]$Minimax)

function Replace-Point([string]$Code, [string]$Marker, [string]$Replacement) {
    $Marker = $Marker.Replace("`r`n", "`n")
    if ($Code.Split([string[]]@($Marker), [StringSplitOptions]::None).Length -ne 2) {
        throw "Неоднозначная точка профиля QR: $Marker"
    }
    return $Code.Replace($Marker, $Replacement.Replace("`r`n", "`n"))
}

$Source = $Source.Replace("`r`n", "`n")
$Newton = $Newton.Replace("`r`n", "`n")
$Source = Replace-Point $Source '    mCount = count: mQ = matrix: mQtf = residual: mPivoted = pivotColumns' @'
    Dim testFactorStart As Currency, testPivotStart As Currency
    testFactorStart = TestQrClock()
    mCount = count: mQ = matrix: mQtf = residual: mPivoted = pivotColumns
'@
$Source = Replace-Point $Source '    If Not mPivoted Then FormOrthogonal work '' Регуляризованная поправка читает только R и Q^T*f.' @'
    If Not mPivoted Then FormOrthogonal work ' Регуляризованная поправка читает только R и Q^T*f.
    TestQrRecord 1, testFactorStart
'@
$Source = Replace-Point $Source '        If pivotColumns Then PivotLeastSquaresColumns j, work' @'
        If pivotColumns Then
            testPivotStart = TestQrClock()
            PivotLeastSquaresColumns j, work
            TestQrRecord 2, testPivotStart
        End If
'@

$signature = 'Friend Function TryDampedStep(ByVal parameter As Double, ByRef direction() As Double, ByRef normDerivative As Double) As Boolean'
$start = $Source.IndexOf($signature, [StringComparison]::Ordinal)
$stop = $Source.IndexOf("`nEnd Function", $start, [StringComparison]::Ordinal)
if ($start -lt 0 -or $stop -lt 0) { throw 'Не найдена регуляризованная поправка QR.' }
$body = $Source.Substring($start, $stop - $start).Replace('TryDampedStep', 'TestDampedStepCore').Replace('Friend Function', 'Private Function')
$wrapper = @'
Friend Function TryDampedStep(ByVal parameter As Double, ByRef direction() As Double, ByRef normDerivative As Double) As Boolean
    Dim start As Currency: start = TestQrClock()
    TryDampedStep = TestDampedStepCore(parameter, direction, normDerivative)
    TestQrRecord 3, start
End Function

'@
$Source = $Source.Substring(0, $start) + $wrapper.Replace("`r`n", "`n") + "`n" + $body + $Source.Substring($stop)

if ($Mode -in 'Fused','Audit') {
    $Source = Replace-Point $Source @'
    For i = 1 To count: mColumnOrder(i) = i: Next i
    For j = 1 To count
'@ @'
    For i = 1 To count: mColumnOrder(i) = i: Next i
    Dim testNorms() As Double
    If pivotColumns Then
        ReDim testNorms(1 To count)
        For j = 1 To count
            For i = 1 To mRows: work(i) = mQ(j, i): Next i
            testNorms(j) = VectorNorm(work, 1, mRows)
        Next j
    End If
    For j = 1 To count
'@
    $Source = Replace-Point $Source @'
        If pivotColumns Then
            testPivotStart = TestQrClock()
            PivotLeastSquaresColumns j, work
            TestQrRecord 2, testPivotStart
        End If
        For i = j To mRows: work(i) = mQ(j, i): Next i
        magnitude = VectorNorm(work, j, mRows)
'@ @'
        If pivotColumns Then
            testPivotStart = TestQrClock()
{AUDIT}
            PivotLeastSquaresColumns j, testNorms
            magnitude = testNorms(j)
            TestQrRecord 2, testPivotStart
        Else
            For i = j To mRows: work(i) = mQ(j, i): Next i
            magnitude = VectorNorm(work, j, mRows)
        End If
'@
    $audit = @'
            For k = j To count
                For i = j To mRows: work(i) = mQ(k, i): Next i
                If testNorms(k) <> VectorNorm(work, j, mRows) Then Err.Raise 5, "TestExactQrProfile", "Изменилась норма хвоста QR."
                TestQrNormsChecked = TestQrNormsChecked + 1
            Next k
'@
    $Source = $Source.Replace('{AUDIT}', $(if ($Mode -eq 'Audit') { $audit.Replace("`r`n", "`n") } else { '' }))
    $Source = Replace-Point $Source '                For i = j To mRows: mQ(k, i) = mQ(k, i) - multiplier * mQ(j, i): Next i' @'
                If pivotColumns Then
                    testNorms(k) = TestUpdateAndReadNorm(k, j, multiplier)
                Else
                    For i = j To mRows: mQ(k, i) = mQ(k, i) - multiplier * mQ(j, i): Next i
                End If
'@
    $Source = Replace-Point $Source @'
Private Sub PivotLeastSquaresColumns(ByVal first As Long, ByRef work() As Double)
    Dim column As Long, row As Long, selected As Long, magnitude As Double, largest As Double
    largest = -1#: selected = first
    For column = first To mCount
        For row = first To mRows: work(row) = mQ(column, row): Next row
        magnitude = VectorNorm(work, first, mRows)
'@ @'
Private Sub PivotLeastSquaresColumns(ByVal first As Long, ByRef norms() As Double)
    Dim column As Long, row As Long, selected As Long, magnitude As Double, largest As Double
    largest = -1#: selected = first
    For column = first To mCount
        magnitude = norms(column)
'@
    $Source = Replace-Point $Source '    order = mColumnOrder(first): mColumnOrder(first) = mColumnOrder(selected): mColumnOrder(selected) = order' @'
    value = norms(first): norms(first) = norms(selected): norms(selected) = value
    order = mColumnOrder(first): mColumnOrder(first) = mColumnOrder(selected): mColumnOrder(selected) = order
'@
    # Те же границы, порядок слагаемых и масштабирование, что в штатной VectorNorm.
    $start = $Source.IndexOf('Friend Function VectorNorm(', [StringComparison]::Ordinal)
    $stop = $Source.IndexOf("`nEnd Function", $start, [StringComparison]::Ordinal)
    if ($start -lt 0 -or $stop -lt 0) { throw 'Не найдена норма QR.' }
    $norm = $Source.Substring($start, $stop - $start)
    $norm = $norm.Replace('Friend Function VectorNorm(ByRef values() As Double, ByVal first As Long, ByVal last As Long)',
        'Private Function TestUpdateAndReadNorm(ByVal column As Long, ByVal pivot As Long, ByVal multiplier As Double)')
    $norm = Replace-Point $norm @'
    border = GIANT / (last - first + 1)
    For i = first To last
        magnitude = Abs(values(i))
'@ @'
    border = GIANT / (mRows - pivot)
    mQ(column, pivot) = mQ(column, pivot) - multiplier * mQ(pivot, pivot)
    For i = pivot + 1 To mRows
        mQ(column, i) = mQ(column, i) - multiplier * mQ(pivot, i)
        magnitude = Abs(mQ(column, i))
'@
    $Source += "`n`n' ДЛЯ ТЕСТОВ. Точная норма нового хвоста вычисляется в проходе его обновления.`n" +
        $norm.Replace('VectorNorm', 'TestUpdateAndReadNorm') + "`nEnd Function`n"
}

if ($Mode -eq 'Minimax') {
    $Minimax = $Minimax.Replace("`r`n", "`n")
    $start = $Minimax.IndexOf('Private Function Solve(', [StringComparison]::Ordinal)
    if ($start -lt 0) { throw 'Не найдена минимаксная поправка.' }
    $stop = $Minimax.IndexOf("`nEnd Function", $start, [StringComparison]::Ordinal)
    if ($stop -lt 0) { throw 'Не найден конец минимаксной поправки.' }
    $body = $Minimax.Substring($start, $stop - $start) -creplace '\bSolve\b', 'TestSolveCore'
    $wrapper = @'
Private Function Solve(ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByVal planeCount As Long, _
        ByRef correction() As Double, ByRef predictedNorm As Double, _
        Optional ByVal sufficientNorm As Double = 0#, Optional ByVal resumeTrial As Boolean = False) As Boolean
    Dim started As Currency: started = TestQrClock()
    Solve = TestSolveCore(matrix, residual, widths, planes, bounds, planeCount, correction, predictedNorm, sufficientNorm, resumeTrial)
    TestQrRecord 4, started
End Function

'@
    $Minimax = $Minimax.Substring(0, $start) + $wrapper.Replace("`r`n", "`n") + "`n" + $body + $Minimax.Substring($stop)
    $Minimax = Replace-Point $Minimax '    stalled = mStalledPivots' @'
    Dim selectionStarted As Currency
    stalled = mStalledPivots
'@
    $Minimax = Replace-Point $Minimax '        enter = EnteringColumn(stalled >= 20)' @'
        selectionStarted = TestQrClock()
        enter = EnteringColumn(stalled >= 20)
        TestQrRecord 6, selectionStarted
'@
    $start = $Minimax.IndexOf('Private Sub Pivot(', [StringComparison]::Ordinal)
    $stop = $Minimax.IndexOf("`nEnd Sub", $start, [StringComparison]::Ordinal)
    if ($start -lt 0 -or $stop -lt 0) { throw 'Не найдена перестановка базиса минимакса.' }
    $pivot = $Minimax.Substring($start, $stop - $start)
    $pivot = Replace-Point $pivot '    pivotValue = mColumn(leave): reduced = mCost(enter)' @'
    Dim started As Currency: started = TestQrClock()
    pivotValue = mColumn(leave): reduced = mCost(enter)
'@
    $Minimax = $Minimax.Substring(0, $start) + $pivot + "`n    TestQrRecord 5, started" + $Minimax.Substring($stop)
}

$marker = '        "; force_tangent_hits=" & CStr(mTestForceHits) & "; force_tangent_reads=" & CStr(mTestForceReads)'
$Newton = Replace-Point $Newton $marker ($marker + ' & TestQrProfileText()')
return @{ Factorization = $Source; Newton = $Newton; Minimax = $Minimax }
