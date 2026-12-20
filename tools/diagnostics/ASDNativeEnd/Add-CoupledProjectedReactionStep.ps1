# ДЛЯ ТЕСТОВ. Вводит четыре реакции как свободные неизвестные линейной поправки.
param([Parameter(Mandatory)][string]$Hybrid, [Parameter(Mandatory)][string]$Equations)

function Replace-Point([string]$Code, [string]$Marker, [string]$Replacement) {
    $Marker = $Marker.Replace("`r`n", "`n")
    if ($Code.Split([string[]]@($Marker), [StringSplitOptions]::None).Length -ne 2) {
        throw "Неоднозначная точка минимаксной поправки реакций: $Marker"
    }
    return $Code.Replace($Marker, $Replacement.Replace("`r`n", "`n"))
}

$Hybrid = $Hybrid.Replace("`r`n", "`n")
$Equations = $Equations.Replace("`r`n", "`n")
$start = $Hybrid.IndexOf('Friend Function TrySolveMinimaxReserve(', [StringComparison]::Ordinal)
if ($start -lt 0) { throw 'Минимаксная поправка не найдена.' }
$body = $Hybrid.Substring($start)
$body = Replace-Point $body '    Dim plane() As Double, boundary(1 To 1) As Double' @'
    Dim plane() As Double, boundary(1 To 1) As Double, projected As CCoupledProjectedEquations
    If Not requireNonnegativeLast And TypeOf equations Is CCoupledProjectedEquations Then Set projected = equations
'@
$body = Replace-Point $body @'
        before = 0#
        For i = 1 To residualCount: before = GeomMax(before, Abs(residual(i))): Next i
'@ @'
        If projected Is Nothing Then
            before = 0#
            For i = 1 To residualCount: before = GeomMax(before, Abs(residual(i))): Next i
        Else
            before = projected.TestMinimizeReactionNorm(residual)
        End If
'@
$body = Replace-Point $body @'
        Else
            If Not lp.TryMinimize(matrix, residual, widths, movement, predicted) Then mStopCode = 3: Exit Do
        End If
'@ @'
        ElseIf projected Is Nothing Then
            If Not lp.TryMinimize(matrix, residual, widths, movement, predicted) Then mStopCode = 3: Exit Do
        Else
            If Not projected.TestMinimizeWithGaugeReactions(lp, matrix, residual, widths, movement, predicted) Then mStopCode = 3: Exit Do
        End If
'@
$body = Replace-Point $body @'
                after = 0#
                For i = 1 To residualCount: after = GeomMax(after, Abs(nextResidual(i))): Next i
'@ @'
                If projected Is Nothing Then
                    after = 0#
                    For i = 1 To residualCount: after = GeomMax(after, Abs(nextResidual(i))): Next i
                Else
                    after = projected.TestMinimizeReactionNorm(nextResidual)
                End If
'@
$Hybrid = $Hybrid.Substring(0, $start) + $body

$Equations += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Реакции входят только в слабые строки и свободны внутри доверительной области деформаций.
Friend Function TestMinimizeWithGaugeReactions(ByVal optimizer As CCoupledMinimaxStep, ByRef matrix() As Double, _
        ByRef residual() As Double, ByRef widths() As Double, ByRef movement() As Double, ByRef predicted As Double) As Boolean
    If mOwner.WallTimeExpired Then Exit Function
    Dim extended() As Double, limits() As Double, i As Long, j As Long
    ReDim extended(1 To mColumns + mGauges, 1 To UBound(residual)), limits(1 To mColumns + mGauges)
    For j = 1 To mColumns
        limits(j) = widths(j)
        For i = 1 To UBound(residual): extended(j, i) = matrix(j, i): Next i
    Next j
    For j = 1 To mGauges
        limits(mColumns + j) = -1#
        For i = 1 To mPhysical: extended(mColumns + j, i) = mTestReactionColumns(j, i) / mForceTolerance: Next i
    Next j
    If Not optimizer.TryMinimize(extended, residual, limits, movement, predicted) Then Exit Function
    ReDim Preserve movement(1 To mColumns)
    TestMinimizeWithGaugeReactions = True
End Function

' Сопоставляет две фактические пробы по норме после восстановления линейных реакций.
Friend Function TestMinimizeReactionNorm(ByRef residual() As Double) As Double
    Dim weak() As Double, widths() As Double, extra() As Double, i As Long, maximum As Double, other As Double, optimum As Double
    ReDim weak(1 To mPhysical), widths(1 To mGauges)
    For i = 1 To mPhysical
        weak(i) = residual(i) * mForceTolerance
        maximum = GeomMax(maximum, Abs(residual(i)))
    Next i
    For i = mPhysical + 1 To UBound(residual): other = GeomMax(other, Abs(residual(i))): Next i
    If maximum > other And Not mOwner.WallTimeExpired Then
        For i = 1 To mGauges: widths(i) = -1#: Next i
        Dim optimizer As New CCoupledMinimaxStep
        If optimizer.TryMinimize(mTestReactionColumns, weak, widths, extra, optimum) Then maximum = optimum / mForceTolerance
    End If
    TestMinimizeReactionNorm = GeomMax(maximum, other)
End Function
'@
return @{ Hybrid = $Hybrid; Equations = $Equations }
