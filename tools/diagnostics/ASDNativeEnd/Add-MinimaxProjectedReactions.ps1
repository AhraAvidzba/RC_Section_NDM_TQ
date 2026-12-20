# ДЛЯ ТЕСТОВ. Проверяет реакции связей по максимальному остатку с неизменным полем деформаций.
param([Parameter(Mandatory)][string]$Source)

$Source = $Source.Replace("`r`n", "`n")
function Replace-Point([string]$Code, [string]$Marker, [string]$Replacement) {
    $Marker = $Marker.Replace("`r`n", "`n")
    if ($Code.Split([string[]]@($Marker), [StringSplitOptions]::None).Length -ne 2) {
        throw "Неоднозначная точка проверки реакций: $Marker"
    }
    return $Code.Replace($Marker, $Replacement.Replace("`r`n", "`n"))
}

$Source = Replace-Point $Source 'Private mColumns As Long, mForceTolerance As Double, mControlTolerance As Double' @'
Private mColumns As Long, mForceTolerance As Double, mControlTolerance As Double
Private mTestReactionColumns() As Double
'@
$Source = Replace-Point $Source '    Set mReaction = New CCoupledNullSpace' @'
    mTestReactionColumns = coupling
    Set mReaction = New CCoupledNullSpace
'@
$Source = Replace-Point $Source '        For j = 1 To mGauges: full(mPhysical + j) = full(mPhysical + j) - coefficients(j): Next j' @'
        For j = 1 To mGauges: full(mPhysical + j) = full(mPhysical + j) - coefficients(j): Next j
        If mAcceptanceRadius > 0# Then
            Dim tolerance As Double, extra() As Double
            If mOwner.ReadProjectedEquilibriumBounds(full, mAcceptanceRadius, tolerance) Then
                For i = 1 To mPhysical
                    For j = 1 To mGauges
                        physical(i) = physical(i) - mTestReactionColumns(j, i) * coefficients(j)
                    Next j
                Next i
                If TestFitProjectedReactions(physical, tolerance, extra, "Восстановление") Then
                    For j = 1 To mGauges: full(mPhysical + j) = full(mPhysical + j) + extra(j): Next j
                End If
            End If
        End If
'@
$Source = Replace-Point $Source '        mLastAccepted = (mLastAccepted And maximum <= tolerance And Abs(residual(rows)) <= 1#)' @'
        mLastAccepted = (mLastAccepted And Abs(residual(rows)) <= 1#)
        If mLastAccepted And maximum > tolerance Then
            Dim projectedWeak() As Double, projectedExtra() As Double
            ReDim projectedWeak(1 To mPhysical)
            For row = 1 To mPhysical: projectedWeak(row) = residual(row) * mForceTolerance: Next row
            mLastAccepted = TestFitProjectedReactions(projectedWeak, tolerance, projectedExtra, "Допуск")
        End If
'@
$Source += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Изменяет только четыре реакции. Итоговое поле проверяется обычными полными уравнениями.
Private Function TestFitProjectedReactions(ByRef weak() As Double, ByVal tolerance As Double, ByRef extra() As Double, _
        ByVal operation As String) As Boolean
    Dim i As Long, j As Long, maximum As Double
    For i = 1 To mPhysical: maximum = GeomMax(maximum, Abs(weak(i))): Next i
    If maximum <= tolerance Or tolerance <= 0# Or mOwner.WallTimeExpired Then Exit Function
    Dim widths() As Double, optimum As Double, value As Double, actual As Double, fitted As Boolean
    Dim optimizer As New CCoupledMinimaxStep, channel As Long
    ReDim widths(1 To mGauges)
    For j = 1 To mGauges: widths(j) = -1#: Next j
    fitted = optimizer.TryMinimize(mTestReactionColumns, weak, widths, extra, optimum)
    actual = maximum
    If fitted Then
        actual = 0#
        For i = 1 To mPhysical
            value = weak(i)
            For j = 1 To mGauges: value = value + mTestReactionColumns(j, i) * extra(j): Next j
            actual = GeomMax(actual, Abs(value))
        Next i
    End If
    TestFitProjectedReactions = (fitted And actual <= tolerance And Not mOwner.WallTimeExpired)
    channel = FreeFile
    Open ThisWorkbook.Path & "\TestMinimaxProjectedReactions.tsv" For Append As #channel
    Print #channel, operation & vbTab & mOwner.AcceptedRevision & vbTab & maximum / tolerance & vbTab & actual / tolerance & vbTab & _
        Abs(CLng(TestFitProjectedReactions))
    Close #channel
End Function
'@
return $Source
