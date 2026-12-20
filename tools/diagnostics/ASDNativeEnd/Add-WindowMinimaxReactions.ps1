# ДЛЯ ТЕСТОВ. Сверяет допустимость оконного поля при восстановлении линейных реакций.
param(
    [Parameter(Mandatory)][string]$Window,
    [Parameter(Mandatory)][string]$Equations
)

function Replace-WindowReactionSite([string]$Source, [string]$Before, [string]$After) {
    if ([regex]::Matches($Source, [regex]::Escape($Before)).Count -ne 1) {
        throw "Не найдена единственная точка оконной проверки реакций: $Before"
    }
    return $Source.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Window = $Window.Replace("`r`n", "`n")
$Equations = $Equations.Replace("`r`n", "`n")
$Window = Replace-WindowReactionSite $Window 'Private mPureLoadCoordinate As Boolean' @'
Private mPureLoadCoordinate As Boolean
Private mTestWindowResidual() As Double
'@
$Window = Replace-WindowReactionSite $Window '    mLastPoint = coordinates: mLastReady = True' @'
    mTestWindowResidual = residual
    mLastPoint = coordinates: mLastReady = True
'@
$Window = Replace-WindowReactionSite $Window '    IsConverged = (mMechanicalNorm * mForceTolerance <= tolerance)' @'
    IsConverged = (mMechanicalNorm * mForceTolerance <= tolerance)
    If Not IsConverged Then IsConverged = mEquations.TestWindowReactionFits(mTestWindowResidual, tolerance)
'@

$Equations = Replace-WindowReactionSite $Equations 'Private mTestReactionColumns() As Double' @'
Private mTestReactionColumns() As Double, mTestProjectorNorm() As Double
'@
$Equations = Replace-WindowReactionSite $Equations '    Prepare = True' @'
    ReDim mTestProjectorNorm(1 To mPhysical)
    For i = 1 To mPhysical
        For j = 1 To mPhysical: mTestProjectorNorm(i) = mTestProjectorNorm(i) + Abs(mProjector(i, j)): Next j
    Next i
    Prepare = True
'@
$Equations += @'

' Остаток после любых реакций имеет ту же ортогональную проекцию.
' Если |(Pr)_i| > допуск * ||P_i||_1, никакой подбор реакций данного поля не поможет.
Friend Function TestWindowReactionFits(ByRef residual() As Double, ByVal tolerance As Double) As Boolean
    Dim physical() As Double, i As Long, extra() As Double, maximum As Double
    For i = mPhysical + 1 To UBound(residual)
        If Abs(residual(i)) * mForceTolerance > tolerance Then Exit Function
    Next i
    ReDim physical(1 To mPhysical)
    For i = 1 To mPhysical
        physical(i) = residual(i) * mForceTolerance
        If Abs(physical(i)) > (1# + 0.0000000001) * tolerance * mTestProjectorNorm(i) Then Exit Function
        maximum = GeomMax(maximum, Abs(physical(i)))
    Next i
    If maximum <= tolerance Then
        TestWindowReactionFits = True
    Else
        TestWindowReactionFits = TestFitProjectedReactions(physical, tolerance, extra, "Оконный допуск")
    End If
End Function
'@

return @{ Window = $Window; Equations = $Equations }
