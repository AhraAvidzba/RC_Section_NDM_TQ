# -------------------- ДЛЯ ТЕСТОВ --------------------
# Подключает аналитическую производную только к гладкому однократному шагу ASD.
param(
    [Parameter(Mandatory)][System.Collections.IDictionary]$Sources,
    [switch]$Benchmark
)

function Edit-Unique([string]$Text, [string]$Site, [string]$Replacement) {
    if ($Text.Split([string[]]@($Site), [StringSplitOptions]::None).Length -ne 2) {
        throw "Недоступна точка проверки градиента необратимых деформаций: $Site"
    }
    return $Text.Replace($Site, $Replacement.Replace("`r`n", "`n"))
}

$name = 'CCoupledASDTangent'
$text = $Sources[$name].Replace("`r`n", "`n")
$site = 'Optional ByVal compression As Boolean = True, Optional ByVal tensionActivation As Boolean = False) As Boolean'
$header = 'Optional ByVal compression As Boolean = True, Optional ByVal tensionActivation As Boolean = False, Optional ByVal testSmoothMargin As Double = 0#) As Boolean'
$text = Edit-Unique $text $site $header
$site = '    CoupledStressInvariants trial, trace, q, values(1), values(2), values(3)' + "`n" + '    For i = 1 To 3: identity(i, i) = 1#: Next i'
$guard = @'
    CoupledStressInvariants trial, trace, q, values(1), values(2), values(3)
    If testSmoothMargin > 0# Then
        ' Оставляем разностную производную, если исходное возмущение может перейти через границу спектра.
        Dim stressMargin As Double
        stressMargin = testSmoothMargin * (2# * mG + Abs(mLame))
        If compression Then
            For i = 1 To 3
                If Abs(values(i)) <= stressMargin Then Exit Function
            Next i
        ElseIf Abs(values(1) - mTension.StressFloor) <= stressMargin Then
            Exit Function
        End If
    End If
    For i = 1 To 3: identity(i, i) = 1#: Next i
'@
$Sources[$name] = Edit-Unique $text $site $guard

$Sources['CCoupledASDFlow'] += "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает производную активной координаты без замыкания и без разностного резерва внутри вызова.
Friend Function TestReadSmoothArcCoordinate(ByRef strain() As Double, ByRef prior() As Double, _
        ByRef effective() As Double, ByVal oldValue As Double, ByVal compression As Boolean, ByRef value As Double, _
        ByRef gradient() As Double, ByVal perturbation As Double) As Boolean
    If mTangent Is Nothing Or Not mNativeSingleUpdate Then Exit Function
    TestReadSmoothArcCoordinate = mTangent.TryReadCoordinateDrive(strain, prior, effective, oldValue, _
        value, gradient, True, compression, testSmoothMargin:=perturbation)
End Function
'@

$Sources['CCoupledConcreteResponse'] += "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Производная квадрата необратимого приращения использует уже проверенное пробное состояние.
Friend Function TestTryIrreversibleArcGradient(ByVal point As Long, ByRef strain() As Double, _
        ByVal oldT As Double, ByVal oldC As Double, ByVal newT As Double, ByVal newC As Double, _
        ByRef gradient() As Double, ByVal perturbation As Double) As Boolean
    If mGuideIntegration Or mASDFlow Is Nothing Then Exit Function
    Dim dT As Double, dC As Double
    dT = newT - oldT: dC = newC - oldC
    If dT < 0# Or dC < 0# Then Exit Function
    Const HISTORY_SWITCH_MARGIN As Double = 0.000000001
    If (dT > 0# And dT <= HISTORY_SWITCH_MARGIN) Or (dC > 0# And dC <= HISTORY_SWITCH_MARGIN) Then Exit Function
    Dim prior(1 To 6) As Double, effective(1 To 6) As Double, tangentT(1 To 6) As Double, tangentC(1 To 6) As Double
    Dim value As Double, i As Long
    For i = 1 To 6
        prior(i) = mHistory(point, mCommitted).strain(i): effective(i) = mHistory(point, mCommitted).effective(i)
    Next i
    If dT > 0# Then
        If Not mASDFlow.TestReadSmoothArcCoordinate(strain, prior, effective, oldT, False, value, tangentT, perturbation) Then Exit Function
        If Abs(value - newT) > 0.000000000001 Then Exit Function
    End If
    If dC > 0# Then
        If Not mASDFlow.TestReadSmoothArcCoordinate(strain, prior, effective, oldC, True, value, tangentC, perturbation) Then Exit Function
        If Abs(value - newC) > 0.000000000001 Then Exit Function
    End If
    For i = 1 To 6: gradient(i) = dT * tangentT(i) + dC * tangentC(i): Next i
    TestTryIrreversibleArcGradient = True
End Function
'@

$name = 'CCoupledReinforcedResponse'
$text = $Sources[$name].Replace("`r`n", "`n")
$site = 'Option Explicit'
$text = Edit-Unique $text $site ($site + "`n" + 'Private mTestCenteredArc As Boolean' + "`n" + 'Private mTestAnalyticalArcCount As Long, mTestCenteredArcCount As Long')
$site = '    Const H As Double = 0.0000000002' + "`n" + '    Dim trial(1 To 6) As Double'
$hook = @'
    Const H As Double = 0.0000000002
    If Not mTestCenteredArc Then
        If mCriterionConcrete.TestTryIrreversibleArcGradient(point, strain, oldT, oldC, newT, newC, gradient, 2# * H) Then
            mTestAnalyticalArcCount = mTestAnalyticalArcCount + 1
            Exit Function
        End If
    End If
    mTestCenteredArcCount = mTestCenteredArcCount + 1
    Dim trial(1 To 6) As Double
'@
$Sources[$name] = (Edit-Unique $text $site $hook) + "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выбирает способ чтения производной и обнуляет счётчики сравнительной пробы.
Friend Sub TestSetCenteredArc(ByVal centered As Boolean)
    mTestCenteredArc = centered
    mTestAnalyticalArcCount = 0: mTestCenteredArcCount = 0
End Sub

Friend Sub TestAddArcGradientCounts(ByRef analytical As Long, ByRef centered As Long)
    analytical = analytical + mTestAnalyticalArcCount
    centered = centered + mTestCenteredArcCount
End Sub
'@

$Sources['CCoupledASDMaterialArc'] += "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
Friend Sub TestSetCenteredArc(ByVal centered As Boolean)
    Dim side As Long
    For side = -1 To 1: mStations(side).TestSetCenteredArc centered: Next side
End Sub

Friend Sub TestReadArcGradientCounts(ByRef analytical As Long, ByRef centered As Long)
    Dim side As Long
    analytical = 0: centered = 0
    For side = -1 To 1: mStations(side).TestAddArcGradientCounts analytical, centered: Next side
End Sub
'@
if ($Benchmark) {
    $name = 'CCoupledFieldContinuation'
    $text = $Sources[$name].Replace("`r`n", "`n")
    $site = '        predictedArc = path.Measure(forecast, False, unused)'
    $text = Edit-Unique $text $site ($site + "`n" + '        TestCompareArcGradient path, forecast, width')
    $Sources[$name] = $text + "`n" + (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestMaterialArcGradient.txt') -Raw -Encoding UTF8)
} else {
    $name = 'CCoupledFieldContinuation'
    $text = $Sources[$name].Replace("`r`n", "`n")
    $site = '    Open ThisWorkbook.Path & "\TestWindowMaterialContinuation.csv" For Append As #channel'
    $counts = @'
    Dim testAnalyticalCount As Long, testCenteredCount As Long
    If Not material Is Nothing Then material.TestReadArcGradientCounts testAnalyticalCount, testCenteredCount
'@
    $text = Edit-Unique $text $site ($counts + "`n" + $site)
    $site = '        Abs(CLng(triedSeed)), trialCalls, trialNorm, acceptedVia, current, started, mBudget.ElapsedSeconds'
    $Sources[$name] = Edit-Unique $text $site ($site + ', testAnalyticalCount, testCenteredCount')
}
