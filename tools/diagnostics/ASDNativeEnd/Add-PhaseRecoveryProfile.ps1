# ДЛЯ ТЕСТОВ. Меряет время проверок и запасных продолжений после пробной поправки.
param([Parameter(Mandatory)][string]$Source, [switch]$ForceSolver, [switch]$PreferTrustBeforeAlternative)

if ($ForceSolver) {
    $Newton = $Source.Replace("`r`n", "`n")
    $force = @'
    TryStep = SolveStep(load, 0#, absoluteTolerance, relativeTolerance, maxIterations, _
        initialField:=initialField, retainDirectProof:=retainDirectProof)
    If Not TryStep Then TryStep = TrySubspaceForceRecovery(load, absoluteTolerance, relativeTolerance, maxIterations, _
        initialField:=initialField, retainDirectProof:=retainDirectProof)
    If Not TryStep And Not IsMissing(fallbackField) Then TryStep = TryAlternativeForceField(load, fallbackField, _
        absoluteTolerance, relativeTolerance, maxIterations, retainDirectProof)
    If Not TryStep Then TryStep = TryForceTrustRecovery(load, absoluteTolerance, relativeTolerance, maxIterations, _
        initialField:=initialField, retainDirectProof:=retainDirectProof)
'@
    $timed = @'
    Dim testMeasure As Boolean, testTimes(1 To 4) As Double, testCalls(1 To 4) As Long, testStage As Double, testSuccess As Long
    testMeasure = Not IsMissing(fallbackField)
    If testMeasure Then testStage = Timer
    TryStep = SolveStep(load, 0#, absoluteTolerance, relativeTolerance, maxIterations, _
        initialField:=initialField, retainDirectProof:=retainDirectProof)
    If testMeasure Then
        testTimes(1) = PerformanceElapsedSeconds(testStage): testCalls(1) = mHybridEvaluations
        If TryStep Then testSuccess = 1
    End If
    If Not TryStep Then
        If testMeasure Then testStage = Timer
        TryStep = TrySubspaceForceRecovery(load, absoluteTolerance, relativeTolerance, maxIterations, _
            initialField:=initialField, retainDirectProof:=retainDirectProof)
        If testMeasure Then
            testTimes(2) = PerformanceElapsedSeconds(testStage): testCalls(2) = mHybridEvaluations
            If TryStep Then testSuccess = 2
        End If
    End If
    If Not TryStep And Not IsMissing(fallbackField) Then
        testStage = Timer
        TryStep = TryAlternativeForceField(load, fallbackField, absoluteTolerance, relativeTolerance, maxIterations, retainDirectProof)
        testTimes(3) = PerformanceElapsedSeconds(testStage): testCalls(3) = mHybridEvaluations
        If TryStep Then testSuccess = 3
    End If
    If Not TryStep Then
        If testMeasure Then testStage = Timer
        TryStep = TryForceTrustRecovery(load, absoluteTolerance, relativeTolerance, maxIterations, _
            initialField:=initialField, retainDirectProof:=retainDirectProof)
        If testMeasure Then
            testTimes(4) = PerformanceElapsedSeconds(testStage): testCalls(4) = mHybridEvaluations
            If TryStep Then testSuccess = 4
        End If
    End If
    If testMeasure Then TestLogRisingForceCost testTimes, testCalls, testSuccess
'@
    $force = $force.Replace("`r`n", "`n")
    if ($Newton.Split([string[]]@($force), [StringSplitOptions]::None).Length -ne 2) {
        throw 'Не найдена единственная последовательность силовых поправок.'
    }
    $timed = $timed.Replace("`r`n", "`n")
    if ($PreferTrustBeforeAlternative) {
        $alternative = $timed.IndexOf('    If Not TryStep And Not IsMissing(fallbackField) Then')
        $trust = $timed.IndexOf("    If Not TryStep Then`n        If testMeasure Then testStage = Timer`n        TryStep = TryForceTrustRecovery")
        $finish = $timed.IndexOf('    If testMeasure Then TestLogRisingForceCost')
        if ($alternative -lt 0 -or $trust -le $alternative -or $finish -le $trust) {
            throw 'Не найдены блоки перестановки силового резерва.'
        }
        # Основной прогноз и субпространственная поправка сохраняют приоритет.
        $timed = $timed.Substring(0, $alternative) + $timed.Substring($trust, $finish - $trust) +
            $timed.Substring($alternative, $trust - $alternative) + $timed.Substring($finish)
    }
    $Newton = $Newton.Replace($force, $timed)
    $Newton += "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Счётчики гибридных вызовов читаются после каждого этапа и могут включать предыдущую попытку.
Private Sub TestLogRisingForceCost(ByRef times() As Double, ByRef calls() As Long, ByVal success As Long)
    Dim output As Long: output = FreeFile
    Open ThisWorkbook.Path & "\TestRisingForceCost.tsv" For Append As #output
    Print #output, mAcceptedRevision & vbTab & success & vbTab & times(1) & vbTab & times(2) & vbTab & times(3) & _
        vbTab & times(4) & vbTab & calls(1) & vbTab & calls(2) & vbTab & calls(3) & vbTab & calls(4)
    Close #output
End Sub
'@
    return $Newton
}

$Source = $Source.Replace("`r`n", "`n")
$procedures = [ordered]@{
    TryLocateMaterialCrossing = 'factor'
    TryAdvanceCompression = 'factor'
    TryResolveFieldTurn = 'found'
    TryKeepRisingPath = 'found'
    TryForwardSecant = 'found'
    TryExtendMaterialStep = 'found'
    TryCandidateMaterialEvent = 'factor'
    CacheTrialPrefix = '0#'
}

foreach ($name in $procedures.Keys) {
    $pattern = "(?ms)^(?<signature>Private (?<kind>Function|Sub) $name\(.*?\)(?: As Boolean)?)`n.*?^End \k<kind>$"
    $matches = [regex]::Matches($Source, $pattern)
    if ($matches.Count -ne 1) { throw "Не найдена единственная процедура профиля $name." }
    $procedure = $matches[0]
    $signature = $procedure.Groups['signature'].Value
    $kind = $procedure.Groups['kind'].Value
    $arguments = [regex]::Matches($signature, '\bBy(?:Val|Ref)\s+(\w+)') | ForEach-Object { $_.Groups[1].Value }
    $core = "TestRecovery_$name"
    $call = "$core($($arguments -join ', '))"
    $result = 'True'
    if ($kind -eq 'Function') {
        $call = "$name = $call"
        $result = $name
    } else {
        $call = "Call $call"
    }
    $wrapper = @"
$signature
    Dim testStart As Double, testBefore As Long
    testStart = mBudget.ElapsedSeconds: testBefore = mFields.Count
    $call
    TestLogPhaseRecovery "$name", testBefore, testStart, $result, $($procedures[$name])
End $kind
"@
    $body = [regex]::Replace($procedure.Value, "\b$name\b", $core)
    $Source = $Source.Substring(0, $procedure.Index) + $wrapper.Replace("`r`n", "`n") + "`n`n" +
        $body + $Source.Substring($procedure.Index + $procedure.Length)
}

$Source += "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
Private Sub TestLogPhaseRecovery(ByVal name As String, ByVal before As Long, ByVal started As Double, _
        ByVal success As Boolean, ByVal factor As Double)
    Dim stopped As Double: stopped = mBudget.ElapsedSeconds
    If stopped - started < 0.02 Then Exit Sub
    Dim output As Long: output = FreeFile
    Open ThisWorkbook.Path & "\TestPhaseRecovery.tsv" For Append As #output
    Print #output, name & vbTab & before & vbTab & mFields.Count & vbTab & started & vbTab & stopped & _
        vbTab & CLng(success) & vbTab & factor
    Close #output
End Sub
'@
return $Source
