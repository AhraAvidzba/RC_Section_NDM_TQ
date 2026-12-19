# ДЛЯ ТЕСТОВ. Сохраняет распределение времени и матрицы доверительных поправок в отдельной книге.
param([Parameter(Mandatory)][string]$Source)

$sourceText=$Source.Replace("`r`n","`n")
$pattern='(?ms)^Private Function TryProjectedSectionCorrection\(.*?^End Function(?=\n|\z)'
$matches=[regex]::Matches($sourceText,$pattern)
if($matches.Count -ne 1) {throw 'Ожидался один фазовый корректор.'}
$original=$matches[0].Value
function Replace-Site([string]$Body,[string]$Anchor,[string]$Replacement) {
    if ($Body.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Ожидалась одна точка измерения. $Anchor"
    }
    $Body.Replace($Anchor,$Replacement.Replace("`r`n","`n"))
}
$anchor='    Dim restoredRadius As Double, usedAnalytic As Boolean'
$body=Replace-Site $original $anchor ($anchor+"`n"+@'
    Static testSequence As Long, testSamples As Long
    Dim testAt As Double, testTangentTime As Double, testFactorTime As Double, testStepTime As Double, testReadTime As Double
    Dim testOK As Boolean, testReadOK As Boolean, testParameter As Double, testChannel As Long
    Dim testSample As Boolean, testProfile As Boolean
    testProfile = Not mWallBudget Is Nothing
'@)
$anchor='        usedAnalytic = False'
$body=Replace-Site $body $anchor ('        If testProfile Then testAt = mWallBudget.ElapsedSeconds'+"`n"+$anchor)
$anchor='        qr.Factor matrix, residual, count, True'
$body=Replace-Site $body $anchor (@'
        If testProfile Then
            testTangentTime = mWallBudget.ElapsedSeconds - testAt
            testAt = mWallBudget.ElapsedSeconds
        End If
'@+"`n"+$anchor+"`n"+'        If testProfile Then testFactorTime = mWallBudget.ElapsedSeconds - testAt')
$anchor='            If Not qr.TryLeastSquaresRadius(radius, damping, movement, adjust) Then Exit Function'
$body=Replace-Site $body $anchor @'
            testParameter = damping
            If testProfile Then testAt = mWallBudget.ElapsedSeconds
            testOK = qr.TryLeastSquaresRadius(radius, damping, movement, adjust)
            If testProfile Then testStepTime = mWallBudget.ElapsedSeconds - testAt
            If Not testOK Then Exit Function
'@
$anchor='            If ReadProjectedSectionEquations(changed, plane, pivot, offset, area, length, trial, good, acceptedField) Then'
$body=Replace-Site $body $anchor @'
            If testProfile Then testAt = mWallBudget.ElapsedSeconds
            testReadOK = ReadProjectedSectionEquations(changed, plane, pivot, offset, area, length, trial, good, acceptedField)
            If testProfile Then
                testReadTime = mWallBudget.ElapsedSeconds - testAt
                testSequence = testSequence + 1
                testSample = (damping > 0# And adjust > 0 And testSamples < 72 And testSequence Mod 7 = 1)
                If testSample Then
                    testChannel = FreeFile
                    Open ThisWorkbook.Path & "\TestProjectedTrustPackets.bin" For Binary Access Write As #testChannel
                    Seek #testChannel, LOF(testChannel) + 1
                    Put #testChannel, , count: Put #testChannel, , testSequence: Put #testChannel, , mAcceptedRevision
                    Put #testChannel, , radius: Put #testChannel, , testParameter: Put #testChannel, , damping
                    Put #testChannel, , matrix: Put #testChannel, , residual: Put #testChannel, , movement
                    Close #testChannel
                    testSamples = testSamples + 1
                End If
                testChannel = FreeFile
                Open ThisWorkbook.Path & "\TestProjectedTrust.csv" For Append As #testChannel
                Write #testChannel, testSequence, mAcceptedRevision, mEquationContext, pass, cut, _
                    Abs(CLng(scaledTrustRegion)), Abs(CLng(usedAnalytic)), adjust, radius, damping, _
                    testTangentTime, testFactorTime, testStepTime, testReadTime, Abs(CLng(testSample))
                Close #testChannel
                testFactorTime = 0#: testTangentTime = 0# ' Вклад подготовки учитывается один раз на серию радиусов.
            End If
            If testReadOK Then
'@
$sourceText.Replace($original,$body)
