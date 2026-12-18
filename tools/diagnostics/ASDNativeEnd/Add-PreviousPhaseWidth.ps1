# ДЛЯ ТЕСТОВ. Сохраняет обычный порядок после пробного шага с опорой на недавнюю принятую длину.
param([Parameter(Mandatory)][string]$Source)
$site='    Dim lastAttempt As Long, stage As EFieldCorrectionStage, deferredSeed(0 To MAX_STEP_CUTS) As Variant, earlyAffine As Boolean'
$before=@'
    Dim testShortWidth As Boolean, testPriorField() As Double, testPhysicalLength As Double, testWidth As Double, testChannel As Long
    If mTryOrdinary And mDesignIndex > 0 And previousFraction = 1# And factor > previousLoad And firstCut = 0 And _
            Not tryShortFirst And Not startPhaseStep And material Is Nothing And deferredMaterial Is Nothing Then
        testPriorField = mFields(mFields.Count - 1)
        testPhysicalLength = mSolver.SpatialFieldDistance(testPriorField, anchor)
        testWidth = testPhysicalLength
        If mPreviousPhaseWidth > 0# And testPhysicalLength >= 0.25 * mPreviousPhaseWidth And _
                testPhysicalLength <= 2# * mPreviousPhaseWidth Then
            testWidth = GeomMin(testWidth, mPreviousPhaseWidth)
        End If
        ' Опережаем как минимум два деления номинала. Обычная последовательность проб остаётся резервом.
        If testWidth > 0# And testWidth <= 0.25 * nominal Then
            firstShortCut = 1
            Do While firstShortCut < MAX_STEP_CUTS
                If nominal / 2# ^ firstShortCut <= testWidth Then Exit Do
                firstShortCut = firstShortCut + 1
            Loop
            testShortWidth = True
            testChannel = FreeFile
            Open ThisWorkbook.Path & "\TestPreviousPhaseWidth.tsv" For Append As #testChannel
            Print #testChannel, mFields.Count & vbTab & factor & vbTab & nominal & vbTab & testWidth & _
                vbTab & testPhysicalLength & vbTab & firstShortCut & vbTab & mBudget.ElapsedSeconds
            Close #testChannel
        End If
    End If
'@
$Source=Replace-SingleFragment $Source $site ($before+[Environment]::NewLine+$site)
$site='            If tryShortFirst Or tryDecliningSecant Then firstAttempt = -1'
$Source=Replace-SingleFragment $Source $site ($site+[Environment]::NewLine+
    '            If testShortWidth And sweep = fsTangent Then firstAttempt = -1')
$site='            If attempt = -1 And Not tryShortFirst And Not tryDecliningSecant Then GoTo NextCut'
$Source=Replace-SingleFragment $Source $site '            If attempt = -1 And Not tryShortFirst And Not tryDecliningSecant And Not testShortWidth Then GoTo NextCut'
$site='            If predictor = 0 And (attempt >= 0 Or previousStepProbe = 0#) And (stage <> fcsOrdinaryOnly Or solved) Then _'
$Source=Replace-SingleFragment $Source $site '            If predictor = 0 And (attempt >= 0 Or (previousStepProbe = 0# And Not testShortWidth)) And (stage <> fcsOrdinaryOnly Or solved) Then _'
$site='            If attempt = -2 Then tangentStep = 0#'
$Source=Replace-SingleFragment $Source $site '            If attempt = -2 Or (testShortWidth And attempt = -1) Then tangentStep = 0#'
return $Source
