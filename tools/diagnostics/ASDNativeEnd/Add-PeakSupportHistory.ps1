# ДЛЯ ТЕСТОВ. Повторно использует снимки нескольких принятых полей левого плеча.
param([Parameter(Mandatory)][string]$FieldCode)
$FieldCode=$FieldCode.Replace("`r`n","`n")
$site='Private mSupportBefore As CCoupledASDHistoryCheckpoint, mSupportBeforeIndex As Long'
$state=@'
Private Const TEST_SUPPORT_WINDOW As Long = 8
Private mTestRecentSupport(1 To TEST_SUPPORT_WINDOW) As CCoupledASDHistoryCheckpoint
Private mTestRecentSupportIndex(1 To TEST_SUPPORT_WINDOW) As Long
Private mTestPeakSupport(1 To TEST_SUPPORT_WINDOW) As CCoupledASDHistoryCheckpoint
Private mTestPeakSupportIndex(1 To TEST_SUPPORT_WINDOW) As Long
'@
$FieldCode=Replace-SingleFragment $FieldCode $site ($site+"`n"+$state)
$site='Private Sub CacheTrialPrefix(ByVal index As Long, ByVal newPeak As Boolean)'
$capture=@'
    If newPeak Then
        For slot = 1 To TEST_SUPPORT_WINDOW
            Set mTestPeakSupport(slot) = mTestRecentSupport(slot)
            mTestPeakSupportIndex(slot) = mTestRecentSupportIndex(slot)
        Next slot
    End If
'@
$key=$site+"`n"+'    If Not mPolicy.StopAfterFirstPeak Then Exit Sub'
$FieldCode=Replace-SingleFragment $FieldCode $key ($key+"`n"+'    Dim slot As Long'+"`n"+$capture)
$site='    Set mTailBefore = mSolver.CaptureASDHistory: mTailBeforeIndex = index'
$save=@'
    slot = 1 + ((index - 1) Mod TEST_SUPPORT_WINDOW)
    Set mTestRecentSupport(slot) = mTailBefore
    mTestRecentSupportIndex(slot) = index
'@
$FieldCode=Replace-SingleFragment $FieldCode $site ($site+"`n"+$save)
$site='        Set CheckpointBefore = mSupportBefore'
$read=@'
    Else
        Dim slot As Long
        For slot = 1 To TEST_SUPPORT_WINDOW
            If mTestPeakSupportIndex(slot) = index Then
                Set CheckpointBefore = mTestPeakSupport(slot)
                Exit Function
            End If
        Next slot
'@
return (Replace-SingleFragment $FieldCode $site ($site+"`n"+$read))
