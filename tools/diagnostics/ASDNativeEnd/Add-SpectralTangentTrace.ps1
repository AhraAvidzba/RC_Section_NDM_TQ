# ДЛЯ ТЕСТОВ. Считает фактические вызовы и резервные касательные, не меняя принятие материала.
param([Parameter(Mandatory)][string]$Concrete, [Parameter(Mandatory)][string]$Newton)
$Concrete=$Concrete.Replace("`r`n","`n")
$Newton=$Newton.Replace("`r`n","`n")
$site='Private mPreferSpectralTangent As Boolean'
$Concrete=Replace-SingleFragment $Concrete $site ($site+"`n"+'Private mTestSpectralRefined As Long, mTestSpectralRequests As Long, mTestSpectralSuccess As Long')
$site='    spectral = mPreferSpectralTangent And mode = ctmRefinedBranchConsistent And baseSubsteps = 1'
$Concrete=Replace-SingleFragment $Concrete $site ('    If mode = ctmRefinedBranchConsistent Then mTestSpectralRefined = mTestSpectralRefined + 1'+"`n"+$site)
$site='            If TryASDTangent(point, strain, stress, tangent, baseHistory) Then'
$Concrete=Replace-SingleFragment $Concrete $site ('            If spectral Then mTestSpectralRequests = mTestSpectralRequests + 1'+"`n"+
    $site+"`n"+'                If spectral Then mTestSpectralSuccess = mTestSpectralSuccess + 1')
$counts=@'
' ДЛЯ ТЕСТОВ. Показывает число уточнённых, запрошенных аналитических и построенных аналитических касательных.
Friend Sub TestReadSpectralCounts(ByRef refined As Long, ByRef requested As Long, ByRef succeeded As Long)
    refined = mTestSpectralRefined: requested = mTestSpectralRequests: succeeded = mTestSpectralSuccess
End Sub
'@
$Concrete+="`n"+$counts
$site='    TryGuidedEquilibrium = True'+"`n"+'Finished:'
$Newton=Replace-SingleFragment $Newton $site ($site+"`n"+'    TestLogSpectralTangents mAcceptedRevision, acceptedLambda')
$logger=@'
' ДЛЯ ТЕСТОВ. Пишет счётчики каждого материала, чтобы отличить запрос от выполненной производной.
Private Sub TestLogSpectralTangents(ByVal revision As Long, ByVal factor As Double)
    If Not mUseSpatialHistory Or Not HasPrincipalBoundaries Then Exit Sub
    Dim side As Long, refined As Long, requested As Long, succeeded As Long, channel As Long, row As String
    Dim response As CCoupledReinforcedResponse, concrete As CCoupledConcreteResponse
    row = CStr(revision) & vbTab & CStr(factor) & vbTab & CStr(JointSpectralTangentMask)
    For side = -1 To 1
        Set response = YieldResponse(side): Set concrete = response.OutputConcrete
        If concrete Is Nothing Then Err.Raise 5, "TestLogSpectralTangents", "Не найден бетон станции."
        concrete.TestReadSpectralCounts refined, requested, succeeded
        row = row & vbTab & CStr(refined) & vbTab & CStr(requested) & vbTab & CStr(succeeded)
    Next side
    channel = FreeFile
    Open ThisWorkbook.Path & "\TestSpectralTangents.tsv" For Append As #channel
    Print #channel, row
    Close #channel
End Sub
'@
$Newton+="`n"+$logger
return @{Concrete=$Concrete;Newton=$Newton}
