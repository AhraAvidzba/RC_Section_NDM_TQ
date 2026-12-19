# ДЛЯ ТЕСТОВ. Регистрирует, какая проверка остановила пробу исходного материального корректора.
param([Parameter(Mandatory)][string]$Source)

$begin=$Source.IndexOf('Private Function TryRefineMaterialAdjoint(', [StringComparison]::Ordinal)
if ($begin -lt 0) {throw 'Нет исходного корректора материальной точки.'}
$end=$Source.IndexOf('End Function',$begin,[StringComparison]::Ordinal)
if ($end -lt 0) {throw 'Не найдена граница материального корректора.'}
$body=$Source.Substring($begin,$end-$begin).Replace("`r`n","`n")
function Set-TestMaterialSource([string]$Anchor,[string]$Replacement) {
    if ($body.Split([string[]]@($Anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Изменилась точка уточнения материальной нагрузки. $Anchor"
    }
    $body.Replace($Anchor,$Replacement.Replace("`r`n","`n"))
}

$site='    Dim proposed As Boolean'
$body=Set-TestMaterialSource $site ($site+', reason As String')
$site='        If proposed Then'
$body=Set-TestMaterialSource $site ("        reason = ""линейная задача""`n"+$site+"`n            reason = ""пробное поле""")
$prep=@'
            If Not mSolver.TryPrepareMaterialAdjoint(stepLength, mAbsolute, mRelative, weighted, planes, bounds, widths, strainTolerance) Then
                TestWriteMaterialPolish attempt, radius, signCount, False, "базис или касательная", 0, estimate, remaining, initial
                Exit Function
            End If
            If Not mSolver.TryPrepareAdjointPrincipalPlanes(stepLength, normals, margins, speeds, signCount) Then
                TestWriteMaterialPolish attempt, radius, signCount, False, "знаковые границы", 0, estimate, remaining, initial
                Exit Function
            End If
'@
$beginPrep='            If Not mSolver.TryPrepareMaterialAdjoint(stepLength, mAbsolute, mRelative, weighted, planes, bounds, widths, strainTolerance) Then Exit Function'
$endPrep='            If Not mSolver.TryPrepareAdjointPrincipalPlanes(stepLength, normals, margins, speeds, signCount) Then Exit Function'
$body=Set-TestMaterialSource ($beginPrep+"`n"+$endPrep) $prep
$checks=@(
    @('                If Not material.TryValueAt','                reason = "материальная координата"'),
    @('                If Not mSolver.SpatialIncrementAdvances','                reason = "направление"'),
    @('                If Not MeasureMaterialStep','                reason = "проверка равновесия и материала"'),
    @('                If estimate + remaining >= initial','                reason = "снижение оценки"'),
    @('                best = trial: current = forecast','                reason = "равновесная поправка"')
)
foreach ($check in $checks) {
    $body=Set-TestMaterialSource $check[0] ($check[1]+"`n"+$check[0])
}
$site='        If changed Then'+"`n"+'            If initial <= mPolicy.MaterialTolerance'
$log=@'
        TestWriteMaterialPolish attempt, radius, signCount, proposed, reason, reduction, estimate, remaining, initial
        If changed Then
            If initial <= mPolicy.MaterialTolerance
'@
$body=Set-TestMaterialSource $site $log
$Source.Substring(0,$begin)+$body+$Source.Substring($end)+[Environment]::NewLine+@'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Записывает счёт, радиус и результат проверки без дополнительного обращения к материалам.
Private Sub TestWriteMaterialPolish(ByVal attempt As Long, ByVal radius As Double, ByVal signs As Long, _
        ByVal proposed As Boolean, ByVal reason As String, ByVal cut As Long, _
        ByVal estimate As Double, ByVal remaining As Double, ByVal best As Double)
    Dim channel As Long
    channel = FreeFile
    Open ThisWorkbook.Path & "\TestMaterialPolish.csv" For Append As #channel
    Write #channel, attempt, radius, signs, Abs(CLng(proposed)), reason, cut, estimate, remaining, best, mBudget.ElapsedSeconds
    Close #channel
End Sub
'@
