# ДЛЯ ТЕСТОВ. Сначала рассматривает поля с меньшей измеренной ошибкой относительно доступной точности.
param([Parameter(Mandatory)][string]$Source)

$site='    For index = peak To CLng(GeomMax(3, peak - WINDOW)) Step -1'
if ($Source.Split([string[]]@($site),[StringSplitOptions]::None).Length -ne 2) {
    throw 'Изменилась точка выбора опоры максимума.'
}
$ordered=@'
    Dim order() As Long, slot As Long, count As Long
    TestRankPeakSupports branch, fields, trace, peak, CLng(GeomMax(3, peak - WINDOW)), top, order, count
    For slot = 1 To count
        index = order(slot)
'@
$loopEnd='    Next index'
if ($Source.Split([string[]]@($loopEnd),[StringSplitOptions]::None).Length -ne 2) {
    throw 'Изменилась граница выбора опоры максимума.'
}
$Source.Replace($site,$ordered).Replace($loopEnd,'    Next slot')+[Environment]::NewLine+@'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Измеряет неопределённость на принятой истории. Поправки пробных полей здесь не выполняются.
Private Sub TestRankPeakSupports(ByVal branch As CCoupledFieldContinuation, ByVal fields As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal peak As Long, ByVal first As Long, ByVal top As Double, _
        ByRef order() As Long, ByRef count As Long)
    Dim index As Long, j As Long, place As Long, load As Double, fraction As Double, actual() As Double
    Dim errorBound As Double, allowed As Double, score As Double, scores() As Double
    ReDim order(1 To peak - first + 1), scores(1 To peak - first + 1)
    For index = first To peak ' Наблюдатель продлевает тот же принятый префикс.
        If mBudget.IsExpired Then Exit Sub
        trace.ReadPoint index, fraction, load
        allowed = load - GeomMax(1#, top - mPolicy.PeakTolerance(top))
        If fraction = 1# And allowed > 0# Then
            If ReadAcceptedPoint(branch, fields, index, load, errorBound, actual) Then
                score = errorBound / allowed
                place = count + 1
                For j = count To 1 Step -1
                    If score >= scores(j) Then Exit For
                    scores(j + 1) = scores(j): order(j + 1) = order(j)
                    place = j
                Next j
                scores(place) = score: order(place) = index: count = count + 1
            End If
        End If
    Next index
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestPeakSupportRank.csv" For Append As #channel
    For j = 1 To count: Write #channel, j, order(j), scores(j): Next j
    Close #channel
End Sub
'@
