# ДЛЯ ТЕСТОВ. Перепроверяет сохранённые левую и правую опоры спада силами VBA.
param([Parameter(Mandatory)][string]$Source)

$sourceText = $Source.Replace("`r`n", "`n")
$anchor = '        If mPolicy.HasRequiredPeakDrop(top, estimate, load, tailError) Then Exit Do'
if ($sourceText.Split([string[]]@($anchor), [StringSplitOptions]::None).Length -ne 2) {throw 'Ожидалась одна проверка спада.'}
$changed = $sourceText.Replace($anchor, $anchor + "`n" + '        If TestVerifyRecordedDropSupport(branch, fields, trace, peak, top, load, tailError) Then Exit Do')
$changed + "`n`n" + @'
' ДЛЯ ТЕСТОВ. Опора проверяется как читающая проба на принятом префиксе до той же точки.
Private Function TestVerifyRecordedDropSupport(ByVal branch As CCoupledFieldContinuation, _
        ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal peak As Long, ByVal top As Double, _
        ByVal tail As Double, ByVal tailError As Double) As Boolean
    Dim channel As Long, index As Long, count As Long, i As Long, load As Double, localError As Double
    Dim candidate() As Double, original() As Double, prior() As Double, older() As Double, movement() As Double
    Dim phase() As Double, width As Double, origin As Double, phaseDifference As Double, priorLoad As Double, fraction As Double
    Dim prefix As New Collection, field() As Double, actual() As Double, lower As Double
    If mBudget.IsExpired Then Exit Function
    trace.ReadPoint fields.Count - 1, fraction, priorLoad
    If fraction <> 1# Or tail >= priorLoad Then Exit Function
    channel = FreeFile
    Open ThisWorkbook.Path & "\..\..\docs\regression\DropSupportWitness.bin" For Binary Access Read As #channel
    Get #channel, , index: Get #channel, , count: Get #channel, , load
    If index < 3 Or index >= peak Or load <= 1# Or load > top Then GoTo InvalidRecord
    original = fields(index)
    If count <> UBound(original) Or LOF(channel) <> 16 + 8 * count Then GoTo InvalidRecord
    ReDim candidate(1 To count)
    For i = 1 To count: Get #channel, , candidate(i): Next i
    Close #channel
    trace.ReadPoint index, fraction, priorLoad
    If fraction <> 1# Then Exit Function
    prior = fields(index - 1): older = fields(index - 2): movement = prior
    For i = 1 To count: movement(i) = prior(i) - older(i): Next i
    If Not mObserver.SelectSpatialDirectionControl(older, prior, movement, phase, origin, width) Then Exit Function
    For i = 1 To count: phaseDifference = phaseDifference + phase(i) * (candidate(i) - original(i)): Next i
    If Abs(phaseDifference) > 0.000001 * width Then Exit Function
    If mObserver.SpatialFieldDistance(candidate, original) > 0.5 * mObserver.SpatialFieldDistance(prior, original) Then Exit Function
    For i = 1 To index - 1: field = fields(i): prefix.Add field: Next i
    prefix.Add candidate
    If Not ReadAcceptedPoint(branch, prefix, index, load, localError, actual) Then Exit Function
    lower = load - localError
    channel = FreeFile
    Open ThisWorkbook.Path & "\TestRecordedDropSupport.csv" For Append As #channel
    Write #channel, index, peak, fields.Count, load, localError, tail, tailError, lower
    Close #channel
    If lower <= 1# Or top - lower > mPolicy.PeakTolerance(top) Then Exit Function
    If Not mPolicy.HasRequiredPeakDrop(load, localError, tail, tailError) Then Exit Function
    mSupportLower = lower
    mDetails = "Спад перепроверен на сохранённой истории. Нижняя опора " & CStr(lower) & ", верхняя нагрузка " & CStr(tail + tailError) & "."
    TestVerifyRecordedDropSupport = True
    Exit Function
InvalidRecord:
    Close #channel
    Err.Raise 5, "CCoupledFieldPeakSearch", "Некорректная запись проверяемой опоры спада."
End Function
'@
