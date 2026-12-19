# ДЛЯ ТЕСТОВ. Готовит базис на уже измеренной касательной, если проверка готового поля его не создала.
param([Parameter(Mandatory)][string]$Source)

$begin=$Source.IndexOf('Friend Function TryPrepareMaterialAdjoint(', [StringComparison]::Ordinal)
if ($begin -lt 0) {throw 'Нет точки подготовки материального уточнения.'}
$end=$Source.IndexOf('End Function',$begin,[StringComparison]::Ordinal)
if ($end -lt 0) {throw 'Не найдена граница подготовки материального уточнения.'}
$body=$Source.Substring($begin,$end-$begin)
$guard='    If Not mControlActive Or mMinimaxBasis Is Nothing Or stepLength <= 0# Or WallTimeExpired Then Exit Function'
$site='    BuildControlledMatrix full, size, mCandidate'
foreach ($anchor in $guard,$site) {
    if ($body.Split([string[]]@($anchor),[StringSplitOptions]::None).Length -ne 2) {
        throw "Изменилась точка подготовки базиса. $anchor"
    }
}
$prepare=@'
    If mMinimaxBasis Is Nothing Then
        ' Оценка нагрузки уже собрала full на этом поле. Для базиса нужны только строки кинематических связей.
        Dim constraints() As Double, basis As New CCoupledMinimaxBasis
        ReDim constraints(1 To weak, 1 To mDegreeCount)
        For i = mGaugeStart To mDegreeCount
            For j = 1 To weak
                constraints(j, i) = full(j, i) * mHybridScales(j) * mReferenceModulus
            Next j
        Next i
        PrepareSpatialArcMetric
        If Not basis.Prepare(weak, GAUGE_COUNT, constraints, mSpatialArcMetric, mHybridScales) Then Exit Function
        Set mMinimaxBasis = basis
    End If
'@
$body=$body.Replace($guard,$guard.Replace(' Or mMinimaxBasis Is Nothing',''))
$body=$body.Replace($site,$site+[Environment]::NewLine+$prepare)
$Source.Substring(0,$begin)+$body+$Source.Substring($end)
