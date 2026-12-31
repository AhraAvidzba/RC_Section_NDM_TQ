VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledFieldPeakSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Максимум принятых равновесий одной траектории и подтверждение спада
' ==========================================================================
' Восстанавливает уже принятые точки. Не меняет шаг и не строит вторую траекторию.
' Погрешность равновесия точки и дискретизация непрерывного максимума различаются.
Private mSource As CCoupledSectionAnalysis, mSpec As CMaterialModelSpec
Private mPolicy As CCoupledSearchAccuracy, mBudget As CCoupledWallBudget
Private mOffset() As Double, mDirection() As Double, mIterations As Long
Private mDetails As String, mReady As Boolean, mUsed As Boolean
Private mPeakPhaseDetails As String
Private mPeak As Double, mError As Double, mActual() As Double, mDesign As Boolean, mByDrop As Boolean
Private mPeakFields As Collection
Private mCheckpointChecks As Long, mCheckpointHits As Long
Private mSupportPoint As Long, mSupportError As Double, mSupportLower As Double
Private mRefinementPeak As Long, mRefinementSupport As Long
Private mRefinementLoad As Double, mRefinementError As Double
Private mObserver As CCoupledNewtonSolver ' Один набор операторов и копия профиля на время проверки пика и спада.

' Фиксирует путь и общие часы поиска для проверки уже принятых точек.
Friend Sub Initialize(ByVal source As CCoupledSectionAnalysis, ByVal spec As CMaterialModelSpec, _
        ByVal path As CLoadPathVector, ByVal policy As CCoupledSearchAccuracy, ByVal budget As CCoupledWallBudget, _
        ByVal iterations As Long)
    If mReady Then Err.Raise 5, "CCoupledFieldPeakSearch", "Проверка двух путей уже подготовлена."
    If source Is Nothing Or spec Is Nothing Or path Is Nothing Or policy Is Nothing Or budget Is Nothing Then _
        Err.Raise 5, "CCoupledFieldPeakSearch", "Для проверки нужны источник, материалы, путь, точность и часы."
    If iterations < 1 Then _
        Err.Raise 5, "CCoupledFieldPeakSearch", "Для проверки равновесия нужно положительное число итераций."
    Set mSource = source: Set mSpec = spec.Clone: Set mPolicy = policy: Set mBudget = budget
    path.Components mOffset, mDirection: mIterations = iterations: mReady = True
End Sub

' Возвращает наибольшую принятую нагрузку до материального события или подтверждённого спада.
' Если неопределённость равновесий перекрывает порог, продолжается та же история.
Friend Function Confirm(ByVal branch As CCoupledFieldContinuation) As Boolean
    If Not mReady Or mUsed Or branch Is Nothing Then _
        Err.Raise 5, "CCoupledFieldPeakSearch", "Для проверки передайте одну подготовленную ветвь."
    mUsed = True
    Dim fields As Collection, trace As CCoupledLoadTrace, peak As Long, fraction As Double, load As Double
    Dim i As Long, field() As Double, top As Double, actual() As Double, estimate As Double
    Dim kind As ECoupledPhysicalLimitKind, point As Long, side As Long, use As Double, materialError As Double
    Dim material As Boolean, tailError As Double, cachedPeak As Long
    Dim incomingPeak As Long, incomingError As Double, incomingActual() As Double, peakOnIncomingPhase As Boolean
    Do
        If mBudget.IsExpired Then Exit Function
        branch.CopyAccepted fields, trace
        If fields Is Nothing Or trace Is Nothing Then Exit Function
        If fields.Count <> trace.Count Or fields.Count = 0 Then Exit Function
        material = branch.ReadMaterialEnd(kind, point, side, use, materialError)
        If material Then
            If branch.CopyTerminalMaximum(mPeak, mActual, mError, mDesign) Then
                Set mPeakFields = fields
                mDetails = "Материальное ограничение достигнуто в максимуме принятых точек."
                Confirm = True
                Exit Function
            End If
        End If
        top = branch.BestLambda
        trace.ReadPoint trace.Count, fraction, load
        If fraction <> 1# Or top <= 0# Then Exit Function
        If Not material Then
            If Not mPolicy.StopAfterFirstPeak Then Exit Function
            If Not mPolicy.HasRequiredPeakDrop(top, 0#, load, 0#) Then Exit Function
        End If
        peak = 0
        For i = 1 To trace.Count
            trace.ReadPoint i, fraction, load
            If fraction = 1# And load = top Then peak = i: Exit For
        Next i
        If peak < 3 Or peak >= fields.Count Then Exit Function
        If peak <> cachedPeak Then
            mDetails = "Не проверено равновесие максимума принятой ветви."
            If Not ReadAcceptedPoint(branch, fields, peak, top, estimate, actual) Then Exit Function
            cachedPeak = peak
            If material And Not mPolicy.StopAfterFirstPeak Then _
                RefineMaterialBranchPeakPhase branch, fields, peak, top, estimate
        End If
        If material Then
            ' Материальный конец уже принят. При неопределённом положении расчётной нагрузки
            ' проверяем то же поле пика на входящей фазе, сохраняя исходный префикс.
            If estimate >= Abs(top - 1#) Then
                If top > 1# Then FindMaterialPeakSupport branch, fields, trace, peak, top
                If ReadAcceptedPoint(branch, fields, peak, top, incomingError, incomingActual, useIncomingPhase:=True) Then
                    If incomingError > 0# And incomingError < estimate Then
                        estimate = incomingError: actual = incomingActual: peakOnIncomingPhase = True
                    End If
                End If
            End If
            If mBudget.IsExpired Then Exit Function
            Exit Do
        End If
        trace.ReadPoint trace.Count, fraction, load
        Dim tailActual() As Double
        mDetails = "Не проверено равновесие после максимума."
        If Not ReadAcceptedPoint(branch, fields, fields.Count, load, tailError, tailActual) Then Exit Function
        mDetails = "После пика " & CStr(top) & " достигнуто " & CStr(load) & _
            ". Неопределённости равновесий " & CStr(estimate) & " и " & CStr(tailError) & "."
        If mPolicy.HasRequiredPeakDrop(top, estimate, load, tailError) Then Exit Do
        If branch.UsesCompressionAdvance Then
            Dim absolute As Double, relative As Double
            branch.ReadEquilibriumTolerances absolute, relative
            If CanRefineDrop(branch, fields, trace, peak, top, estimate, load, tailError, absolute) Then
                If TryRefineDropWitness(branch, fields, trace, peak, load, tailError, absolute, relative) Then Exit Do
            End If
        End If
        If HasSupportingDrop(branch, fields, trace, peak, top, estimate, load, tailError) Then Exit Do
        If estimate >= top Then
            ' Проверяем ту же точку на фазе по фактически принятому приращению.
            If incomingPeak <> peak Then
                incomingPeak = peak: incomingError = 0#
                If Not ReadAcceptedPoint(branch, fields, peak, top, incomingError, incomingActual, useIncomingPhase:=True) Then incomingError = 0#
            End If
            If incomingError > 0# And incomingError < estimate Then
                If mPolicy.HasRequiredPeakDrop(top, incomingError, load, tailError) Then
                    estimate = incomingError: actual = incomingActual
                    mDetails = "После пика " & CStr(top) & " достигнуто " & CStr(load) & _
                        ". Неопределённости равновесий " & CStr(estimate) & " и " & CStr(tailError) & _
                        ". Пик проверен на фазе по его входящему приращению."
                    Exit Do
                End If
            End If
        End If
        If TryConfirmFixedIncomingDrop(branch, fields, top, estimate, load) Then Exit Do
        If Not branch.AdvanceDropWitness Then Exit Function
    Loop
    If mBudget.IsExpired Then Exit Function
    If material Then
        mDetails = "Материальное ограничение после максимума принятой ветви " & CStr(top) & "."
        If mSupportLower > 0# Then mDetails = mDetails & " Опорное равновесие " & CStr(mSupportPoint) & _
            ", нижняя граница " & CStr(mSupportLower) & ", неопределённость " & CStr(mSupportError) & "."
        If peakOnIncomingPhase Then mDetails = mDetails & " Пик проверен на фазе по его входящему приращению."
    End If
    Set mPeakFields = New Collection
    For i = 1 To peak
        field = fields(i): mPeakFields.Add field: trace.ReadPoint i, fraction, load
        If fraction = 1# And load = 1# Then mDesign = True
    Next i
    mPeak = top: mActual = actual: mError = estimate: mByDrop = Not material
    Confirm = True
End Function

' Уточняет погрешность сохранённого максимума после материального окончания в полном режиме.
' Использует текущий наблюдатель опоры пика. Прибавляет к расчёту только короткую пробу в пределах общего срока.
Private Sub RefineMaterialBranchPeakPhase(ByVal branch As CCoupledFieldContinuation, ByVal fields As Collection, _
        ByVal index As Long, ByVal top As Double, ByRef estimate As Double)
    Const PROBE_SECONDS As Double = 4#
    Const REMAINING_RESERVE As Double = 2#
    Dim allowance As Double, improved As Double, absolute As Double, relative As Double
    Dim prior() As Double, field() As Double, child As New CCoupledWallBudget, measured As Boolean
    Dim started As Double, number As Long, source As String, description As String
    allowance = mPolicy.PeakTolerance(top)
    If estimate <= allowance Or mObserver Is Nothing Then Exit Sub
    If mBudget.SecondsRemainingAt(Timer) < PROBE_SECONDS + REMAINING_RESERVE Then Exit Sub
    prior = fields(index - 1): field = fields(index)
    branch.ReadEquilibriumTolerances absolute, relative
    child.Initialize PROBE_SECONDS, mBudget
    started = mBudget.ElapsedSeconds
    mObserver.SetWallBudget child
    On Error GoTo Interrupted
    measured = mObserver.TryRecordedPeakPhaseBound(mOffset, mDirection, prior, field, top, absolute, relative, allowance, improved)
Finished:
    mObserver.SetWallBudget mBudget
    If measured Then
        mPeakPhaseDetails = " Оценка равновесия максимума на подобранной фазе " & CStr(improved) & _
            " вместо " & CStr(estimate) & "; проверка за " & CStr(mBudget.ElapsedSeconds - started) & " с."
        estimate = improved
    End If
    Exit Sub
Interrupted:
    number = Err.Number: source = Err.Source: description = Err.Description
    mObserver.DiscardStep
    If number = vbObjectError + 1874 And source = "CCoupledWallBudget" And child.IsExpired Then Resume Finished
    mObserver.SetWallBudget mBudget
    Err.Raise number, source, description
End Sub

' Сохраняет правое усилие и принятую историю. Уточнение выполняется только у наблюдателя.
' Проба имеет смысл, когда даже при нулевой ошибке правого поля можно отделить требуемый спад от пика.
Private Function TryConfirmFixedIncomingDrop(ByVal branch As CCoupledFieldContinuation, _
        ByVal fields As Collection, ByVal top As Double, ByVal peakError As Double, ByVal factor As Double) As Boolean
    If mBudget.IsExpired Or Not mPolicy.HasRequiredPeakDrop(top, peakError, factor, 0#) Then Exit Function
    Dim index As Long, estimate As Double, currentActual() As Double
    index = fields.Count
    If Not ReadAcceptedPoint(branch, fields, index, factor, estimate, currentActual, useIncomingPhase:=True) Then Exit Function
    If Not mPolicy.HasRequiredPeakDrop(top, peakError, factor, estimate) Then
        Dim prior() As Double, origin() As Double, width As Double, absolute As Double, relative As Double
        prior = fields(index - 1): origin = fields(index)
        width = mObserver.SpatialFieldDistance(prior, origin)
        branch.ReadEquilibriumTolerances absolute, relative
        If Not mObserver.TryRefineRecordedPhaseSupport(origin, factor, width, absolute, relative, estimate) Then Exit Function
        If Not mPolicy.HasRequiredPeakDrop(top, peakError, factor, estimate) Then Exit Function
        mDetails = "Правое плечо уточнено на входящей фазе при lambda " & CStr(factor) & _
            ". Неопределённость сравнения " & CStr(estimate) & "."
    Else
        mDetails = "Правое плечо проверено на входящей фазе при lambda " & CStr(factor) & _
            ". Неопределённость сравнения " & CStr(estimate) & "."
    End If
    TryConfirmFixedIncomingDrop = True
End Function

' Ищет нижнюю опору на принятом подходе к максимуму. Исходное поле пика остаётся результатом.
Private Sub FindMaterialPeakSupport(ByVal branch As CCoupledFieldContinuation, ByVal fields As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal peak As Long, ByVal top As Double)
    Const WINDOW As Long = 8
    Dim first As Long, index As Long, slot As Long, count As Long, order() As Long
    Dim load As Double, fraction As Double, lower As Double, estimate As Double, actual() As Double
    Dim prefix As Collection, i As Long, origin() As Double, prior() As Double, corrected() As Double, width As Double
    lower = GeomMax(1#, top - mPolicy.PeakTolerance(top))
    first = CLng(GeomMax(3, peak - WINDOW))
    RankMaterialPeakSupports branch, fields, trace, first, peak, lower, order, count
    For slot = 1 To count
        If mBudget.IsExpired Then Exit Sub
        index = order(slot)
        trace.ReadPoint index, fraction, load
        If ReadAcceptedPoint(branch, fields, index, load, estimate, actual) Then
            If load - estimate < lower Then
                origin = fields(index): prior = fields(index - 1)
                width = mObserver.SpatialFieldDistance(prior, origin)
                Dim absolute As Double, relative As Double
                branch.ReadEquilibriumTolerances absolute, relative
                If Not mObserver.TryRefinePeakCompressionSwitch(origin, load, width, absolute, relative, _
                        load - lower, corrected, estimate) Then GoTo NextPoint
                ' Повторно проверяем исправленное поле обычной проверкой вершины на её исходном префиксе.
                Set prefix = New Collection
                For i = 1 To index - 1: prior = fields(i): prefix.Add prior: Next i
                prefix.Add corrected
                If Not ReadAcceptedPoint(branch, prefix, index, load, estimate, actual) Then GoTo NextPoint
            End If
            If load - estimate >= lower And load - estimate > 1# Then
                mSupportPoint = index: mSupportError = estimate: mSupportLower = load - estimate
                Exit Sub
            End If
        End If
NextPoint:
    Next slot
End Sub

' Сначала измеряет невязки на одном последовательно восстанавливаемом префиксе.
' Очерёдность уточнения определяется долей допустимой неопределённости.
Private Sub RankMaterialPeakSupports(ByVal branch As CCoupledFieldContinuation, ByVal fields As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal first As Long, ByVal peak As Long, ByVal lower As Double, _
        ByRef order() As Long, ByRef count As Long)
    Dim index As Long, j As Long, place As Long, load As Double, fraction As Double, actual() As Double
    Dim estimate As Double, allowed As Double, score As Double, scores() As Double
    ReDim order(1 To peak - first + 1), scores(1 To peak - first + 1)
    For index = first To peak
        If mBudget.IsExpired Then Exit Sub
        trace.ReadPoint index, fraction, load
        allowed = load - lower
        If fraction = 1# And allowed > 0# Then
            If ReadAcceptedPoint(branch, fields, index, load, estimate, actual) Then
                score = estimate / allowed
                place = count + 1
                For j = count To 1 Step -1
                    If score >= scores(j) Then Exit For
                    scores(j + 1) = scores(j): order(j + 1) = order(j): place = j
                Next j
                scores(place) = score: order(place) = index: count = count + 1
            End If
        End If
    Next index
End Sub

' Максимум пройденной ветви не меньше нагрузки в любом её равновесии до спада.
' Проверяет нижнюю границу по соседу слева. Поле пика и его собственная неопределённость сохраняются.
' Близкая нижняя опора позволяет отделить спад и заданную нагрузку даже при плохо обусловленной вершине.
Private Function HasSupportingDrop(ByVal branch As CCoupledFieldContinuation, ByVal fields As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal peak As Long, ByVal top As Double, ByVal peakError As Double, _
        ByVal following As Double, ByVal followingError As Double) As Boolean
    If peak <= 3 Or mBudget.IsExpired Then Exit Function
    Dim peakLower As Double: peakLower = top - peakError
    Dim index As Long, fraction As Double, factor As Double, supportActual() As Double, estimate As Double
    index = peak - 1
    trace.ReadPoint index, fraction, factor
    If fraction <> 1# Or factor <= peakLower Then Exit Function
    If Not mPolicy.HasRequiredPeakDrop(factor, 0#, following, followingError) Then Exit Function
    If mSupportPoint <> index Then
        If Not ReadAcceptedPoint(branch, fields, index, factor, estimate, supportActual) Then Exit Function
        mSupportError = estimate
        mSupportPoint = index
    End If
    If Not mPolicy.HasRequiredPeakDrop(factor, mSupportError, following, followingError) Then Exit Function
    Dim lower As Double: lower = factor - mSupportError
    If top - lower <= mPolicy.PeakTolerance(top) Then mSupportLower = lower
    If peakLower <= 0# And mSupportLower = 0# Then Exit Function
    mDetails = mDetails & " Опорное равновесие " & CStr(index) & ", lambda " & CStr(factor) & _
        ", неопределённость " & CStr(mSupportError) & "."
    HasSupportingDrop = True
End Function

' Восстанавливает состояние перед точкой и проверяет её усилия без изменения основной истории.
Private Function ReadAcceptedPoint(ByVal branch As CCoupledFieldContinuation, ByVal fields As Collection, _
        ByVal index As Long, ByVal factor As Double, ByRef estimate As Double, ByRef actual() As Double, _
        Optional ByVal useIncomingPhase As Boolean = False) As Boolean
    Dim pointActual As Variant, restored As Boolean
    mCheckpointChecks = mCheckpointChecks + 1
    If Not mSource.TryRecordedPeakError(mSpec, mOffset, mDirection, fields, index, factor, estimate, _
        mIterations, pointActual, branch.CheckpointBefore(index), restored, mObserver, useIncomingPhase) Then Exit Function
    If restored Then mCheckpointHits = mCheckpointHits + 1
    actual = pointActual
    ReadAcceptedPoint = True
End Function

' Передаёт только подтверждённую вершину, отдельно от конечного правого плеча.
Friend Function CopyPeak(ByRef factor As Double, ByRef actual() As Double, ByRef errorBound As Double, _
        ByRef design As Boolean, ByRef fields As Collection, ByRef stoppedByDrop As Boolean) As Boolean
    If mPeakFields Is Nothing Then Exit Function
    factor = mPeak: actual = mActual: errorBound = mError: design = mDesign: stoppedByDrop = mByDrop
    Set fields = mPeakFields: CopyPeak = True
End Function

Friend Property Get SupportedLowerLambda() As Double
    SupportedLowerLambda = mSupportLower
End Property

' Предоставляет решатель проверки для восстановления точного префикса при выводе пикового состояния.
Friend Property Get RecordedObserver() As CCoupledNewtonSolver
    Set RecordedObserver = mObserver
End Property

' Возвращает численные причины принятия или отказа без ввода-вывода и изменения состояния.
Friend Property Get DiagnosticDetails() As String
    DiagnosticDetails = mDetails & mPeakPhaseDetails
    If mCheckpointChecks > 0 Then DiagnosticDetails = DiagnosticDetails & " Точных восстановлений материального префикса: " & _
        CStr(mCheckpointHits) & "/" & CStr(mCheckpointChecks) & "."
End Property

' Проверяет, помещается ли наблюдаемый спад в запас по текущей чувствительности и опорному равновесию.
Private Function CanRefineDrop(ByVal branch As CCoupledFieldContinuation, ByVal fields As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal peak As Long, ByVal top As Double, ByVal peakError As Double, _
        ByVal factor As Double, ByRef tailError As Double, ByVal absolute As Double) As Boolean
    Const SUPPORT_WINDOW As Long = 8
    Dim floor As Double, fraction As Double, candidate As Double, estimate As Double
    Dim moved As Boolean, i As Long, actual() As Double
    If Not mObserver.TryEstimateAbsoluteLoadUncertainty(absolute, floor) Then Exit Function
    If mPolicy.HasRequiredPeakDrop(top, 0#, factor, floor) Then
        If mRefinementPeak <> peak Then
            mRefinementPeak = peak: mRefinementSupport = peak: mRefinementLoad = top: mRefinementError = peakError
            For i = peak - 1 To CLng(GeomMax(3, peak - SUPPORT_WINDOW)) Step -1
                If mBudget.IsExpired Then Exit For
                trace.ReadPoint i, fraction, candidate
                If fraction = 1# And candidate > mRefinementLoad - mRefinementError Then
                    moved = True
                    If ReadAcceptedPoint(branch, fields, i, candidate, estimate, actual) Then
                        If candidate - estimate > mRefinementLoad - mRefinementError Then
                            mRefinementSupport = i: mRefinementLoad = candidate: mRefinementError = estimate
                        End If
                    End If
                End If
            Next i
        End If
        If Not mBudget.IsExpired And mPolicy.HasRequiredPeakDrop(mRefinementLoad, mRefinementError, factor, floor) Then
            If moved Then
                CanRefineDrop = ReadAcceptedPoint(branch, fields, fields.Count, factor, tailError, actual)
            Else
                CanRefineDrop = True
            End If
        End If
    End If
End Function

' Перепроверяет уточнённое правое поле и нижнюю границу пика на их собственных принятых историях.
Private Function TryRefineDropWitness(ByVal branch As CCoupledFieldContinuation, ByVal fields As Collection, _
        ByVal trace As CCoupledLoadTrace, ByVal peak As Long, ByVal factor As Double, ByVal originalError As Double, _
        ByVal absolute As Double, ByVal relative As Double) As Boolean
    Dim corrected() As Double, reached As Double, errorBound As Double
    If Not mObserver.TryRefineDropEquilibrium(fields, factor, originalError, absolute, relative, corrected, reached, errorBound) Then Exit Function
    Dim trial As New Collection, actual() As Double, field() As Double, i As Long, last As Long, fraction As Double, previous As Double
    last = fields.Count
    trace.ReadPoint last - 1, fraction, previous
    If reached <= 0# Or reached >= previous Then Exit Function
    For i = 1 To last - 1: field = fields(i): trial.Add field: Next i
    trial.Add corrected
    If Not ReadAcceptedPoint(branch, trial, last, reached, errorBound, actual) Then Exit Function

    Dim support As Long, load As Double, supportError As Double
    If mRefinementSupport > 0 And mRefinementSupport <= peak Then
        If mPolicy.HasRequiredPeakDrop(mRefinementLoad, mRefinementError, reached, errorBound) Then
            support = mRefinementSupport: load = mRefinementLoad: supportError = mRefinementError
        End If
    End If
    If support = 0 Then
        For i = peak - 1 To 3 Step -1
            If mBudget.IsExpired Then Exit For
            trace.ReadPoint i, fraction, load
            If fraction = 1# And mPolicy.HasRequiredPeakDrop(load, 0#, reached, errorBound) Then
                If ReadAcceptedPoint(branch, fields, i, load, supportError, actual) Then
                    If mPolicy.HasRequiredPeakDrop(load, supportError, reached, errorBound) Then support = i: Exit For
                End If
            End If
        Next i
    End If
    If support > 0 Then
        mSupportLower = load - supportError
        mDetails = "Уточнено правое плечо lambda " & CStr(reached) & " с погрешностью " & CStr(errorBound) & _
            ". Нижняя опора " & CStr(support) & " даёт границу " & CStr(mSupportLower) & "."
        TryRefineDropWitness = True
    End If
End Function
