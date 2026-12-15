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
' Подтверждение первого пика по двум целым траекториям одного пути нагрузки
' ==========================================================================
' Сравнивает независимые истории от точного общего силового префикса.
' Не изменяет материалы, равновесие, физические ограничения или общие часы.
Private Const MAX_DROP_WITNESSES As Long = 6
Private mSource As CCoupledSectionAnalysis, mSpec As CMaterialModelSpec
Private mPolicy As CCoupledSearchAccuracy, mBudget As CCoupledWallBudget
Private mOffset() As Double, mDirection() As Double, mIterations As Long
Private mDetails As String, mReady As Boolean, mUsed As Boolean
Private mPeak As Double, mError As Double, mActual() As Double, mDesign As Boolean, mByDrop As Boolean
Private mPeakFields As Collection
Private mCheckpointChecks As Long, mCheckpointHits As Long

' Фиксирует один расчётный контракт для обеих историй; источник создаёт независимые материальные проверки.
Friend Sub Initialize(ByVal source As CCoupledSectionAnalysis, ByVal spec As CMaterialModelSpec, _
        ByVal path As CLoadPathVector, ByVal policy As CCoupledSearchAccuracy, ByVal budget As CCoupledWallBudget, _
        ByVal iterations As Long)
    If mReady Then Err.Raise 5, "CCoupledFieldPeakSearch", "Проверка двух путей уже подготовлена."
    If source Is Nothing Or spec Is Nothing Or path Is Nothing Or policy Is Nothing Or budget Is Nothing Then _
        Err.Raise 5, "CCoupledFieldPeakSearch", "Для проверки нужны источник, материалы, путь, точность и часы."
    If iterations < 1 Or Not policy.StopAfterFirstPeak Then _
        Err.Raise 5, "CCoupledFieldPeakSearch", "Проверка двух первых пиков требует положительного числа итераций и режима спада."
    Set mSource = source: Set mSpec = spec: Set mPolicy = policy: Set mBudget = budget
    path.Components mOffset, mDirection: mIterations = iterations: mReady = True
End Sub

' Подтверждает вершину и спад; при отказе сохраняет исходный регулятор и не публикует предельную нагрузку.
Friend Function Confirm(ByRef current As CCoupledFieldContinuation, ByVal fine As CCoupledFieldContinuation, _
        ByVal initialFields As Collection, ByVal initialTrace As CCoupledLoadTrace, _
        Optional ByVal previousFields As Collection = Nothing, Optional ByVal previousTrace As CCoupledLoadTrace = Nothing) As Boolean
    If Not mReady Or mUsed Then Err.Raise 5, "CCoupledFieldPeakSearch", "Для новой пары нужна отдельная подготовленная проверка."
    If current Is Nothing Or fine Is Nothing Or initialFields Is Nothing Or initialTrace Is Nothing Then _
        Err.Raise 5, "CCoupledFieldPeakSearch", "Не переданы оба регулятора и общий силовой префикс."
    mUsed = True
    Dim coarseTop As Double, coarseError As Double, coarseIndex As Long, coarseActual() As Double
    Dim fineTop As Double, fineError As Double, fineIndex As Long, actual() As Double
    Dim following As Double, tailError As Double, coarseDrop As Boolean, fineDrop As Boolean, initialLower As Double
    initialLower = current.BestLambda
    mDetails = "Не подтверждён критерий грубой полной траектории."
    If Not CheckEvidence(current, coarseTop, coarseError, coarseIndex, coarseActual, following, tailError, coarseDrop) Then Exit Function
    mDetails = "Начато независимое уточнение всего допикового пути."
    fine.Follow initialFields, initialTrace
    If Not CheckEvidence(fine, fineTop, fineError, fineIndex, actual, following, tailError, fineDrop) Then
        mDetails = mDetails & " " & fine.ResultMeta.DiagnosticDetails
        Exit Function
    End If
    Dim estimate As Double
    estimate = Abs(fineTop - coarseTop) + coarseError + fineError + GeomMax(0#, initialLower - fineTop)
    If Not CheckPrevious(previousFields, previousTrace, fineTop, fineError, estimate) Then Exit Function
    mDetails = mDetails & " Полные пути: " & CStr(coarseTop) & " и " & CStr(fineTop) & _
        "; общая оценка " & CStr(estimate) & "; допуск " & CStr(mPolicy.PeakTolerance(GeomMin(coarseTop, fineTop))) & "."
    If estimate > mPolicy.PeakTolerance(GeomMin(coarseTop, fineTop)) Then Exit Function
    If fineDrop Then
        If Not mPolicy.HasVerifiedPeakDrop(fineTop, estimate, fineError, following, tailError) Then Exit Function
    End If
    If mBudget.IsExpired Then Exit Function
    Dim fields As Collection, trace As CCoupledLoadTrace, i As Long, fraction As Double, load As Double, field() As Double
    fine.CopyAccepted fields, trace: Set mPeakFields = New Collection
    For i = 1 To fineIndex
        field = fields(i): mPeakFields.Add field: trace.ReadPoint i, fraction, load
        If fraction = 1# And load = 1# Then mDesign = True
    Next i
    mPeak = fineTop: mActual = actual: mError = estimate: mByDrop = fineDrop
    Set current = fine
    mDetails = mDetails & " Следующее равновесие " & CStr(following) & ", неопределённость " & CStr(tailError) & _
        ". | Точный путь: " & fine.ResultMeta.DiagnosticDetails
    Confirm = True
End Function

' Проверяет материал либо реальный спад с точечными неопределённостями; продление правого плеча ограничено общими часами.
Private Function CheckEvidence(ByVal branch As CCoupledFieldContinuation, ByRef top As Double, ByRef pointError As Double, _
        ByRef peak As Long, ByRef actual() As Double, ByRef following As Double, ByRef tailError As Double, ByRef byDrop As Boolean) As Boolean
    Dim fields As Collection, trace As CCoupledLoadTrace, i As Long, fraction As Double, load As Double, pointActual As Variant
    Dim kind As ECoupledPhysicalLimitKind, point As Long, side As Long, utilization As Double, materialError As Double, material As Boolean
    Dim design As Boolean, tries As Long, restored As Boolean
    Do
        If mBudget.IsExpired Then Exit Function
        branch.CopyAccepted fields, trace: top = branch.BestLambda: peak = 0
        For i = 1 To trace.Count
            trace.ReadPoint i, fraction, load
            If fraction = 1# And load = top Then peak = i: Exit For
        Next i
        If peak < 3 Then Exit Function
        material = branch.ReadMaterialEnd(kind, point, side, utilization, materialError)
        If branch.CopyTerminalMaximum(top, actual, pointError, design) Then
            byDrop = False: CheckEvidence = True: Exit Function
        End If
        pointActual = Empty
        mCheckpointChecks = mCheckpointChecks + 1
        If Not mSource.TryRecordedPeakError(mSpec, mOffset, mDirection, fields, peak, top, pointError, mIterations, _
                pointActual, branch.CheckpointBefore(peak), restored) Then Exit Function
        If restored Then mCheckpointHits = mCheckpointHits + 1
        actual = pointActual
        If material Then byDrop = False: CheckEvidence = True: Exit Function
        trace.ReadPoint trace.Count, fraction, following
        If fraction <> 1# Then Exit Function
        If Not mPolicy.HasRequiredPeakDrop(top, 0#, following, 0#) Then Exit Function
        mCheckpointChecks = mCheckpointChecks + 1
        If mSource.TryRecordedPeakError(mSpec, mOffset, mDirection, fields, fields.Count, following, tailError, mIterations, _
                checkpoint:=branch.CheckpointBefore(fields.Count), checkpointRestored:=restored) Then
            If restored Then mCheckpointHits = mCheckpointHits + 1
            If mPolicy.HasRequiredPeakDrop(top, pointError, following, tailError) Then
                byDrop = True: CheckEvidence = True: Exit Function
            End If
        End If
        If tries >= MAX_DROP_WITNESSES Then Exit Function
        If Not branch.AdvanceDropWitness Then Exit Function
        tries = tries + 1
    Loop
End Function

' Учитывает ранее выдержанную нагрузку с её отдельной неопределённостью, не суммируя поздние пики другой задачи.
Private Function CheckPrevious(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace, ByVal fine As Double, _
        ByVal fineError As Double, ByRef estimate As Double) As Boolean
    If fields Is Nothing And trace Is Nothing Then CheckPrevious = True: Exit Function
    If fields Is Nothing Or trace Is Nothing Then Exit Function
    If fields.Count <> trace.Count Then Exit Function
    Dim i As Long, peak As Long, fraction As Double, load As Double, top As Double, pointError As Double
    For i = 1 To trace.Count
        trace.ReadPoint i, fraction, load
        If fraction = 1# And load > top Then top = load: peak = i
    Next i
    If peak < 3 Then Exit Function
    If Not mSource.TryRecordedPeakError(mSpec, mOffset, mDirection, fields, peak, top, pointError, mIterations) Then
        mDetails = "Не оценена неопределённость выдержанной нагрузки исходного пути.": Exit Function
    End If
    estimate = GeomMax(estimate, GeomMax(0#, top - pointError - fine) + fineError)
    mDetails = "Исходная нагрузка " & CStr(top) & "; неопределённость " & CStr(pointError) & "."
    CheckPrevious = True
End Function

' Передаёт только подтверждённую вершину, отдельно от конечного правого плеча.
Friend Function CopyPeak(ByRef factor As Double, ByRef actual() As Double, ByRef errorBound As Double, _
        ByRef design As Boolean, ByRef fields As Collection, ByRef stoppedByDrop As Boolean) As Boolean
    If mPeakFields Is Nothing Then Exit Function
    factor = mPeak: actual = mActual: errorBound = mError: design = mDesign: stoppedByDrop = mByDrop
    Set fields = mPeakFields: CopyPeak = True
End Function

' Возвращает численные причины принятия или отказа без ввода-вывода и изменения состояния.
Friend Property Get DiagnosticDetails() As String
    DiagnosticDetails = mDetails
    If mCheckpointChecks > 0 Then DiagnosticDetails = DiagnosticDetails & " Точных восстановлений материального префикса: " & _
        CStr(mCheckpointHits) & "/" & CStr(mCheckpointChecks) & "."
End Property
