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
Private mPeak As Double, mError As Double, mActual() As Double, mDesign As Boolean, mByDrop As Boolean
Private mPeakFields As Collection
Private mCheckpointChecks As Long, mCheckpointHits As Long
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
        End If
        If material Then Exit Do
        trace.ReadPoint trace.Count, fraction, load
        Dim tailActual() As Double
        mDetails = "Не проверено равновесие после максимума."
        If Not ReadAcceptedPoint(branch, fields, fields.Count, load, tailError, tailActual) Then Exit Function
        mDetails = "После пика " & CStr(top) & " достигнуто " & CStr(load) & _
            ". Неопределённости равновесий " & CStr(estimate) & " и " & CStr(tailError) & "."
        If mPolicy.HasRequiredPeakDrop(top, estimate, load, tailError) Then Exit Do
        If Not branch.AdvanceDropWitness Then Exit Function
    Loop
    If mBudget.IsExpired Then Exit Function
    If material Then mDetails = "Материальное ограничение после максимума принятой ветви " & CStr(top) & "."
    Set mPeakFields = New Collection
    For i = 1 To peak
        field = fields(i): mPeakFields.Add field: trace.ReadPoint i, fraction, load
        If fraction = 1# And load = 1# Then mDesign = True
    Next i
    mPeak = top: mActual = actual: mError = estimate: mByDrop = Not material
    Confirm = True
End Function

' Восстанавливает состояние перед точкой и проверяет её усилия без изменения основной истории.
Private Function ReadAcceptedPoint(ByVal branch As CCoupledFieldContinuation, ByVal fields As Collection, _
        ByVal index As Long, ByVal factor As Double, ByRef estimate As Double, ByRef actual() As Double) As Boolean
    Dim pointActual As Variant, restored As Boolean
    mCheckpointChecks = mCheckpointChecks + 1
    If Not mSource.TryRecordedPeakError(mSpec, mOffset, mDirection, fields, index, factor, estimate, _
        mIterations, pointActual, branch.CheckpointBefore(index), restored, mObserver) Then Exit Function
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

' Возвращает численные причины принятия или отказа без ввода-вывода и изменения состояния.
Friend Property Get DiagnosticDetails() As String
    DiagnosticDetails = mDetails
    If mCheckpointChecks > 0 Then DiagnosticDetails = DiagnosticDetails & " Точных восстановлений материального префикса: " & _
        CStr(mCheckpointHits) & "/" & CStr(mCheckpointChecks) & "."
End Property
