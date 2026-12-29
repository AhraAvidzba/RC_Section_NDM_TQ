VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledWindowCorrector"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Ищет равновесие внутри фазового окна с замороженной принятой историей.
' Вспомогательные стадии снимают искусственный сдвиг проецированного остатка.
' Наружу передаётся только поле, проверенное при нулевом сдвиге.
Private Const DIRECT_CALLS As Long = 12
Private Const STAGE_CALLS As Long = 64
Private Const FIRST_STAGE As Double = 0.25
Private Const MINIMUM_STAGE As Double = 0.0078125
Private Const STAGE_TOLERANCE_SHARE As Double = 0.001
Private mWindow As CCoupledPhaseWindow, mLoadProjection As CCoupledLoadMinimaxProjection
Private mCoordinateCount As Long, mLoadOrigin As Double
Private mMapped() As Double, mDefect() As Double, mDefectScale As Double, mStageTolerance As Double
Private mSpan As Double, mDirectTrial As Boolean, mDefectStages As Boolean, mRestrictStageGrowth As Boolean
Private mPhasePivot As Long, mPhaseRatios() As Double
Private mOrthogonalTrust As Boolean, mPhaseReflector() As Double
Private mAffineResidual() As Double, mAffineJacobian() As Double, mAffineDefect() As Double
Private mAffineOptimizer As CCoupledMinimaxStep
Private mUseAffineLoad As Boolean
Private mEvaluations As Long, mResultantRejections As Long, mInitialNorm As Double

' Задаёт ширину окна относительно запрошенного шага и разрешённые стадии одной пробы.
Friend Sub Configure(ByVal span As Double, ByVal directTrial As Boolean, ByVal defectStages As Boolean, _
        ByVal restrictStageGrowth As Boolean, Optional ByVal orthogonalTrust As Boolean = False)
    If Not IsFiniteDouble(span) Or span < 1# Or (Not directTrial And Not defectStages) Then _
        Err.Raise 5, "CCoupledWindowCorrector", "Не заданы диапазон окна или стадии поправки."
    mSpan = span: mDirectTrial = directTrial: mDefectStages = defectStages: mRestrictStageGrowth = restrictStageGrowth
    mOrthogonalTrust = orthogonalTrust And (span = 1#)
End Sub

Friend Property Get Span() As Double
    Span = mSpan
End Property

' Возвращает число вычислений силовых невязок за последнюю пробу.
Friend Property Get Evaluations() As Long
    Evaluations = mEvaluations
End Property

' Считает сборки, отсеянные по уже известным интегральным усилиям на неизменном поле.
Friend Property Get ResultantRejections() As Long
    ResultantRejections = mResultantRejections
End Property

' Возвращает исходный максимум невязки до начала поправок.
Friend Property Get InitialNorm() As Double
    InitialNorm = mInitialNorm
End Property

' Выполняет прямую пробу, вспомогательные стадии или обе операции с общим бюджетом вычислений.
Friend Function TrySolve(ByVal window As CCoupledPhaseWindow, ByRef seed() As Double, ByVal maximumCalls As Long, _
        ByRef solution() As Double) As Boolean
    mEvaluations = 0: mResultantRejections = 0: mInitialNorm = -1#: mDefectScale = 0#
    mUseAffineLoad = False: Set mAffineOptimizer = Nothing
    If window Is Nothing Or maximumCalls < 1 Then Exit Function
    If mSpan < 1# Then Exit Function
    Set mWindow = window: Set mLoadProjection = New CCoupledLoadMinimaxProjection
    mPhasePivot = 0
    If mSpan = 1# Then
        If Not PrepareFixedPhase() Then Exit Function
    End If
    Dim residual() As Double, matrix() As Double, slope() As Double, initial() As Double
    Dim i As Long, rows As Long
    mCoordinateCount = UBound(seed): mLoadOrigin = seed(mCoordinateCount)
    If mCoordinateCount < 2 Then Exit Function
    If Not mWindow.TryCopyWindowLoadSlope(slope) Then
        If Not mWindow.TryEvaluate(seed, True, residual, matrix) Then Exit Function
        ReDim slope(1 To UBound(residual))
        For i = 1 To UBound(slope): slope(i) = matrix(mCoordinateCount, i): Next i
    End If
    rows = UBound(slope)
    ReDim initial(1 To mCoordinateCount - 1)
    If Not mLoadProjection.Prepare(slope, mCoordinateCount - 1) Then Exit Function
    ' Компактная система нужна, только когда устраняемые пары увеличивают размер таблицы.
    mUseAffineLoad = (mSpan > 1# And 4 * mLoadProjection.ResidualCount > 5 * rows)
    If mUseAffineLoad Then
        Set mAffineOptimizer = New CCoupledMinimaxStep
        mAffineOptimizer.EnableWindowBasis True
    End If
    For i = 1 To mCoordinateCount - 1: initial(i) = seed(i): Next i
    If Not TryEvaluate(initial, False, residual, matrix) Then Exit Function
    mEvaluations = 1: mDefect = residual: mInitialNorm = MaximumResidual(residual)
    If mUseAffineLoad Then mAffineDefect = mAffineResidual
    Dim result() As Double, used As Long, cap As Long, solved As Boolean
    If mDirectTrial Then
        If Not mDefectStages Or maximumCalls > mEvaluations + DIRECT_CALLS Then
            cap = CLng(GeomMin(DIRECT_CALLS, maximumCalls - mEvaluations))
            If cap > 0 Then
                solved = CorrectArc(initial, cap, result, used)
                mEvaluations = mEvaluations + used
            End If
        End If
    End If
    If Not solved And mDefectStages Then
        solved = RemoveDefect(initial, mInitialNorm, maximumCalls, mRestrictStageGrowth, mEvaluations)
    End If
    If Not solved Then Exit Function
    solution = mMapped: TrySolve = True
End Function

' Подготавливает исключение фазы с исходными осями шага или ортонормированным базисом плоскости.
Private Function PrepareFixedPhase() As Boolean
    Dim normal() As Double, column() As Double, i As Long, size As Long
    mWindow.CopyFixedPhaseNormal normal: size = UBound(normal)
    If size < 2 Then Exit Function
    If mOrthogonalTrust Then
        Dim space As New CCoupledNullSpace
        ReDim column(1 To 1, 1 To size)
        For i = 1 To size: column(1, i) = normal(i): Next i
        If Not space.Prepare(column, size, 1) Then Exit Function
        space.CopySingleReflector mPhaseReflector
    Else
        mPhasePivot = 1
        For i = 2 To size
            If Abs(normal(i)) > Abs(normal(mPhasePivot)) Then mPhasePivot = i
        Next i
        ReDim mPhaseRatios(1 To size)
        For i = 1 To size
            If i <> mPhasePivot Then mPhaseRatios(i) = -normal(i) / normal(mPhasePivot)
        Next i
    End If
    PrepareFixedPhase = True
End Function

' Исключает множитель нагрузки при чтении механических строк и накладывает сдвиг только для промежуточной стадии.
Private Function TryEvaluate(ByRef coordinates() As Double, ByVal withMatrix As Boolean, _
        ByRef residual() As Double, ByRef jacobian() As Double) As Boolean
    Dim full() As Double, raw() As Double, matrix() As Double, loadShift As Double, i As Long
    ReDim full(1 To mCoordinateCount)
    For i = 1 To mCoordinateCount - 1: full(i) = coordinates(i): Next i
    full(mCoordinateCount) = mLoadOrigin
    If Not mWindow.TryEvaluate(full, withMatrix, raw, matrix) Then Exit Function
    If Not mLoadProjection.TryReduce(raw, withMatrix, matrix, residual, jacobian, loadShift) Then Exit Function
    If mUseAffineLoad Then
        mAffineResidual = raw
        If withMatrix Then mAffineJacobian = matrix
        If mDefectScale <> 0# Then
            ' Сдвиг стадий коммутирует с линейным попарным исключением нагрузки.
            For i = 1 To UBound(raw): mAffineResidual(i) = mAffineResidual(i) - mDefectScale * mAffineDefect(i): Next i
        End If
    End If
    full(mCoordinateCount) = mLoadOrigin + loadShift
    If mDefectScale <> 0# Then
        For i = 1 To mLoadProjection.ResidualCount: residual(i) = residual(i) - mDefectScale * mDefect(i): Next i
    End If
    mMapped = full: TryEvaluate = True
End Function

' Проверяет исходное равновесие при полном снятии сдвига, а для промежуточной стадии только её собственную невязку.
Private Function StageConverged(ByVal score As Double) As Boolean
    If mDefectScale <> 0# Then
        StageConverged = (score <= mStageTolerance)
    Else
        If mWindow.ResultantsExcludeConvergence(mMapped) Then
            mResultantRejections = mResultantRejections + 1
            Exit Function
        End If
        Dim residual() As Double, unused() As Double
        If Not mWindow.TryEvaluate(mMapped, False, residual, unused) Then Exit Function
        StageConverged = mWindow.IsConverged(mMapped)
    End If
End Function

' Строит последовательность вспомогательных прогнозов и возвращается к исходным строкам в конце.
Private Function RemoveDefect(ByRef initial() As Double, ByVal initialNorm As Double, ByVal limit As Long, _
        ByVal restrictStageGrowth As Boolean, ByRef evaluations As Long) As Boolean
    Dim previous() As Double, current() As Double, prediction() As Double, result() As Double
    Dim residual() As Double, unused() As Double, reached As Double, prior As Double, stage As Double, fraction As Double
    Dim extrapolation As Double, pass As Long, i As Long, cap As Long, used As Long, solved As Boolean
    previous = initial: current = initial: fraction = FIRST_STAGE
    For pass = 1 To 20
        If evaluations + 2 >= limit Then Exit For
        stage = GeomMin(1#, reached + fraction)
        mDefectScale = 1# - stage
        mStageTolerance = 0.7 + STAGE_TOLERANCE_SHARE * mDefectScale * initialNorm
        prediction = current: extrapolation = 0#
        If reached > prior Then extrapolation = (stage - reached) / (reached - prior)
        For i = 1 To UBound(prediction): prediction(i) = current(i) + extrapolation * (current(i) - previous(i)): Next i
        If extrapolation > 0# Then
            evaluations = evaluations + 1
            If Not TryEvaluate(prediction, False, residual, unused) Then prediction = current
        End If
        cap = limit - evaluations
        If stage < 1# Then cap = CLng(GeomMin(cap, STAGE_CALLS))
        used = 0
        solved = CorrectArc(prediction, cap, result, used)
        evaluations = evaluations + used
        If solved Then
            previous = current: current = result: prior = reached: reached = stage
            If stage = 1# Then RemoveDefect = True: Exit For
            If Not restrictStageGrowth Or used <= DIRECT_CALLS Then fraction = GeomMin(0.5, 1.5 * fraction)
        Else
            fraction = 0.5 * fraction
            If fraction < MINIMUM_STAGE Then Exit For
        End If
    Next pass
    mDefectScale = 0#
End Function

' Уточняет поле ограниченным минимаксом. При ухудшении нормы пробует согласованную секущую или уменьшает шаг.
Private Function CorrectArc(ByRef initial() As Double, ByVal limit As Long, ByRef solution() As Double, _
        ByRef evaluations As Long) As Boolean
    Dim residual() As Double, matrix() As Double, trialResidual() As Double, unused() As Double
    Dim widths() As Double, planes() As Double, bounds() As Double, movement() As Double, trial() As Double
    Dim optimizer As New CCoupledMinimaxStep, radius As Double, old As Double, actual As Double, predicted As Double
    Dim fraction As Double, agreement As Double, pass As Long, cut As Long, i As Long, count As Long, accepted As Boolean
    Dim stepReady As Boolean, projectStep As Boolean, readable As Boolean
    Dim triedSecant As Boolean, acceptedSecant As Boolean, origin() As Double, change() As Double
    solution = initial: radius = 0.15
    optimizer.EnableWindowBasis True
    ReDim widths(1 To UBound(initial))
    For pass = 1 To limit
        If evaluations >= limit Then Exit Function
        evaluations = evaluations + 1
        If Not TryEvaluate(solution, True, residual, matrix) Then Exit Function
        old = MaximumResidual(residual)
        If StageConverged(old) Then CorrectArc = True: Exit Function
        origin = mMapped
        For i = 1 To UBound(initial): widths(i) = radius: Next i
        If Not mWindow.TryLinearize(mMapped, widths, planes, bounds, count, fixedPhaseEliminated:=(mSpan = 1#)) Then Exit Function
        stepReady = MinimizeInWindow(optimizer, solution, matrix, residual, widths, planes, bounds, count, movement, predicted)
        projectStep = False
        If Not stepReady Then
            ' Регуляризованный прогноз проецируется на точное окно перед расчётом отклика.
            ReDim planes(1 To UBound(widths), 1 To 2), bounds(1 To 2)
            stepReady = optimizer.TryRegularizedSlabStep(matrix, residual, widths, planes, bounds, movement, predicted)
            projectStep = stepReady
        End If
        If Not stepReady Then Exit Function
        accepted = False: fraction = 1#: triedSecant = False: acceptedSecant = False
        For cut = 0 To 7
            If evaluations >= limit Then Exit For
            trial = solution
            For i = 1 To UBound(initial): trial(i) = trial(i) + fraction * movement(i): Next i
            If projectStep Then
                If Not ProjectTrial(trial) Then GoTo ShortenTrial
            End If
            evaluations = evaluations + 1
            readable = TryEvaluate(trial, False, trialResidual, unused)
            If readable Then
                actual = MaximumResidual(trialResidual)
                If Not triedSecant And Not projectStep And cut <= 1 And actual >= old Then
                    triedSecant = True
                    ReDim change(1 To UBound(initial))
                    For i = 1 To UBound(initial): change(i) = trial(i) - solution(i): Next i
                    accepted = TrySecantTrial(optimizer, solution, origin, matrix, residual, trialResidual, change, _
                        widths, old, limit, evaluations, trial, actual)
                    acceptedSecant = accepted
                    If accepted Then Exit For
                    GoTo ShortenTrial
                End If
                accepted = (actual < old)
                If accepted Then Exit For
            End If
ShortenTrial:
            fraction = 0.5 * fraction
        Next cut
        If accepted Then
            solution = trial
            If StageConverged(actual) Then CorrectArc = True: Exit Function
            If Not acceptedSecant Then
                agreement = (old - actual) / GeomMax(0.000000000001, fraction * (old - predicted))
                If cut = 0 And agreement > 0.75 Then radius = GeomMin(0.6, 1.4 * radius)
                If cut > 3 Or agreement < 0.1 Then radius = 0.5 * radius
            End If
        Else
            radius = 0.25 * radius
        End If
        If radius < 0.000001 Then Exit Function
    Next pass
End Function

' Уточняет выпуклую область опорами конуса в пробных точках линейной поправки.
Private Function MinimizeInWindow(ByVal optimizer As CCoupledMinimaxStep, ByRef solution() As Double, _
        ByRef matrix() As Double, ByRef residual() As Double, ByRef widths() As Double, _
        ByRef planes() As Double, ByRef bounds() As Double, ByVal count As Long, _
        ByRef movement() As Double, ByRef predicted As Double, Optional ByVal allowAffine As Boolean = True) As Boolean
    Const MAXIMUM_CUTS As Long = 6
    Dim trial() As Double, row() As Double, cut As Long, i As Long, excess As Double, gap As Double
    ReDim Preserve planes(1 To UBound(solution), 1 To count + MAXIMUM_CUTS), bounds(1 To count + MAXIMUM_CUTS)
    For cut = 0 To MAXIMUM_CUTS
        If mOrthogonalTrust Then
            If Not MinimizeInPhaseBasis(optimizer, matrix, residual, widths, planes, bounds, count, movement, predicted) Then Exit Function
        ElseIf mPhasePivot > 0 Then
            If Not MinimizeOnFixedPhase(optimizer, matrix, residual, widths, planes, bounds, count, movement, predicted) Then Exit Function
        Else
            Dim solved As Boolean
            solved = False
            If allowAffine And mUseAffineLoad Then
                solved = TryMinimizeWithAffineLoad(matrix, residual, widths, planes, bounds, count, movement, predicted)
            End If
            If Not solved Then
                If Not optimizer.TryMinimizeConstrained(matrix, residual, widths, planes, bounds, count, movement, predicted) Then Exit Function
            End If
        End If
        If cut = MAXIMUM_CUTS Then Exit For
        trial = mMapped
        For i = 1 To UBound(solution): trial(i) = solution(i) + movement(i): Next i
        If Not mWindow.TryReadConeCut(trial, row, excess) Then Exit For
        If excess <= 0.000000000001 Then Exit For
        count = count + 1: gap = -excess
        For i = 1 To UBound(solution)
            planes(i, count) = row(i): gap = gap + row(i) * movement(i)
        Next i
        bounds(count) = GeomMax(0#, gap)
    Next cut
    MinimizeInWindow = True
End Function

' В ортонормированном базисе шаг остаётся на точной фазе и ограничивается по новым осям.
Private Function MinimizeInPhaseBasis(ByVal optimizer As CCoupledMinimaxStep, ByRef matrix() As Double, _
        ByRef residual() As Double, ByRef widths() As Double, ByRef planes() As Double, ByRef bounds() As Double, _
        ByVal count As Long, ByRef movement() As Double, ByRef predicted As Double) As Boolean
    Dim reducedMatrix() As Double, reducedPlanes() As Double, reducedWidths() As Double, reducedStep() As Double
    Dim i As Long, j As Long, size As Long, rows As Long, dot As Double
    size = UBound(widths): rows = UBound(residual)
    ReDim reducedMatrix(1 To size - 1, 1 To rows), reducedWidths(1 To size - 1)
    For j = 1 To rows
        dot = 0#
        For i = 1 To size: dot = dot + matrix(i, j) * mPhaseReflector(i): Next i
        For i = 2 To size: reducedMatrix(i - 1, j) = matrix(i, j) - 2# * dot * mPhaseReflector(i): Next i
    Next j
    For i = 2 To size: reducedWidths(i - 1) = widths(i): Next i
    If count > 0 Then
        ReDim reducedPlanes(1 To size - 1, 1 To count)
        For j = 1 To count
            dot = 0#
            For i = 1 To size: dot = dot + planes(i, j) * mPhaseReflector(i): Next i
            For i = 2 To size: reducedPlanes(i - 1, j) = planes(i, j) - 2# * dot * mPhaseReflector(i): Next i
        Next j
    End If
    If Not optimizer.TryMinimizeConstrained(reducedMatrix, residual, reducedWidths, reducedPlanes, bounds, count, _
            reducedStep, predicted) Then Exit Function
    dot = 0#: ReDim movement(1 To size)
    For i = 2 To size: dot = dot + reducedStep(i - 1) * mPhaseReflector(i): Next i
    movement(1) = -2# * dot * mPhaseReflector(1)
    For i = 2 To size: movement(i) = reducedStep(i - 1) - 2# * dot * mPhaseReflector(i): Next i
    MinimizeInPhaseBasis = True
End Function

' Исключает равенство фазы, сохраняя исходные ограничения всех компонентов доверительного шага.
Private Function MinimizeOnFixedPhase(ByVal optimizer As CCoupledMinimaxStep, ByRef matrix() As Double, _
        ByRef residual() As Double, ByRef widths() As Double, ByRef planes() As Double, ByRef bounds() As Double, _
        ByVal count As Long, ByRef movement() As Double, ByRef predicted As Double) As Boolean
    Dim reducedMatrix() As Double, reducedPlanes() As Double, reducedBounds() As Double
    Dim reducedWidths() As Double, reducedStep() As Double
    Dim i As Long, j As Long, index As Long, size As Long, rows As Long
    size = UBound(widths): rows = UBound(residual)
    If size < 2 Then Exit Function
    ReDim reducedMatrix(1 To size - 1, 1 To rows), reducedWidths(1 To size - 1)
    ReDim reducedPlanes(1 To size - 1, 1 To count + 2), reducedBounds(1 To count + 2)
    For j = 1 To count: reducedBounds(j) = bounds(j): Next j
    reducedBounds(count + 1) = widths(mPhasePivot): reducedBounds(count + 2) = widths(mPhasePivot)
    For i = 1 To size
        If i <> mPhasePivot Then
            index = index + 1
            reducedWidths(index) = widths(i)
            For j = 1 To rows
                reducedMatrix(index, j) = matrix(i, j) + mPhaseRatios(i) * matrix(mPhasePivot, j)
            Next j
            For j = 1 To count
                reducedPlanes(index, j) = planes(i, j) + mPhaseRatios(i) * planes(mPhasePivot, j)
            Next j
            reducedPlanes(index, count + 1) = mPhaseRatios(i)
            reducedPlanes(index, count + 2) = -mPhaseRatios(i)
        End If
    Next i
    If Not optimizer.TryMinimizeConstrained(reducedMatrix, residual, reducedWidths, reducedPlanes, reducedBounds, _
            count + 2, reducedStep, predicted) Then Exit Function
    ReDim movement(1 To size): index = 0
    For i = 1 To size
        If i <> mPhasePivot Then
            index = index + 1: movement(i) = reducedStep(index)
            movement(mPhasePivot) = movement(mPhasePivot) + mPhaseRatios(i) * movement(i)
        End If
    Next i
    MinimizeOnFixedPhase = True
End Function

' Правка ранга один воспроизводит отклик в измеренном секущем направлении.
Private Function TrySecantTrial(ByVal optimizer As CCoupledMinimaxStep, ByRef solution() As Double, _
        ByRef origin() As Double, ByRef matrix() As Double, ByRef residual() As Double, ByRef sample() As Double, _
        ByRef change() As Double, ByRef widths() As Double, ByVal old As Double, ByVal limit As Long, _
        ByRef evaluations As Long, ByRef trial() As Double, ByRef actual As Double) As Boolean
    If evaluations >= limit Then Exit Function
    Dim i As Long, j As Long, square As Double, discrepancy As Double, secant() As Double
    For j = 1 To UBound(change): square = square + change(j) ^ 2: Next j
    If square <= 0# Then Exit Function
    secant = matrix
    For i = 1 To UBound(residual)
        discrepancy = sample(i) - residual(i)
        For j = 1 To UBound(change): discrepancy = discrepancy - matrix(j, i) * change(j): Next j
        For j = 1 To UBound(change): secant(j, i) = secant(j, i) + discrepancy * (change(j) / square): Next j
    Next i
    Dim planes() As Double, bounds() As Double, correction() As Double, count As Long, predicted As Double
    Dim current() As Double, unused() As Double, fraction As Double, cut As Long
    mMapped = origin
    If Not mWindow.TryLinearize(origin, widths, planes, bounds, count, fixedPhaseEliminated:=(mSpan = 1#)) Then Exit Function
    If Not MinimizeInWindow(optimizer, solution, secant, residual, widths, planes, bounds, count, correction, predicted, False) Then Exit Function
    fraction = 1#
    For cut = 0 To 1
        If evaluations >= limit Then Exit Function
        trial = solution
        For j = 1 To UBound(change): trial(j) = trial(j) + fraction * correction(j): Next j
        evaluations = evaluations + 1
        If TryEvaluate(trial, False, current, unused) Then
            actual = MaximumResidual(current)
            If actual < old Then TrySecantTrial = True: Exit Function
        End If
        fraction = 0.5 * fraction
    Next cut
End Function

' Восстанавливает координату нагрузки только для проверки геометрии резервного прогноза.
Private Function ProjectTrial(ByRef coordinates() As Double) As Boolean
    Dim full() As Double, i As Long
    ReDim full(1 To mCoordinateCount)
    For i = 1 To mCoordinateCount - 1: full(i) = coordinates(i): Next i
    full(mCoordinateCount) = mLoadOrigin
    If Not mWindow.TryProject(full) Then Exit Function
    For i = 1 To mCoordinateCount - 1: coordinates(i) = full(i): Next i
    ProjectTrial = True
End Function

Private Function MaximumResidual(ByRef residual() As Double) As Double
    Dim i As Long
    For i = 1 To UBound(residual): MaximumResidual = GeomMax(MaximumResidual, Abs(residual(i))): Next i
End Function

' Решает исходную систему с дополнительной свободной координатой нагрузки.
' Геометрические ограничения не содержат нагрузку. Компактная и попарная задачи имеют один оптимум.
Private Function TryMinimizeWithAffineLoad(ByRef projected() As Double, ByRef residual() As Double, _
        ByRef widths() As Double, ByRef planes() As Double, ByRef bounds() As Double, ByVal count As Long, _
        ByRef movement() As Double, ByRef predicted As Double) As Boolean
    Dim size As Long, row As Long, i As Long
    Dim extendedWidths() As Double, extendedPlanes() As Double, correction() As Double
    Dim withLoad As Double, withoutLoad As Double, old As Double, value As Double, roundoff As Double
    size = UBound(widths)
    ReDim extendedWidths(1 To size + 1), extendedPlanes(1 To size + 1, 1 To UBound(bounds))
    For i = 1 To size: extendedWidths(i) = widths(i): Next i
    extendedWidths(size + 1) = -1# ' Скаляру нагрузки не соответствует физическая длина перемещений.
    For row = 1 To count
        For i = 1 To size: extendedPlanes(i, row) = planes(i, row): Next i
    Next row
    If Not mAffineOptimizer.TryMinimizeConstrained(mAffineJacobian, mAffineResidual, extendedWidths, _
        extendedPlanes, bounds, count, correction, withLoad) Then Exit Function
    For row = 1 To UBound(residual)
        value = residual(row): old = GeomMax(old, Abs(value))
        For i = 1 To size: value = value + projected(i, row) * correction(i): Next i
        withoutLoad = GeomMax(withoutLoad, Abs(value))
    Next row
    roundoff = 0.00000002 * GeomMax(1#, GeomMax(old, withLoad))
    If Abs(withoutLoad - withLoad) > roundoff Or withoutLoad >= old Then Exit Function
    ReDim movement(1 To size)
    For i = 1 To size: movement(i) = correction(i): Next i
    predicted = withoutLoad
    TryMinimizeWithAffineLoad = True
End Function
