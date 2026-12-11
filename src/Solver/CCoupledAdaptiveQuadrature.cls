VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledAdaptiveQuadrature"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Автоматический выбор локальной квадратуры по полной истории
' ==========================================================================
' Оценивает все уравнения и шесть усилий в фиксированном базисе и материале.
' Новые точки получают независимые три станции и всю историю. После выбора
' плана вызывающий заново решает равновесие и проверяет новую историю.
' Индикатор порядков не является строгой границей непрерывного решения.

Private Type TCell
    bounds(1 To 4) As Double
    orderX As Long
    orderY As Long
    depth As Long
    points As Long
    coarse() As Double
    reference() As Double
    check() As Double
    estimatedError() As Double
End Type

Private Type TDoubleStorage
    value As Double
End Type

Private Type TDoubleParts
    low As Long
    high As Long
End Type

Private Const QUERY_LIMIT_ERROR As Long = vbObjectError + 1873
Private mSource As CCoupledElasticState, mMaterial As CCoupledConcreteResponse
Private mWallBudget As CCoupledWallBudget, mValidResult As Boolean
Private mHistory As Collection, mBudget() As Double, mCache As Object
Private mContexts As CCoupledIntegrationContextCache
Private mCells() As TCell, mCellCount As Long, mStates As Long, mComponents As Long
Private mMaximumCells As Long, mMaximumPoints As Long, mMaximumQueries As Long
Private mQueries As Long, mMaterialPoints As Long, mReady As Boolean, mExecuted As Boolean
Private mBestGuide As CCoupledIntegrationGuide, mBestRatio As Double, mBestPoints As Long
Private mReason As String, mTarget As Double, mWorstState As Long, mWorstComponent As Long

' Закрепляет копию истории и отдельные бюджеты состояний в пределах неизменного исходного базиса и материала.
' Пределы числа ячеек, силовых точек и обращений ограничивают работу; их достижение не означает разрушение.
Friend Sub Initialize(ByVal source As CCoupledElasticState, ByVal material As CCoupledConcreteResponse, _
        ByVal history As Collection, ByRef normalizedBudgets() As Double, _
        Optional ByVal maximumPoints As Long = 600, Optional ByVal maximumCells As Long = 64, _
        Optional ByVal maximumQueries As Long = 512, Optional ByVal planningTarget As Double = 0.75, _
        Optional ByVal wallBudget As CCoupledWallBudget = Nothing, _
        Optional ByVal contexts As CCoupledIntegrationContextCache = Nothing)
    If mReady Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "Для другой истории создайте новый контроллер квадратуры."
    RequireFinite planningTarget
    If source Is Nothing Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "Подготовьте базис сечения."
    If material Is Nothing Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "Подготовьте исходный закон бетона."
    If history Is Nothing Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "Передайте полную историю полей."
    If history.count < 1 Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "История полей не может быть пустой."
    If LBound(normalizedBudgets) <> 1 Or UBound(normalizedBudgets) <> history.count Then _
        Err.Raise 5, "CCoupledAdaptiveQuadrature", "Задайте отдельный бюджет интегрирования каждого состояния."
    If maximumPoints < 25 Or maximumCells < 1 Or maximumQueries < 3 Or planningTarget <= 0# Or planningTarget > 1# Then _
        Err.Raise 5, "CCoupledAdaptiveQuadrature", "Проверьте пределы работы и целевую долю бюджета квадратуры."
    Set mSource = source: Set mMaterial = material: Set mHistory = New Collection
    Set mWallBudget = wallBudget
    If Not contexts Is Nothing Then contexts.RequireCompatible source, material
    Set mContexts = contexts
    mStates = history.count: mComponents = source.DegreeCount + 6
    Dim state As Long, degree As Long, field() As Double
    For state = 1 To mStates
        RequireFinite normalizedBudgets(state)
        If normalizedBudgets(state) <= 0# Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "Бюджет интегрирования должен быть положительным."
        field = history(state)
        If LBound(field) <> 1 Or UBound(field) <> source.DegreeCount Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "История не соответствует исходному базису."
        For degree = 1 To UBound(field): RequireFinite field(degree): Next degree
        mHistory.Add field
    Next state
    mBudget = normalizedBudgets: mMaximumPoints = maximumPoints: mMaximumCells = maximumCells
    mMaximumQueries = maximumQueries: mTarget = planningTarget
    Set mCache = CreateObject("Scripting.Dictionary")
    ReDim mCells(1 To maximumCells)
    mBestRatio = 1E+300: mReady = True
End Sub

' Принимает достаточное повышение порядка без перебора дроблений; иначе выбирает уточнение по снижению глобальной ошибки на точку.
' Ограниченный лучший план пригоден только при IsWithinBudget; неудача контроля не является разрушением сечения.
Friend Function SelectPlan(Optional ByVal initialGuide As CCoupledIntegrationGuide = Nothing) As Boolean
    If Not mReady Or mExecuted Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "Подготовьте новый контроллер для однократного выбора плана."
    mExecuted = True
    On Error GoTo Failed
    Dim bounds() As Double, localBounds(1 To 4) As Double, cell As Long, component As Long
    If initialGuide Is Nothing Then mSource.CopyIntegrationCells bounds Else initialGuide.CopyPartition bounds
    If UBound(bounds, 1) > mMaximumCells Then
        mReason = "Число исходных интервалов сплайнов превышает предел ячеек контроля."
        Exit Function
    End If
    Dim initialX As Long, initialY As Long
    For cell = 1 To UBound(bounds, 1)
        For component = 1 To 4: localBounds(component) = bounds(cell, component): Next component
        mCellCount = mCellCount + 1
        initialX = 5: initialY = 5
        If Not initialGuide Is Nothing Then initialGuide.PartitionOrders cell, initialX, initialY
        BuildCell localBounds, initialX, initialY, 0, mCells(mCellCount)
    Next cell
    Dim totalError() As Double, points As Long, ratio As Double
    ratio = CurrentError(totalError, points)
    If points > mMaximumPoints Then
        mReason = "Исходная квадратура превышает предел силовых точек контроля."
        Exit Function
    End If
    RememberBest ratio, points
    If Not initialGuide Is Nothing Then
        If ratio <= 1# Then
            CompleteResult
            SelectPlan = mValidResult
            Exit Function
        End If
    End If
    Dim attempt As Long, selected As Long, optionIndex As Long, candidateCount As Long
    Dim candidate(1 To 2) As TCell, bestCandidate(1 To 2) As TCell, bestCount As Long
    Dim candidatePoints As Long, candidateRatio As Double, score As Double, bestScore As Double
    Dim left(1 To 4) As Double, right(1 To 4) As Double, nx As Long, ny As Long, cut As Double, candidateDepth As Long
    For attempt = 1 To mMaximumQueries
        If ratio <= mTarget Then Exit For
        selected = LargestContribution(mWorstState, mWorstComponent)
        If selected = 0 Then Exit For
        bestCount = 0: bestScore = -1E+300
        For optionIndex = 1 To 4
            For component = 1 To 4
                left(component) = mCells(selected).bounds(component): right(component) = left(component)
            Next component
            nx = mCells(selected).orderX: ny = mCells(selected).orderY: candidateCount = 1
            candidateDepth = mCells(selected).depth
            Select Case optionIndex
                Case 1
                    If nx >= 13 Then GoTo NextOption
                    nx = CLng(GeomMin(13#, nx + 2#))
                Case 2
                    If ny >= 13 Then GoTo NextOption
                    ny = CLng(GeomMin(13#, ny + 2#))
                Case 3, 4
                    If mCellCount >= mMaximumCells Or mCells(selected).depth >= 16 Then GoTo NextOption
                    candidateCount = 2: nx = 4: ny = 4
                    candidateDepth = candidateDepth + 1
                    If optionIndex = 3 Then
                        cut = left(1) + 0.5 * (left(3) - left(1)): left(3) = cut: right(1) = cut
                    Else
                        cut = left(2) + 0.5 * (left(4) - left(2)): left(4) = cut: right(2) = cut
                    End If
                    If left(3) - left(1) <= 4# * GEOM_TOLERANCE Or left(4) - left(2) <= 4# * GEOM_TOLERANCE Then GoTo NextOption
            End Select
            BuildCell left, nx, ny, candidateDepth, candidate(1)
            If candidateCount = 2 Then BuildCell right, nx, ny, candidateDepth, candidate(2)
            candidatePoints = points - mCells(selected).points + candidate(1).points
            If candidateCount = 2 Then candidatePoints = candidatePoints + candidate(2).points
            If candidatePoints > mMaximumPoints Then GoTo NextOption
            candidateRatio = ReplacementError(totalError, selected, candidate, candidateCount)
            score = (ratio - candidateRatio) / GeomMax(1#, candidatePoints - points)
            If bestCount = 0 Or score > bestScore Or candidateRatio <= mTarget Then
                bestScore = score: bestCount = candidateCount
                CopyCell candidate(1), bestCandidate(1)
                If candidateCount = 2 Then CopyCell candidate(2), bestCandidate(2)
            End If
            If candidateRatio <= mTarget Then Exit For ' Достаточный план уже проверен по всей истории; дополнительные варианты не нужны для подтверждения его точности.
NextOption:
        Next optionIndex
        If bestCount = 0 Then
            mReason = "Дальнейшее уточнение ограничено числом точек, ячеек или глубиной разбиения."
            Exit For
        End If
        CopyCell bestCandidate(1), mCells(selected)
        If bestCount = 2 Then
            mCellCount = mCellCount + 1: CopyCell bestCandidate(2), mCells(mCellCount)
        End If
        ratio = CurrentError(totalError, points)
        RememberBest ratio, points
    Next attempt
    CompleteResult
    SelectPlan = mValidResult
    Exit Function
Failed:
    Dim number As Long, reason As String
    number = Err.number: reason = Err.description: Err.Clear
    mReason = reason
    If number = QUERY_LIMIT_ERROR Or number = vbObjectError + 1874 Then
        CompleteResult
        SelectPlan = mValidResult
    Else
        mValidResult = False
        mReason = "Не удалось проверить квадратуру: " & reason
    End If
End Function

' Суммирует индикаторы без компенсации соседних ошибок по всей истории и всем уравнениям.
Private Function CurrentError(ByRef totalError() As Double, ByRef points As Long) As Double
    Dim estimate As New CCoupledIntegrationError: estimate.Initialize mSource.DegreeCount, mBudget
    Dim cell As Long, coarse() As Double, reference() As Double
    points = 0
    For cell = 1 To mCellCount
        estimate.AddNormalizedCell mCells(cell).coarse, mCells(cell).reference, mCells(cell).check
        points = points + mCells(cell).points
    Next cell
    estimate.CopyTotals coarse, reference, totalError
    CurrentError = estimate.MaximumRatio(mWorstState, mWorstComponent)
End Function

' Выбирает участок, дающий наибольший вклад в фактически определяющее глобальное уравнение.
Private Function LargestContribution(ByVal state As Long, ByVal component As Long) As Long
    Dim cell As Long, maximum As Double
    For cell = 1 To mCellCount
        If mCells(cell).estimatedError(state, component) > maximum Then
            maximum = mCells(cell).estimatedError(state, component): LargestContribution = cell
        End If
    Next cell
End Function

' Сравнивает кандидат по всем компонентам, чтобы исправление одного уравнения не скрывало ухудшение другого.
Private Function ReplacementError(ByRef totalError() As Double, ByVal replaced As Long, ByRef candidate() As TCell, ByVal count As Long) As Double
    Dim state As Long, component As Long, value As Double
    For component = 1 To mComponents
        For state = 1 To mStates
            value = GeomMax(0#, totalError(state, component) - mCells(replaced).estimatedError(state, component)) + candidate(1).estimatedError(state, component)
            If count = 2 Then value = value + candidate(2).estimatedError(state, component)
            ReplacementError = GeomMax(ReplacementError, value / mBudget(state))
        Next state
    Next component
End Function

' Сохраняет неизменяемый лучший план только целиком, включая пустые части габарита с отверстиями.
Private Sub RememberBest(ByVal ratio As Double, ByVal points As Long)
    If ratio > mBestRatio Then Exit Sub
    If ratio = mBestRatio And Not mBestGuide Is Nothing Then
        If points >= mBestPoints Then Exit Sub
    End If
    Dim bounds() As Double, cell As Long, component As Long
    ReDim bounds(1 To mCellCount, 1 To 6)
    For cell = 1 To mCellCount
        For component = 1 To 4: bounds(cell, component) = mCells(cell).bounds(component): Next component
        bounds(cell, 5) = mCells(cell).orderX: bounds(cell, 6) = mCells(cell).orderY
    Next cell
    SortPlanRows bounds
    Dim guide As New CCoupledIntegrationGuide: guide.InitializePartition bounds
    Set mBestGuide = guide: mBestRatio = ratio: mBestPoints = points
End Sub

' Разделяет подтверждённый бюджет истории и прекращение уточнения по вычислительному ограничению.
Private Sub CompleteResult()
    mValidResult = False
    If Not mBestGuide Is Nothing Then mValidResult = (mBestRatio <= 1#)
    If mValidResult Then
        If Len(mReason) > 0 Then mReason = mReason & " "
        mReason = mReason & "Индикатор выбранного плана укладывается в бюджет заданной истории. После повторного решения нужна новая проверка."
    Else
        If Len(mReason) > 0 Then mReason = mReason & " "
        mReason = mReason & "Точность интегрирования не подтверждена; физический предел сечения этим не определяется."
    End If
End Sub

' Возвращает неизменяемый лучший план; наличие плана само по себе не подтверждает точность.
Friend Property Get ResultGuide() As CCoupledIntegrationGuide
    Set ResultGuide = mBestGuide
End Property

' Подтверждает только индикатор текущей заданной истории, а не будущего повторного решения.
Friend Property Get IsWithinBudget() As Boolean
    IsWithinBudget = mValidResult
End Property

' Возвращает худшее отношение индикатора к заданному бюджету по всей истории.
Friend Property Get MaximumErrorRatio() As Double
    MaximumErrorRatio = mBestRatio
End Property

' Возвращает фактическое число силовых точек лучшего плана без граничных точек материала.
Friend Property Get ForcePointCount() As Long
    ForcePointCount = mBestPoints
End Property

' Возвращает число уникальных расчётов правила на неизменной полной истории.
Friend Property Get QueryCount() As Long
    QueryCount = mQueries
End Property

' Возвращает число материальных координат, просмотренных при построении плана; каждая имеет три станции.
Friend Property Get MaterialQueryPointCount() As Long
    MaterialQueryPointCount = mMaterialPoints
End Property

' Объясняет достижение точности либо конкретное ограничение контроллера без вывода о прочности.
Friend Property Get ResultComment() As String
    ResultComment = mReason
End Property

' Получает интеграл одного правила, повторно используя только точные границы и порядки в собственной фиксированной истории.
Private Function RuleIntegral(ByRef bounds() As Double, ByVal orderX As Long, ByVal orderY As Long, ByRef points As Long) As Double()
    If Not mWallBudget Is Nothing Then mWallBudget.RequireAvailable
    Dim key As String, index As Long
    For index = 1 To 4: key = key & DoubleKey(bounds(index)): Next index
    key = key & ":" & CStr(orderX) & ":" & CStr(orderY)
    Dim saved As Variant, values() As Double
    If mCache.Exists(key) Then
        saved = mCache(key): values = saved(0): points = CLng(saved(1))
        RuleIntegral = values
        Exit Function
    End If
    If mQueries >= mMaximumQueries Then Err.Raise QUERY_LIMIT_ERROR, "CCoupledAdaptiveQuadrature", "Достигнут предел обращений контроля квадратуры."
    If Not mContexts Is Nothing Then
        values = mContexts.EvaluateHistory(bounds, orderX, orderY, mHistory, points, mWallBudget)
    Else
        Dim sample As CCoupledElasticState
        Set sample = mSource.CreateCellIntegrationProbe(bounds(1), bounds(2), bounds(3), bounds(4), orderX, orderY)
        If sample Is Nothing Then
            ReDim values(1 To mStates, 1 To mComponents): points = 0
        Else
            Dim center As CCoupledConcreteResponse, plus As CCoupledConcreteResponse, minus As CCoupledConcreteResponse
            Set center = mMaterial.CreateFreshResponse(sample.pointCount)
            Set plus = mMaterial.CreateFreshResponse(sample.pointCount): Set minus = mMaterial.CreateFreshResponse(sample.pointCount)
            Dim integrand As New CCoupledHistoryIntegrand: integrand.Initialize sample, center, plus, minus
            values = integrand.EvaluateHistory(mHistory, mWallBudget): points = sample.pointCount
        End If
    End If
    mQueries = mQueries + 1: mMaterialPoints = mMaterialPoints + points
    mCache.Add key, Array(values, points)
    RuleIntegral = values
End Function

' Строит один лист плана с отдельной старшей проверкой13/11 без погашения ошибок соседних участков.
Private Sub BuildCell(ByRef bounds() As Double, ByVal orderX As Long, ByVal orderY As Long, ByVal depth As Long, ByRef cell As TCell)
    Dim index As Long, unusedPoints As Long
    For index = 1 To 4: cell.bounds(index) = bounds(index): Next index
    cell.orderX = orderX: cell.orderY = orderY: cell.depth = depth
    cell.coarse = RuleIntegral(bounds, orderX, orderY, cell.points)
    cell.reference = RuleIntegral(bounds, 13, 13, unusedPoints)
    cell.check = RuleIntegral(bounds, 11, 11, unusedPoints)
    ReDim cell.estimatedError(1 To mStates, 1 To mComponents)
    Dim state As Long, component As Long
    For component = 1 To mComponents
        For state = 1 To mStates
            cell.estimatedError(state, component) = Abs(cell.coarse(state, component) - cell.reference(state, component)) + _
                Abs(cell.reference(state, component) - cell.check(state, component))
        Next state
    Next component
End Sub

' Копирует данные листа, не передавая изменяемые массивы через Variant внешнему вызывающему.
Private Sub CopyCell(ByRef source As TCell, ByRef target As TCell)
    Dim index As Long
    For index = 1 To 4: target.bounds(index) = source.bounds(index): Next index
    target.orderX = source.orderX: target.orderY = source.orderY: target.depth = source.depth: target.points = source.points
    target.coarse = source.coarse: target.reference = source.reference: target.check = source.check: target.estimatedError = source.estimatedError
End Sub

' Сохраняет все биты Double, включая знак нуля; десятичное округление ключей запрещено.
Private Function DoubleKey(ByVal value As Double) As String
    Dim number As TDoubleStorage, parts As TDoubleParts
    number.value = value: LSet parts = number
    DoubleKey = right$("00000000" & Hex$(parts.low), 8) & right$("00000000" & Hex$(parts.high), 8)
End Function

' Исключает неопределённые численные входы до сравнения с бюджетом.
Private Sub RequireFinite(ByVal value As Double)
    Dim zero As Double
    If value <> value Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "В контроле квадратуры получено неопределённое число."
    zero = value - value
    If zero <> 0# Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "В контроле квадратуры получено неконечное число."
End Sub

' Готовит исходное правило Gauss5 на каждом интервале базиса без использования рассчитанного поля.
Friend Function CreateInitialGuide(ByVal source As CCoupledElasticState) As CCoupledIntegrationGuide
    If source Is Nothing Then Err.Raise 5, "CCoupledAdaptiveQuadrature", "Подготовьте геометрический базис исходной квадратуры."
    Dim cells() As Double, bounds() As Double, cell As Long, component As Long
    source.CopyIntegrationCells cells
    ReDim bounds(1 To UBound(cells, 1), 1 To 6)
    For cell = 1 To UBound(cells, 1)
        For component = 1 To 4: bounds(cell, component) = cells(cell, component): Next component
        bounds(cell, 5) = 5#: bounds(cell, 6) = 5#
    Next cell
    SortPlanRows bounds
    Dim guide As New CCoupledIntegrationGuide: guide.InitializePartition bounds
    Set CreateInitialGuide = guide
End Function

' Сопоставляет полные планы без округления; порядок записи прямоугольников не влияет на их тождественность.
Friend Function PlansEqual(ByVal first As CCoupledIntegrationGuide, ByVal second As CCoupledIntegrationGuide) As Boolean
    If first Is Nothing Then
        PlansEqual = (second Is Nothing)
        Exit Function
    End If
    If second Is Nothing Then Exit Function
    Dim a() As Double, b() As Double, cell As Long, component As Long
    CopyCanonicalPlan first, a: CopyCanonicalPlan second, b
    If UBound(a, 1) <> UBound(b, 1) Then Exit Function
    For cell = 1 To UBound(a, 1)
        For component = 1 To 6
            If DoubleKey(a(cell, component)) <> DoubleKey(b(cell, component)) Then Exit Function
        Next component
    Next cell
    PlansEqual = True
End Function

' Раскрывает короткий формат четырёх границ в точный шестиколоночный план с явными порядками.
Private Sub CopyCanonicalPlan(ByVal guide As CCoupledIntegrationGuide, ByRef bounds() As Double)
    Dim original() As Double, cell As Long, component As Long, nx As Long, ny As Long
    guide.CopyPartition original
    ReDim bounds(1 To UBound(original, 1), 1 To 6)
    For cell = 1 To UBound(original, 1)
        For component = 1 To 4: bounds(cell, component) = original(cell, component): Next component
        guide.PartitionOrders cell, nx, ny: bounds(cell, 5) = nx: bounds(cell, 6) = ny
    Next cell
    SortPlanRows bounds
End Sub

' Устанавливает единый обход ячеек WCS, чтобы повторный выбор не вызывал перестановку точек при том же разбиении.
Private Sub SortPlanRows(ByRef bounds() As Double)
    Dim i As Long, j As Long, component As Long, comparison As Long, value As Double
    For i = 2 To UBound(bounds, 1)
        j = i
        Do While j > 1
            comparison = 0
            For component = 1 To 6
                If bounds(j - 1, component) < bounds(j, component) Then comparison = -1: Exit For
                If bounds(j - 1, component) > bounds(j, component) Then comparison = 1: Exit For
                comparison = StrComp(DoubleKey(bounds(j - 1, component)), DoubleKey(bounds(j, component)), vbBinaryCompare)
                If comparison <> 0 Then Exit For
            Next component
            If comparison <= 0 Then Exit Do
            For component = 1 To 6
                value = bounds(j - 1, component): bounds(j - 1, component) = bounds(j, component): bounds(j, component) = value
            Next component
            j = j - 1
        Loop
    Next i
End Sub




