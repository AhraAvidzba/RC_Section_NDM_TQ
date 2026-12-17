Attribute VB_Name = "modForcePointResults"
Option Explicit

' ==========================================================================
' Сохранение и выбор силовых точек для вывода связанного НДС
' ==========================================================================
' В аннотациях один набор координат может соответствовать нескольким НДС.
' Связь задают номер запуска, сочетание, профиль и вид принятого состояния.

Public Const FORCE_POINT_DISPLAY_KEY As String = "Output.ForcePoints"
Public Const FORCE_POINT_LAYER As String = "RC_NDM_ForcePoints"
Private Const POINT_KIND As String = "COUPLED_FORCE_POINT"
Private Const STATE_KIND As String = "COUPLED_FORCE_POINT_SET"

' Выделяет расчётные записи, которые нельзя переносить в исходную геометрию.
Public Function IsForcePointAnnotation(ByVal kind As String) As Boolean
    IsForcePointAnnotation = (kind = POINT_KIND Or kind = STATE_KIND)
End Function

' Собирает ссылки на опубликованные планы. Планы одного оператора общие для его НДС.
Public Function CollectForcePointAnnotations(ByVal batch As CBatchSectionCalculator, _
        ByVal plans As Collection, ByVal bindings As Collection) As Long
    If batch Is Nothing Then Exit Function
    Dim i As Long, j As Long, planIndex As Long
    Dim combination As CCombinationResult, repository As CStateRepository, state As CSectionStateResult
    Dim fields As CCoupledFieldSnapshot, plan As CCoupledForcePointSnapshot
    For i = 1 To batch.Count
        Set combination = batch.ResultAt(i): Set repository = combination.StateRepository
        For j = 1 To repository.StateCount
            Set state = repository.StateAt(j)
            Set fields = state.CoupledFields
            If Not fields Is Nothing Then
                Set plan = fields.ForcePoints
                If Not plan Is Nothing Then
                    planIndex = SavedForcePointPlanIndex(plans, plan)
                    If planIndex = 0 Then
                        plans.Add plan: planIndex = plans.Count
                        CollectForcePointAnnotations = CollectForcePointAnnotations + plan.Count
                    End If
                    bindings.Add Array(batch.CombinationID(i), combination.ProfileId, state.StateTypeText, planIndex)
                End If
            End If
        Next j
    Next i
    CollectForcePointAnnotations = CollectForcePointAnnotations + bindings.Count
End Function

' Планы совпадают только тогда, когда оба состояния ссылаются на один снимок.
Private Function SavedForcePointPlanIndex(ByVal plans As Collection, ByVal plan As CCoupledForcePointSnapshot) As Long
    Dim i As Long, stored As CCoupledForcePointSnapshot
    For i = 1 To plans.Count
        Set stored = plans(i)
        If stored Is plan Then
            SavedForcePointPlanIndex = i
            Exit Function
        End If
    Next i
End Function

' Добавляет наборы и их привязки в общий блок расчётных аннотаций.
Public Sub PutForcePointRows(ByRef data() As Variant, ByRef row As Long, ByVal runID As Double, _
        ByVal plans As Collection, ByVal bindings As Collection)
    Dim binding As Variant, i As Long, point As Long, plan As CCoupledForcePointSnapshot
    Dim planID As String, x As Double, y As Double
    For i = 1 To plans.Count
        Set plan = plans(i): planID = CStr(i)
        For point = 1 To plan.Count
            plan.Point point, x, y
            data(row, 1) = runID: data(row, 2) = POINT_KIND
            data(row, 3) = "ForcePoint_" & planID & "_" & CStr(point)
            data(row, 4) = x: data(row, 5) = y
            data(row, 16) = planID: data(row, 17) = point: data(row, 23) = "mm"
            row = row + 1
        Next point
    Next i
    For Each binding In bindings
        data(row, 1) = runID: data(row, 2) = STATE_KIND
        data(row, 3) = "ForcePointState_" & CStr(row)
        data(row, 14) = binding(0): data(row, 16) = CStr(binding(3))
        data(row, 24) = SectionOptionalJson("ProfileId", CStr(binding(1)), "StateType", CStr(binding(2)))
        row = row + 1
    Next binding
End Sub

' Возвращает координаты в мм из текущего источника. Старый снимок, плоское
' состояние и снимок одной геометрии могут не содержать силовых точек.
Public Function ReadSavedForcePoints(ByVal workbook As Object, ByVal runID As Double, ByVal combinationID As String, _
        ByVal profileID As String, ByVal stateType As String, Optional ByRef data As Variant) As Variant
    If IsMissing(data) Then data = ReadAnchoredResultTable(workbook, "rngNDMSectionAnnotations")
    If Not HasResultTableRows(data) Then Exit Function
    Dim row As Long, info As Object, planID As String
    Dim anchor As Object: Set anchor = workbook.Names.Item("rngNDMSectionAnnotations").RefersToRange
    For row = 2 To UBound(data, 1)
        If SafeText(data(row, 2)) = STATE_KIND And SafeText(data(row, 14)) = combinationID Then
            Set info = ReadSectionOptionalJson(SafeText(data(row, 24)))
            If SectionOptionalText(info, "ProfileId") = profileID And SectionOptionalText(info, "StateType") = stateType Then
                If ReadGeometryNumber(data, anchor, row, 1) <> runID Or Len(planID) > 0 Then RaiseForcePointReadError
                planID = SafeText(data(row, 16))
                If Len(planID) = 0 Then RaiseForcePointReadError
            End If
        End If
    Next row
    If Len(planID) = 0 Then Exit Function
    Dim count As Long, index As Long, coordinates() As Double
    For row = 2 To UBound(data, 1)
        If SafeText(data(row, 2)) = POINT_KIND And SafeText(data(row, 16)) = planID Then count = count + 1
    Next row
    If count = 0 Then RaiseForcePointReadError
    ReDim coordinates(1 To 2, 1 To count)
    For row = 2 To UBound(data, 1)
        If SafeText(data(row, 2)) = POINT_KIND And SafeText(data(row, 16)) = planID Then
            index = index + 1
            If ReadGeometryNumber(data, anchor, row, 1) <> runID Or SafeText(data(row, 23)) <> "mm" Or _
                    ReadGeometryNumber(data, anchor, row, 17) <> index Then RaiseForcePointReadError
            coordinates(1, index) = ReadGeometryNumber(data, anchor, row, 4)
            coordinates(2, index) = ReadGeometryNumber(data, anchor, row, 5)
        End If
    Next row
    ReadSavedForcePoints = coordinates
End Function

' Сообщает о нарушенном контракте снимка до построения схемы или экспорта.
Private Sub RaiseForcePointReadError()
    Err.Raise vbObjectError + 4379, "ReadSavedForcePoints", "Нарушена привязка сохранённых силовых точек. Повторите расчёт."
End Sub
