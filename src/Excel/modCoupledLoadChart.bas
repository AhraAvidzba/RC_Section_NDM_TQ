Attribute VB_Name = "modCoupledLoadChart"
Option Explicit

' ==========================================================================
' График принятых шагов связанного расчёта на Results
' ==========================================================================
' Читает свойства выбранного сочетания. Общая ветвь и независимые истории используют
' одну меру по оси X. Численная остановка сама по себе не подтверждает максимум.

Public Const COUPLED_TRACE_DIRECT As String = "Coupled.Trace.Direct."
Public Const COUPLED_TRACE_CAPACITY As String = "Coupled.Trace.Capacity."
Private Const TRACE_PREFIX As String = "Coupled.Trace."
Private Const TRACE_CHART As String = "chtNDMCoupledLoadTrace"

' Обновляет диаграмму при наличии сохранённых точек. Плоское сочетание,
' предварительная геометрия и снимки без истории освобождают место.
Public Function TryUpdateCoupledLoadChart(ByVal workbook As Object, ByVal settings As CSystemSettingsReader) As String
    On Error GoTo Failed
    Dim properties As Variant, source As CResultReadSource
    Set source = CurrentResultSource(workbook)
    If source Is Nothing Then
        properties = ReadPhysicalResultTable(workbook, "rngNDMSectionProperties")
    ElseIf Not source.IsGeometryPreview Then
        If source.HasTable("LoadCase.Properties") Then properties = source.Table("LoadCase.Properties")
    End If
    If Not HasResultTableRows(properties) Then ClearCoupledLoadChart workbook: Exit Function
    Dim combination As String, values As Object, row As Long, key As String
    For row = 2 To UBound(properties, 1)
        If Left$(CStr(properties(row, 3)), Len(TRACE_PREFIX)) = TRACE_PREFIX Then Exit For
    Next row
    If row > UBound(properties, 1) Then ClearCoupledLoadChart workbook: Exit Function
    combination = ReadOutputCombinationID(workbook, settings)
    Set values = CreateObject("Scripting.Dictionary")
    For row = 2 To UBound(properties, 1)
        If StrComp(CStr(properties(row, 2)), combination, vbTextCompare) = 0 Then
            key = CStr(properties(row, 3))
            If Left$(key, Len(TRACE_PREFIX)) = TRACE_PREFIX Or Left$(key, 17) = "Coupled.Capacity." Or key = "LambdaCapacity" Then _
                values.Add key, properties(row, 4)
        End If
    Next row
    If Not values.Exists(COUPLED_TRACE_DIRECT & "1.Lambda") And Not values.Exists(COUPLED_TRACE_CAPACITY & "1.Lambda") Then
        ClearCoupledLoadChart workbook
        Exit Function
    End If
    Dim byStrain As Boolean: byStrain = True
    If settings.HasKey("Coupled.LoadChartAxis") Then _
        byStrain = (settings.GetRequiredChoice("Coupled.LoadChartAxis", Array("Strain", "Point")) = "Strain")
    If byStrain Then byStrain = HasPathCoordinates(values, COUPLED_TRACE_DIRECT) And HasPathCoordinates(values, COUPLED_TRACE_CAPACITY)
    Dim chart As Object: Set chart = PrepareCoupledLoadChart(workbook, combination)
    Dim directCount As Long, capacityCount As Long, maxPoints As Long
    maxPoints = DrawDesignPath(chart, values, byStrain)
    Dim commonHistory As Boolean: commonHistory = (maxPoints > 0)
    If Not commonHistory Then
        directCount = DrawLoadBranch(chart, values, COUPLED_TRACE_DIRECT, "Заданные усилия", RGB(56, 96, 135), byStrain)
        capacityCount = DrawLoadBranch(chart, values, COUPLED_TRACE_CAPACITY, "Поиск предела", RGB(152, 85, 44), byStrain)
        maxPoints = directCount
        If capacityCount > maxPoints Then maxPoints = capacityCount
    End If
    chart.HasLegend = True: chart.Legend.Position = -4107 ' xlLegendPositionBottom.
    With chart.Axes(1)
        .HasTitle = True: .MaximumScaleIsAuto = True
        If byStrain Then
            .AxisTitle.Text = "Накопленное изменение поля деформаций, " & ChrW$(&H2030)
            .MinimumScale = 0#: .MajorUnitIsAuto = True
            .TickLabels.NumberFormat = "0.00"
            If .MaximumScale < 0.1 Then .TickLabels.NumberFormat = "0.00E+00"
        Else
            .AxisTitle.Text = "Номер принятой точки ветви"
            .MinimumScale = 1#: .MajorUnit = (maxPoints + 7) \ 8
            .TickLabels.NumberFormat = "0"
        End If
    End With
    chart.Axes(2).HasTitle = True: chart.Axes(2).AxisTitle.Text = ChrW$(&H3BB) & " или доля постоянной части"
    If commonHistory Then chart.Axes(2).AxisTitle.Text = "Множитель нагрузки " & ChrW$(&H3BB)
    chart.Axes(2).TickLabels.NumberFormat = "0.00"
    Exit Function
Failed:
    Dim message As String: message = Err.Description
    ClearCoupledLoadChart workbook
    TryUpdateCoupledLoadChart = "График нагружения на Results не обновлён. " & message
End Function

' Создаёт одно окно справа от подробной таблицы прочности. Положение
' следует её именованному якорю и действующим размерам таблицы.
Private Function PrepareCoupledLoadChart(ByVal workbook As Object, ByVal combination As String) As Object
    Dim writer As New CStrengthSummaryWriter, anchor As Object, container As Object, chart As Object
    Set anchor = workbook.Names.Item("rngStrengthSummaryAnchor").RefersToRange
    Set anchor = anchor.Offset(-writer.HeaderRowsAboveAnchor, writer.RequiredColumns + 1)
    Set container = CoupledChartObject(workbook)
    If container Is Nothing Then
        Set container = anchor.Worksheet.ChartObjects.Add(anchor.Left, anchor.Top, 470#, 240#)
        container.Name = TRACE_CHART
        container.Placement = 3 ' xlFreeFloating.
    ElseIf container.Left < anchor.Left Then
        container.Left = anchor.Left ' После расширения таблицы сохранённый график может перекрывать новые столбцы.
    End If
    Set chart = container.Chart
    Do While chart.SeriesCollection.Count > 0: chart.SeriesCollection(1).Delete: Loop
    chart.ChartType = 72 ' xlXYScatterSmooth сохраняет маркеры принятых состояний.
    chart.HasTitle = True: chart.ChartTitle.Text = "График нагружения — " & combination
    chart.ChartTitle.Font.Size = 12
    Set PrepareCoupledLoadChart = chart
End Function

' Старые снимки не содержат длины пути. Смешивать номера шагов и деформации на одной оси нельзя.
Private Function HasPathCoordinates(ByVal values As Object, ByVal prefix As String) As Boolean
    Dim i As Long, key As String, last As Double, current As Double
    i = 1
    Do While values.Exists(prefix & CStr(i) & ".Lambda")
        key = prefix & CStr(i) & ".StrainPath"
        If Not values.Exists(key) Then Exit Function
        If Not IsNumeric(values(key)) Then Exit Function
        current = CDbl(values(key))
        If current < last Then Exit Function
        last = current: i = i + 1
    Loop
    HasPathCoordinates = True
End Function

' Преобразует безразмерную длину пути в промилле только при выводе.
Private Function ChartCoordinate(ByVal values As Object, ByVal key As String, ByVal index As Long, ByVal byStrain As Boolean) As Double
    If byStrain Then ChartCoordinate = 1000# * CDbl(values(key & ".StrainPath")) Else ChartCoordinate = CDbl(index)
End Function

' Старая история с предварительной постоянной нагрузкой сохраняет прежний вид.
' Здесь перед первой единицей обе доли растут совместно, после неё неизбранная доля фиксирована.
Private Function DrawDesignPath(ByVal chart As Object, ByVal values As Object, ByVal byStrain As Boolean) As Long
    Dim prefix As String: prefix = COUPLED_TRACE_CAPACITY
    Dim n As Long, i As Long, key As String, fraction As Double, designIndex As Long, peakIndex As Long
    Do While values.Exists(prefix & CStr(n + 1) & ".Lambda"): n = n + 1: Loop
    If n < 2 Then Exit Function
    Dim x() As Double, y() As Double, peak As Double
    ReDim x(1 To n): ReDim y(1 To n)
    peak = ConfirmedChartFactor(values)
    For i = 1 To n
        key = prefix & CStr(i)
        x(i) = ChartCoordinate(values, key, i, byStrain): y(i) = CDbl(values(key & ".Lambda")): fraction = CDbl(values(key & ".Offset"))
        If designIndex = 0 Then
            If fraction <> y(i) Or fraction <= 0# Or fraction > 1# Then Exit Function
            If y(i) = 1# Then designIndex = i
        ElseIf fraction <> 1# Then
            Exit Function
        End If
        If peakIndex = 0 And peak > 0# And y(i) = peak Then peakIndex = i
    Next i
    If designIndex <= 1 Then Exit Function
    AddLoadSeries chart, "Нагружение", x, y, RGB(41, 103, 134)
    AddLoadSeries chart, "Заданное НДС", Array(x(designIndex)), Array(1#), RGB(12, 144, 106), False, True
    If peakIndex > 0 Then AddLoadSeries chart, "Максимум", Array(x(peakIndex)), Array(peak), RGB(185, 73, 33), False, True
    DrawDesignPath = n
End Function

' Показывает постоянную часть и изменяемый множитель раздельно.
' Маркеры ставятся в подтверждённых точках соответствующей ветви.
Private Function DrawLoadBranch(ByVal chart As Object, ByVal values As Object, ByVal prefix As String, _
        ByVal name As String, ByVal color As Long, ByVal byStrain As Boolean) As Long
    Dim stepIndex As Long, beforeCount As Long, afterCount As Long, count As Long
    stepIndex = 1
    Do While values.Exists(prefix & CStr(stepIndex) & ".Lambda"): stepIndex = stepIndex + 1: Loop
    count = stepIndex - 1
    If count = 0 Then Exit Function
    DrawLoadBranch = count
    Dim xOffset() As Double, yOffset() As Double, xVariable() As Double, yVariable() As Double
    ReDim xOffset(1 To count): ReDim yOffset(1 To count): ReDim xVariable(1 To count): ReDim yVariable(1 To count)
    Dim offset As Double, lambda As Double, key As String
    For stepIndex = 1 To count
        key = prefix & CStr(stepIndex)
        offset = CDbl(values(key & ".Offset")): lambda = CDbl(values(key & ".Lambda"))
        If lambda = 0# Then
            beforeCount = beforeCount + 1
            xOffset(beforeCount) = ChartCoordinate(values, key, stepIndex, byStrain): yOffset(beforeCount) = offset
        End If
        If offset = 1# Then
            afterCount = afterCount + 1
            xVariable(afterCount) = ChartCoordinate(values, key, stepIndex, byStrain): yVariable(afterCount) = lambda
        End If
    Next stepIndex
    If beforeCount > 0 Then
        ReDim Preserve xOffset(1 To beforeCount): ReDim Preserve yOffset(1 To beforeCount)
        AddLoadSeries chart, name & " · постоянная часть", xOffset, yOffset, color, True
    End If
    If afterCount = 0 Then Exit Function
    ReDim Preserve xVariable(1 To afterCount): ReDim Preserve yVariable(1 To afterCount)
    AddLoadSeries chart, name, xVariable, yVariable, color
    Dim label As String, mark As Long: mark = afterCount
    If prefix = COUPLED_TRACE_DIRECT Then
        If lambda = 1# Then label = "Заданное НДС"
    Else
        label = "Последняя точка поиска"
        Dim peak As Double: peak = ConfirmedChartFactor(values)
        If peak > 0# Then
            For stepIndex = 1 To afterCount
                If yVariable(stepIndex) = peak Then
                    label = "Максимум": mark = stepIndex
                    Exit For
                End If
            Next stepIndex
        ElseIf values.Exists("Coupled.Capacity.SteelLambda") Then
            If CDbl(values("Coupled.Capacity.SteelLambda")) = lambda Then label = "Предельная деформация арматуры"
        End If
    End If
    If Len(label) = 0 Then Exit Function
    If prefix = COUPLED_TRACE_DIRECT Then color = RGB(12, 144, 106) Else color = RGB(185, 73, 33)
    AddLoadSeries chart, label, Array(xVariable(mark)), Array(yVariable(mark)), color, False, True
End Function

' Общий множитель учитывает и предел сжатия бетона на силовой ветви.
' В старом снимке без этого свойства доступен только отдельно сохранённый максимум.
Private Function ConfirmedChartFactor(ByVal values As Object) As Double
    If values.Exists("LambdaCapacity") Then
        If IsNumeric(values("LambdaCapacity")) Then ConfirmedChartFactor = CDbl(values("LambdaCapacity"))
    ElseIf values.Exists("Coupled.Capacity.PeakLambda") Then
        ConfirmedChartFactor = CDbl(values("Coupled.Capacity.PeakLambda"))
    End If
End Function

' Подписывает ромб по его координате Y. При близости к единице сохраняет различимый знак отклонения.
Private Function LoadMarkerCaption(ByVal caption As String, ByVal factor As Double) As String
    Dim number As String
    If factor = 1# Or factor = 0# Then
        number = CStr(factor)
    ElseIf Abs(factor - 1#) < 0.0005 Or Abs(factor) < 0.0005 Then
        number = CStr(factor)
    Else
        number = Format$(factor, "0.000")
    End If
    LoadMarkerCaption = caption & " (" & ChrW$(&H3BB) & " = " & Replace$(number, ".", ",") & ")"
End Function

' Передаёт рассчитанные координаты в нативный ряд без дополнительных
' ячеек и скрытых формул. Excel сглаживает только линию между исходными маркерами.
Private Sub AddLoadSeries(ByVal chart As Object, ByVal name As String, ByVal x As Variant, ByVal y As Variant, _
        ByVal color As Long, Optional ByVal dashed As Boolean = False, Optional ByVal markerOnly As Boolean = False)
    Dim series As Object: Set series = chart.SeriesCollection.NewSeries
    series.Name = name: series.XValues = x: series.Values = y
    series.MarkerStyle = 8: series.MarkerSize = 4
    series.MarkerForegroundColor = color: series.MarkerBackgroundColor = color
    series.Format.Line.ForeColor.RGB = color
    If dashed Then series.Format.Line.DashStyle = 4 ' msoLineDash.
    If markerOnly Then
        series.Name = LoadMarkerCaption(name, CDbl(y(LBound(y))))
        series.MarkerStyle = 2: series.MarkerSize = 11
        series.Format.Line.Visible = 0
    End If
    series.Smooth = Not markerOnly
End Sub

' Удаляет только собственную диаграмму подробных результатов.
Public Sub ClearCoupledLoadChart(ByVal workbook As Object)
    Dim chart As Object: Set chart = CoupledChartObject(workbook)
    If Not chart Is Nothing Then chart.Delete
End Sub

' Пустая книга и пользовательские диаграммы не требуют изменений.
Private Function CoupledChartObject(ByVal workbook As Object) As Object
    On Error Resume Next
    Set CoupledChartObject = workbook.Worksheets("Results").ChartObjects(TRACE_CHART)
End Function
