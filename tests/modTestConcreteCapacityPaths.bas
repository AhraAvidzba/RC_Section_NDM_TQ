Attribute VB_Name = "modTestConcreteCapacityPaths"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ. Полный поиск предела при разных направлениях шести усилий
' ==========================================================================

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Создаёт одно сечение с неизменными материалами. Нагрузка, хомут и квадратура заданы записью случая.
Public Function TestRunConcreteCapacityPath(ByVal folder As String, Optional ByVal componentPath As String = vbNullString) As String
    On Error GoTo Failed
    Dim channel As Integer, i As Long, components(1 To 6) As Double
    Dim order As Long, pathCode As Long, diameter As Double, spacing As Double
    channel = FreeFile
    Open folder & "\Input.bin" For Binary Access Read As #channel
    Dim configuredDrop As Double, refX As Double, refY As Double, fullSeconds As Double
    If LOF(channel) <> 96 And LOF(channel) <> 104 Then Err.Raise 5, , "Неверная запись контрольного сочетания."
    For i = 1 To 6: Get #channel, , components(i): Next i
    Get #channel, , pathCode: Get #channel, , order: Get #channel, , diameter: Get #channel, , spacing
    Get #channel, , configuredDrop: Get #channel, , refX: Get #channel, , refY
    fullSeconds = 240#
    If LOF(channel) = 104 Then Get #channel, , fullSeconds ' Расширенная тестовая запись задаёт срок до начала поиска.
    Close #channel: channel = 0

    Dim geometry As CGeometryRegion, mesh As New CFiberMeshBuilder, builder As New CSectionModelBuilder, section As CSectionModel
    Set geometry = TestFixtureBox(300#, 500#): mesh.BuildMesh geometry, 30#, 50#, cellGeometry:="Contour"
    Set section = builder.BuildFromGenerated(mesh, Nothing): geometry.BuildContours section.contours
    section.AddRebarElement -102#, 202#, 20#, GEOM_PI * 100#, "A400"
    section.AddRebarElement 102#, 202#, 20#, GEOM_PI * 100#, "A400"
    section.AddRebarElement 102#, -202#, 20#, GEOM_PI * 100#, "A400"
    section.AddRebarElement -102#, -202#, 20#, GEOM_PI * 100#, "A400"
    Dim layout As New CTransverseRebarLayout
    layout.AddContourGroup section, "TestASDCapacityHoop", "", diameter, spacing, 30#, "A240"

    Dim c As New CConcreteMaterialParameters, s As New CSteelMaterialParameters, provider As New CMaterialModelProvider
    c.Initialize 30#, 3#, 30#, 3#, 30000#, 30000#, RbMc2:=15#
    Dim limits As New CCoupledASDStrainLimits, supplied As Boolean, dropPercent As Double
    supplied = Len(Dir$(folder & "\Limits.bin")) > 0
    If supplied Then
        TestReadCapacityLimits folder, s, limits, configuredDrop, dropPercent
    Else
        dropPercent = configuredDrop
        s.Initialize 350#, 400#, 350#, 400#, 200000#, 200000#, 0.018, 0.025
        limits.Initialize 0.0035, 0#, False
    End If
    provider.TestInitializeFromParameters c, s, "ThreeLine", "UseDiagram", "TwoLine", DiagramExtensionEnabled:=False, plateauSlopeFactor:=0.0005
    Dim hoop As New CCoupledSteelModel, grades As Object, supplementary As Object
    hoop.Initialize 200000#, 240#, 240#, 100#, 100#, 0.02, 0.02
    Set grades = CreateObject("Scripting.Dictionary"): grades.Add "A240", hoop
    Set supplementary = CreateObject("Scripting.Dictionary"): supplementary.Add "ULS(I)", grades
    Dim quadrature As New CCoupledDiscretization
    quadrature.Initialize 1, 1, order, True, True, boundaryPointTarget:=64
    Dim analysis As New CCoupledSectionAnalysis, spec As New CMaterialModelSpec
    analysis.Initialize section, layout, provider, 0.2, 0.12, 80#, 125#, 16# / 30#, 0.002, "A400", 30, supplementary, discretization:=quadrature, concreteLaw:="ASD", concreteLimits:=limits
    Dim userForcePointTarget As Long
    If Len(Dir$(folder & "\UserForcePoints.flag")) > 0 Then userForcePointTarget = order * order
    analysis.ConfigureNumericalControl 64, False, userForcePointTarget
    analysis.ConfigureCapacityTermination dropPercent > 0#, dropPercent, fullSeconds
    spec.Initialize "ULS(I)", "ThreeLine", "UseDiagram", "TwoLine"

    Dim loads As New CSectionLoadState, paths As Variant, capacity As CCapacityResult
    loads.Initialize components(1), components(2), components(3), refX, refY
    loads.SetSpatialComponents components(4), components(5), components(6)
    Dim path As String
    If Len(componentPath) > 0 Then
        path = componentPath
    Else
        paths = Array("", "N", "Mx", "My", "T", "Qx", "Qy", "All6", "Mxy", "NMxy")
        If pathCode < 1 Or pathCode > UBound(paths) Then Err.Raise 5, , "Неизвестный код тестовой траектории."
        path = ChrW$(&H3BB) & "*" & paths(pathCode)
    End If
    If Len(Dir$(folder & "\OrdinaryPath.bin")) > 0 Then
        TestRunConcreteCapacityPath = TestRunOrdinaryPath(folder, analysis, spec, analysis.TestCenteredLoadPath(loads, path))
        Exit Function
    End If
    If Len(Dir$(folder & "\SpatialArc.bin")) > 0 Then
        Dim trajectory As CLoadPathVector
        Set trajectory = analysis.TestCenteredLoadPath(loads, path)
        TestRunConcreteCapacityPath = TestRunSpatialArc(folder, analysis, spec, trajectory)
        Exit Function
    End If
    Dim started As Double, seconds As Double: started = Timer
    Dim observer As New CConcreteCapacityHistoryTest
    Dim captureArc As Boolean: captureArc = Len(Dir$(folder & "\CaptureArc.flag")) > 0
    If captureArc Then analysis.TestBeginArcProbeCapture
    Dim lambdaAccuracy As Double: lambdaAccuracy = 0.02
    If Len(Dir$(folder & "\LambdaAccuracy.bin")) > 0 Then
        channel = FreeFile: Open folder & "\LambdaAccuracy.bin" For Binary Access Read As #channel
        If LOF(channel) <> 8 Then Err.Raise 5, , "Для допуска нагрузки требуется одно значение Double."
        Get #channel, , lambdaAccuracy: Close #channel: channel = 0
    End If
    Dim returnedTrace As CCoupledLoadTrace
    Set capacity = analysis.SolveCapacity(loads, path, spec, 1#, 100#, 0.1, 30, returnedTrace, observer, lambdaAccuracy)
    seconds = Timer - started: If seconds < 0# Then seconds = seconds + 86400#
    If capacity.ResultMeta.InternalStatus = rsTimeOut Then
        TestWriteCapacityLoadTrace folder, returnedTrace, "ConfirmedLoadTrace.bin"
        Dim confirmed As Double: confirmed = capacity.ConfirmedLowerLambda
        channel = FreeFile: Open folder & "\ConfirmedLower.bin" For Binary Access Write As #channel
        Put #channel, , confirmed: Close #channel: channel = 0
    End If
    If captureArc Then TestWriteArcProbes folder, analysis.TestCopyArcProbeRecords()
    observer.TestWriteProgress folder
    Dim state As CSectionStateResult, target() As Double, actual() As Double, area As Double, length As Double
    ReDim target(1 To 6): ReDim actual(1 To 6)
    Set state = capacity.StateResult
    If Not state Is Nothing Then state.CopyCoupledEquilibrium target, actual, area, length
    Dim values As Variant, number As Double
    channel = FreeFile: Open folder & "\Result.bin" For Binary Access Write As #channel
    values = Array(Abs(CLng(capacity.HasUltimatePoint)), capacity.LambdaCapacity, capacity.PeakLambda, _
                   CLng(capacity.CoupledLimitKind), Abs(CLng(capacity.HasMaterialLimitPoint)), seconds, area, length)
    For i = LBound(values) To UBound(values): number = CDbl(values(i)): Put #channel, , number: Next i
    For i = 1 To 6: Put #channel, , target(i): Next i
    For i = 1 To 6: Put #channel, , actual(i): Next i
    Dim fields As Collection, material As Double, longitudinal As Double, transverse As Double, kind As Long, previousMaximum As Double
    Dim terminalLambda As Double
    ' На материальной границе максимум может совпасть с последним полем ветви.
    Dim returnedPeak As Boolean, terminalPeak As Boolean, endFraction As Double, endFactor As Double
    returnedPeak = (capacity.PeakLambda > 0#)
    If returnedPeak And capacity.HasUltimatePoint And dropPercent = 0# And Not returnedTrace Is Nothing Then
        If returnedTrace.Count > 0 Then
            returnedTrace.ReadPoint returnedTrace.Count, endFraction, endFactor
            terminalPeak = (endFraction = 1# And endFactor = capacity.PeakLambda)
        End If
    End If
    Set fields = observer.TestMaterialPath(returnedPeak, terminalLambda, terminalPeak)
    Dim signedBarStrain As Double
    If Not fields Is Nothing Then TestReplayMaterialPath analysis, spec, fields, material, longitudinal, transverse, kind, previousMaximum, signedBarStrain
    values = Array(material, longitudinal, transverse, kind, previousMaximum, terminalLambda, _
                   capacity.NUltimate, capacity.MxUltimate, capacity.MyUltimate, capacity.TUltimate, capacity.QxUltimate, capacity.QyUltimate, dropPercent)
    For i = LBound(values) To UBound(values): number = CDbl(values(i)): Put #channel, , number: Next i
    Close #channel: channel = 0
    If Not fields Is Nothing Then
        TestWriteCapacityFields folder, fields
        TestWriteCapacityLoadTrace folder, observer.TestMaterialLoadTrace(returnedPeak, terminalPeak)
    End If
    If supplied Then
        channel = FreeFile: Open folder & "\ReadBack.bin" For Binary Access Write As #channel
        values = Array(s.TwoLineEsc2, s.TwoLineEs2, limits.LimitStrain(True), signedBarStrain, s.RscULS, s.RsULS, s.Es)
        For i = LBound(values) To UBound(values): number = CDbl(values(i)): Put #channel, , number: Next i
        Close #channel: channel = 0
    End If
    Dim output As Object: Set output = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\Status.txt", True, True)
    output.WriteLine capacity.Status: output.WriteLine capacity.ResultMeta.resultComment: output.WriteLine capacity.DiagnosticLog
    output.Close
    Set output = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\ResultCode.txt", True, True)
    output.WriteLine ResultCodeToText(capacity.ResultMeta.ResultCode): output.Close
    TestRunConcreteCapacityPath = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    Dim reason As String: reason = Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
    TestRunConcreteCapacityPath = "RUNTIME ERROR: " & reason
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Пишет фактические пробы контроллера после завершения поиска. Массивы содержат значения Double.
Private Sub TestWriteArcProbes(ByVal folder As String, ByVal probes As Collection)
    On Error GoTo Failed
    Dim channel As Integer, item As Variant, column As Long, i As Long, width As Long, count As Long
    Dim vector As Variant, value As Double, version As Long: version = 1
    channel = FreeFile: Open folder & "\ArcProbes.bin" For Binary Access Write As #channel
    count = probes.Count: Put #channel, , version: Put #channel, , count
    For Each item In probes
        For column = 0 To 6
            vector = item(column): width = UBound(vector) - LBound(vector) + 1
            Put #channel, , width
            For i = LBound(vector) To UBound(vector)
                value = CDbl(vector(i)): Put #channel, , value
            Next i
        Next column
    Next item
    Close #channel
    Exit Sub
Failed:
    Dim detail As String: detail = Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
    On Error GoTo 0
    Err.Raise 5, "TestWriteArcProbes", detail
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет каждое заданное равновесие штатным решателем. Направляющая содержит только приращения прогноза.
Private Function TestRunOrdinaryPath(ByVal folder As String, ByVal analysis As CCoupledSectionAnalysis, _
        ByVal spec As CMaterialModelSpec, ByVal trajectory As CLoadPathVector) As String
    On Error GoTo Failed
    Dim solver As CCoupledNewtonSolver, response As CCoupledReinforcedResponse, operators As CCoupledElasticState
    analysis.TestPreparedFrozenSolver spec, solver, response, operators
    Dim budget As New CCoupledWallBudget: budget.Initialize 240#: solver.SetWallBudget budget
    Dim incoming As Integer, outgoing As Integer, width As Long, records As Long, guides As Long, parts As Long
    incoming = FreeFile: Open folder & "\OrdinaryPath.bin" For Binary Access Read As #incoming
    Get #incoming, , width: Get #incoming, , records: Get #incoming, , guides: Get #incoming, , parts
    If width <> operators.DegreeCount Or records < 1 Or guides < 0 Or parts < 1 Then Err.Raise 5, , "Неверные размеры пути."
    If LOF(incoming) <> 16# + 8# * ((width + 2#) * records + (width + 1#) * guides) Then Err.Raise 5, , "Неполная запись истории или направляющей."
    outgoing = FreeFile: Open folder & "\OrdinaryStates.bin" For Binary Access Write As #outgoing
    Dim i As Long, j As Long, k As Long, part As Long, subdivisions As Long, accepted As Long, iterations As Long, solved As Boolean
    Dim fraction As Double, factor As Double, currentFactor As Double, guess As Double, increment As Double
    Dim field() As Double, current() As Double, prediction() As Double, movement() As Double, seed As Variant
    Dim offset() As Double, direction() As Double, load(1 To 6) As Double, forces() As Double, projection() As Double
    Dim coordinate As Double, spacing As Double, concrete As Double, steel As Double, point As Long, kind As Long
    trajectory.Components offset, direction
    ReDim field(1 To width): ReDim movement(1 To width)
    For i = 1 To records + guides
        If i <= records Then
            subdivisions = 1: Get #incoming, , fraction: Get #incoming, , factor
            For j = 1 To width: Get #incoming, , field(j): Next j
            For j = 1 To 6: load(j) = fraction * offset(j) + factor * direction(j): Next j
        Else
            subdivisions = parts: fraction = 1#: Get #incoming, , increment
            For j = 1 To width: Get #incoming, , movement(j): Next j
        End If
        For part = 1 To subdivisions
            If i <= records Then
                seed = field
                solved = solver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), 0.0001, 0.001, 30, initialField:=seed)
            Else
                prediction = current
                For j = 1 To width: prediction(j) = current(j) + movement(j) / parts: Next j
                If Not solver.SelectSpatialDirectionControl(current, prediction, movement, projection, coordinate, spacing) Then _
                    Err.Raise 5, , "Нулевое направление приращения."
                seed = prediction: guess = currentFactor + increment / parts
                solved = solver.TryDeformationStep(offset, direction, projection, coordinate, guess, factor, _
                    0.0001, 0.001, 30, initialField:=seed, allowHybridRecovery:=True)
            End If
            If Not solved Then Exit For
            solver.copyTrial current, forces: solver.ReadSpatialMaterialUtilization concrete, steel, point, kind
            If GeomMax(concrete, steel) > 1# Then Exit For
            iterations = solver.IterationCount
            Put #outgoing, , fraction: Put #outgoing, , factor: Put #outgoing, , concrete: Put #outgoing, , steel
            Put #outgoing, , iterations
            For k = 1 To 6: Put #outgoing, , forces(k): Next k
            For k = 1 To width: Put #outgoing, , current(k): Next k
            accepted = accepted + 1: currentFactor = factor: solver.AcceptStep
        Next part
        If Not solved Or GeomMax(concrete, steel) > 1# Then Exit For
    Next i
    Close #incoming: incoming = 0: Close #outgoing: outgoing = 0
    Dim report As Object
    Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\OrdinaryStatus.txt", True, True)
    report.WriteLine CStr(accepted): report.WriteLine CStr(budget.ElapsedSeconds)
    report.WriteLine solver.ResultMeta.resultComment: report.WriteLine solver.ResultMeta.diagnosticDetails: report.Close
    TestRunOrdinaryPath = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    TestRunOrdinaryPath = "RUNTIME ERROR: " & Err.Description
    On Error Resume Next
    If incoming <> 0 Then Close #incoming
    If outgoing <> 0 Then Close #outgoing
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет один дуговой шаг на точно воспроизведённой материальной истории.
Private Function TestRunSpatialArc(ByVal folder As String, ByVal analysis As CCoupledSectionAnalysis, _
        ByVal spec As CMaterialModelSpec, ByVal trajectory As CLoadPathVector) As String
    On Error GoTo Failed
    Dim solver As CCoupledNewtonSolver, response As CCoupledReinforcedResponse, operators As CCoupledElasticState
    analysis.TestPreparedFrozenSolver spec, solver, response, operators
    Dim channel As Integer, width As Long, count As Long, i As Long, j As Long, hasSeed As Long
    Dim radius As Double, previousLambda As Double, currentLambda As Double, expectedLambda As Double
    Dim history As New Collection, field() As Double, anchor() As Double, previous() As Double, seed As Variant
    channel = FreeFile
    Open folder & "\SpatialArc.bin" For Binary Access Read As #channel
    Get #channel, , width: Get #channel, , count: Get #channel, , hasSeed
    Get #channel, , radius: Get #channel, , previousLambda: Get #channel, , currentLambda: Get #channel, , expectedLambda
    If width <> operators.DegreeCount Or count < 2 Or (hasSeed <> 0 And hasSeed <> 1) Or _
            LOF(channel) <> 44 + 8 * width * (count + hasSeed) Then Err.Raise 5, , "Неверная запись дуговой пробы."
    ReDim field(1 To width)
    For i = 1 To count
        For j = 1 To width: Get #channel, , field(j): Next j
        history.Add field
    Next i
    If hasSeed <> 0 Then
        For j = 1 To width: Get #channel, , field(j): Next j
        seed = field
    End If
    Close #channel: channel = 0
    If Not solver.ReplayAcceptedFields(history, history.Count) Then Err.Raise 5, , "Не восстановлена история дуговой пробы."
    If Len(Dir$(folder & "\SpatialOrientation.bin")) > 0 Then
        TestRunSpatialArc = TestCheckSpatialOrientation(folder, solver, history)
        Exit Function
    End If
    If Len(Dir$(folder & "\ShearLinearization.bin")) > 0 Then
        If hasSeed = 0 Then Err.Raise 5, , "Для независимой сверки касательной нужно контрольное поле."
        TestRunSpatialArc = TestCheckShearLinearization(folder, solver, operators, trajectory, history, previousLambda, currentLambda, seed, expectedLambda)
        Exit Function
    End If
    If Len(Dir$(folder & "\MeanShearTargets.bin")) > 0 Then
        If hasSeed <> 0 Then Err.Raise 5, , "Для проверки среднего сдвига начальное поле строит решатель."
        TestRunSpatialArc = TestRunMeanShearTargets(folder, solver, trajectory, history, previousLambda, currentLambda)
        Exit Function
    End If
    If Len(Dir$(folder & "\ASDStrainControl.bin")) > 0 Then
        If hasSeed <> 0 Then
            TestRunSpatialArc = TestRunASDCompressionDrive(folder, solver, operators, trajectory, currentLambda, initialField:=seed, seedLambda:=expectedLambda)
        Else
            TestRunSpatialArc = TestRunASDCompressionDrive(folder, solver, operators, trajectory, currentLambda)
        End If
        Exit Function
    End If
    If Len(Dir$(folder & "\FrozenLoad.bin")) > 0 Then
        TestRunSpatialArc = TestRunFrozenLoad(folder, solver, trajectory, history, previousLambda, currentLambda)
        Exit Function
    End If
    Dim offset() As Double, direction() As Double, projection() As Double, movement() As Double
    Dim coordinate As Double, spacing As Double, initialLambda As Double, factor As Double, started As Double, seconds As Double
    anchor = history(count): previous = history(count - 1): movement = anchor
    For i = 1 To width: movement(i) = anchor(i) - previous(i): Next i
    If Not solver.SelectSpatialDirectionControl(previous, anchor, movement, projection, coordinate, spacing) Then _
        Err.Raise 5, , "Не определено исходное направление дуговой пробы."
    If hasSeed <> 0 Then
        initialLambda = expectedLambda
    Else
        For i = 1 To width: field(i) = anchor(i) + radius / spacing * movement(i): Next i
        seed = field
        initialLambda = currentLambda + radius / spacing * (currentLambda - previousLambda)
    End If
    trajectory.Components offset, direction
    Dim solved As Boolean
    started = Timer
    solved = solver.TryDeformationStep(offset, direction, projection, coordinate + radius, initialLambda, factor, _
        0.0000000001, 0.0000000001, 40, initialField:=seed, allowHybridRecovery:=True, spatialArcRadius:=radius)
    seconds = Timer - started: If seconds < 0# Then seconds = seconds + 86400#
    Dim details As Object
    Set details = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\ArcStatus.txt", True, True)
    details.WriteLine solver.ResultMeta.resultComment: details.WriteLine solver.ResultMeta.diagnosticDetails: details.Close
    If Not solved And Len(Dir$(folder & "\ProbeTransition.flag")) > 0 Then _
        TestArcPrincipalEvent folder, solver, offset, direction, previous, currentLambda
    Dim advance As Double, actualRadius As Double, material As Double, steel As Double, uncertainty As Double
    Dim criticalPoint As Long, criticalKind As Long, forces() As Double, jacobian() As Double, residual() As Double, prefix() As Double
    Dim info As Variant, controlResidual As Double, maximumResidual As Double, certified As Boolean
    If solved Then
        solver.copyTrial field, forces
        actualRadius = solver.SpatialFieldDistance(anchor, field)
        Call solver.SpatialIncrementAdvances(previous, anchor, field, advance, spacing)
        solver.ReadSpatialMaterialUtilization material, steel, criticalPoint, criticalKind
        certified = solver.TrialLambdaUncertainty(0.000001, 0#, uncertainty)
        solver.TestCopyControlledLinearization 0.000001, 0#, info, projection, field, jacobian, residual, prefix
        controlResidual = residual(width + 1)
        For i = 1 To width
            Dim equation As Double: equation = Abs(residual(i))
            If i > solver.PhysicalDegreeCount Then equation = equation * CDbl(info(2))
            maximumResidual = GeomMax(equation, maximumResidual)
        Next i
    End If
    Dim values As Variant, item As Variant, value As Double
    values = Array(Abs(CLng(solved)), factor, actualRadius, advance, material, steel, controlResidual, _
                   maximumResidual, seconds, Abs(CLng(certified)), uncertainty, initialLambda)
    channel = FreeFile: Open folder & "\ArcResult.bin" For Binary Access Write As #channel
    For Each item In values: value = CDbl(item): Put #channel, , value: Next item
    If solved Then
        For i = 1 To UBound(forces): Put #channel, , forces(i): Next i
        For i = 1 To width: Put #channel, , field(i): Next i
        For i = 1 To width: Put #channel, , projection(i): Next i
    End If
    Close #channel: channel = 0
    TestRunSpatialArc = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    Dim reason As String: reason = Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
    TestRunSpatialArc = "RUNTIME ERROR: " & reason
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сверяет длину шага и знак проекции с независимым интегрированием тензоров трёх станций.
Private Function TestCheckSpatialOrientation(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, ByVal history As Collection) As String
    On Error GoTo Failed
    Dim channel As Integer, results As Integer, count As Long, item As Long, degree As Long, revision As Long
    Dim previous() As Double, anchor() As Double, field() As Double
    previous = history(history.Count - 1): anchor = history(history.Count)
    ReDim field(1 To UBound(anchor)): revision = solver.AcceptedRevision
    channel = FreeFile: Open folder & "\SpatialOrientation.bin" For Binary Access Read As #channel
    Get #channel, , count
    If count <= 0 Or LOF(channel) <> 4 + 8# * count * (UBound(field) + 2) Then Err.Raise 5, , "Неверная запись проверки направления."
    results = FreeFile: Open folder & "\SpatialOrientationResult.bin" For Binary Access Write As #results
    Dim expected As Double, distance As Double, advance As Double, spacing As Double, length As Double, forward As Boolean
    For item = 1 To count
        Get #channel, , expected: Get #channel, , distance
        For degree = 1 To UBound(field): Get #channel, , field(degree): Next degree
        forward = solver.SpatialIncrementAdvances(previous, anchor, field, advance, spacing)
        length = solver.SpatialFieldDistance(anchor, field)
        If Abs(advance - expected) > 0.000000000001 Or Abs(length - distance) > 0.000000000001 Or forward <> (expected > 0#) Then _
            Err.Raise 5, , "Не совпала тензорная проекция или длина шага в поле " & CStr(item) & "."
        Put #results, , advance: Put #results, , length
    Next item
    Close #results: results = 0: Close #channel: channel = 0
    If solver.AcceptedRevision <> revision Then Err.Raise 5, , "Проверка направления изменила историю материалов."
    TestCheckSpatialOrientation = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    Dim reason As String: reason = Err.Description
    On Error Resume Next
    If results <> 0 Then Close #results
    If channel <> 0 Then Close #channel
    TestCheckSpatialOrientation = "RUNTIME ERROR: " & reason
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет силовое равновесие от восстановленной истории с собственным секущим прогнозом и резервным принятым полем.
' Проба не принимает историю и не объявляет найденную нагрузку предельной.
Private Function TestRunFrozenLoad(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, _
        ByVal trajectory As CLoadPathVector, ByVal history As Collection, _
        ByVal previousLambda As Double, ByVal currentLambda As Double) As String
    On Error GoTo Failed
    If Len(Dir$(folder & "\ForceControlGuide.flag")) > 0 Then
        TestRunFrozenLoad = TestRunForceGuidedControl(folder, solver, trajectory, history, previousLambda, currentLambda)
        Exit Function
    End If
    If Len(Dir$(folder & "\FrozenSeries.flag")) > 0 Then
        TestRunFrozenLoad = TestRunFrozenLoadSeries(folder, solver, trajectory, history, previousLambda, currentLambda)
        Exit Function
    End If
    Dim channel As Integer, factor As Double, i As Long, width As Long
    channel = FreeFile: Open folder & "\FrozenLoad.bin" For Binary Access Read As #channel
    If LOF(channel) <> 8 Then Err.Raise 5, , "Неверная запись множителя силовой пробы."
    Get #channel, , factor: Close #channel: channel = 0
    Dim previous() As Double, anchor() As Double, prediction() As Double, seed As Variant, fallback As Variant
    Dim offset() As Double, direction() As Double, load(1 To 6) As Double, ratio As Double
    anchor = history(history.Count): previous = history(history.Count - 1): prediction = anchor
    width = UBound(anchor)
    If currentLambda <> previousLambda Then
        ratio = (factor - currentLambda) / (currentLambda - previousLambda)
        For i = 1 To width: prediction(i) = anchor(i) + ratio * (anchor(i) - previous(i)): Next i
    End If
    trajectory.Components offset, direction
    For i = 1 To 6: load(i) = offset(i) + factor * direction(i): Next i
    seed = prediction: fallback = anchor
    If Len(Dir$(folder & "\FrozenSeed.bin")) > 0 Then
        channel = FreeFile: Open folder & "\FrozenSeed.bin" For Binary Access Read As #channel
        If LOF(channel) <> 8 * width Then Err.Raise 5, , "Неверная размерность внешнего прогноза силовой пробы."
        For i = 1 To width: Get #channel, , prediction(i): Next i
        Close #channel: channel = 0
        seed = prediction ' Прогноз не меняет принятую историю и проходит обычное решение равновесия.
    End If
    Dim absoluteTolerance As Double, relativeTolerance As Double
    absoluteTolerance = 0.000001: relativeTolerance = 0.0000000001
    If Len(Dir$(folder & "\FrozenTolerance.bin")) > 0 Then
        channel = FreeFile: Open folder & "\FrozenTolerance.bin" For Binary Access Read As #channel
        If LOF(channel) <> 16 Then Err.Raise 5, , "Неверная запись допусков силовой пробы."
        Get #channel, , absoluteTolerance: Get #channel, , relativeTolerance: Close #channel: channel = 0
    End If
    Dim started As Double, seconds As Double, solved As Boolean
    started = Timer
    solved = solver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), _
        absoluteTolerance, relativeTolerance, 80, initialField:=seed, fallbackField:=fallback)
    Dim guideControl As Boolean: guideControl = Len(Dir$(folder & "\FrozenGuide.flag")) > 0
    If solved And (Len(Dir$(folder & "\FrozenPolish.flag")) > 0 Or guideControl) Then
        Dim coarse() As Double, coarseForces() As Double, coarseIterations As Long, coarseReport As Object
        solver.copyTrial coarse, coarseForces: coarseIterations = solver.IterationCount
        Set coarseReport = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\CoarseSeedOnly.txt", True, True)
        coarseReport.WriteLine "Промежуточный прогноз без принятия истории; итерации: " & CStr(coarseIterations)
        coarseReport.WriteLine solver.ResultMeta.diagnosticDetails: coarseReport.Close
        solver.DiscardStep: seed = coarse
        solved = False
        If coarseIterations < 80 Then
            If guideControl Then
                Dim movement() As Double, projection() As Double, coordinate As Double, spacing As Double, coarseFactor As Double
                movement = coarse
                For i = 1 To width: movement(i) = coarse(i) - anchor(i): Next i
                If Not solver.SelectSpatialDirectionControl(anchor, coarse, movement, projection, coordinate, spacing) Then _
                    Err.Raise 5, , "Не определено направление по собственному силовому прогнозу."
                coarseFactor = factor
                solved = solver.TryDeformationStep(offset, direction, projection, coordinate, coarseFactor, factor, _
                    0.000001, 0.0000000001, 80 - coarseIterations, initialField:=seed, allowHybridRecovery:=True)
            Else
                solved = solver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), _
                    0.000001, 0.0000000001, 80 - coarseIterations, initialField:=seed, fallbackField:=fallback)
            End If
        End If
    End If
    seconds = Timer - started: If seconds < 0# Then seconds = seconds + 86400#
    Dim field() As Double, actual() As Double, material As Double, steel As Double, point As Long, kind As Long
    If solved Then
        solver.copyTrial field, actual
        solver.ReadSpatialMaterialUtilization material, steel, point, kind
    End If
    Dim values As Variant, item As Variant, value As Double, report As Object
    values = Array(Abs(CLng(solved)), factor, seconds, material, steel, point, kind, solver.IterationCount)
    channel = FreeFile: Open folder & "\FrozenLoadResult.bin" For Binary Access Write As #channel
    For Each item In values: value = CDbl(item): Put #channel, , value: Next item
    If solved Then
        For i = 1 To 6: Put #channel, , actual(i): Next i
        For i = 1 To width: Put #channel, , field(i): Next i
    End If
    Close #channel: channel = 0
    Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\FrozenLoadStatus.txt", True, True)
    report.WriteLine solver.ResultMeta.resultComment: report.WriteLine solver.ResultMeta.diagnosticDetails: report.Close
    TestRunFrozenLoad = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    TestRunFrozenLoad = "RUNTIME ERROR: " & Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет новую материальную координату и собственный корректор от точно восстановленной истории без внешнего начального поля.
Private Function TestRunASDCompressionDrive(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, _
        ByVal operators As CCoupledElasticState, ByVal trajectory As CLoadPathVector, ByVal currentLambda As Double, _
        Optional ByRef initialField As Variant, Optional ByVal seedLambda As Double = 0#) As String
    On Error GoTo Failed
    Dim channel As Integer, point As Long, side As Long, target As Double, factor As Double, i As Long
    channel = FreeFile: Open folder & "\ASDStrainControl.bin" For Binary Access Read As #channel
    If LOF(channel) <> 16 Then Err.Raise 5, , "Неверная запись текущей меры сжатия ASD."
    Get #channel, , point: Get #channel, , side: Get #channel, , target: Close #channel: channel = 0
    If Len(Dir$(folder & "\ASDStrainAutomatic.flag")) > 0 Then
        Dim selectedValue As Double, selectedLimit As Double
        If Not solver.TrySelectASDCompressionControl(point, side, selectedValue, selectedLimit) Then Err.Raise 5, , "Не выбрана бетонная мера сжатия ASD."
        target = selectedValue + 0.01 * selectedLimit ' Материальный шаг соответствует проверяемой локализации 1 %, физический предел не меняется.
        channel = FreeFile: Open folder & "\ASDStrainSelectedControl.bin" For Binary Access Write As #channel
        Put #channel, , point: Put #channel, , side: Put #channel, , selectedValue: Put #channel, , selectedLimit: Put #channel, , target
        Close #channel: channel = 0
    End If
    If Len(Dir$(folder & "\ASDForceProjectionTest.flag")) > 0 Then TestForceEquationProjection folder, solver
    TestReadASDCompressionGradients folder, solver, operators, point
    If Len(Dir$(folder & "\ASDStrainSeries.flag")) > 0 Then
        TestRunASDCompressionDrive = TestRunASDCompressionSeries(folder, solver, trajectory, point, side, target, currentLambda)
        Exit Function
    End If
    Dim offset() As Double, direction() As Double, field() As Double, actual() As Double
    trajectory.Components offset, direction
    Dim budget As New CCoupledWallBudget: budget.Initialize 120#: solver.SetWallBudget budget
    Dim absoluteTolerance As Double, relativeTolerance As Double
    absoluteTolerance = 0.0001: relativeTolerance = 0.001
    If Len(Dir$(folder & "\ASDStrainTolerance.bin")) > 0 Then
        channel = FreeFile: Open folder & "\ASDStrainTolerance.bin" For Binary Access Read As #channel
        If LOF(channel) <> 16 Then Err.Raise 5, , "Неверная запись точности материального шага."
        Get #channel, , absoluteTolerance: Get #channel, , relativeTolerance: Close #channel: channel = 0
    End If
    If seedLambda <= 0# Then seedLambda = currentLambda
    Dim solved As Boolean, minimizeMaximum As Boolean
    minimizeMaximum = (Len(Dir$(folder & "\BoundedCompression.flag")) > 0)
    If IsMissing(initialField) Then
        solved = solver.TryASDCompressionDriveStep(offset, direction, point, side, target, seedLambda, factor, absoluteTolerance, relativeTolerance, 30, minimizeMaximum:=minimizeMaximum)
    Else
        solved = solver.TryASDCompressionDriveStep(offset, direction, point, side, target, seedLambda, factor, absoluteTolerance, relativeTolerance, 30, initialField:=initialField, minimizeMaximum:=minimizeMaximum)
    End If
    Dim material As Double, steel As Double, critical As Long, kind As Long
    If solved Then
        solver.copyTrial field, actual
        solver.ReadSpatialMaterialUtilization material, steel, critical, kind
    End If
    Dim values As Variant, item As Variant, value As Double, report As Object
    values = Array(Abs(CLng(solved)), factor, budget.ElapsedSeconds, material, steel, critical, kind, solver.IterationCount)
    channel = FreeFile: Open folder & "\ASDStrainResult.bin" For Binary Access Write As #channel
    For Each item In values: value = CDbl(item): Put #channel, , value: Next item
    If solved Then
        For i = 1 To 6: Put #channel, , actual(i): Next i
        For i = 1 To UBound(field): Put #channel, , field(i): Next i
    End If
    Close #channel: channel = 0
    If solved Then
        Dim uncertainty As Double, estimated As Boolean
        estimated = solver.TrialLambdaUncertainty(absoluteTolerance, relativeTolerance, uncertainty)
        channel = FreeFile: Open folder & "\ASDStrainUncertainty.bin" For Binary Access Write As #channel
        value = CDbl(Abs(CLng(estimated))): Put #channel, , value: Put #channel, , uncertainty
        Close #channel: channel = 0
        ' Штатное завершение по сжатию считает неопределённость от фактического остатка с абсолютным численным порогом.
        estimated = solver.TrialLambdaUncertainty(absoluteTolerance, 0#, uncertainty)
        channel = FreeFile: Open folder & "\ASDMaterialEndUncertainty.bin" For Binary Access Write As #channel
        value = CDbl(Abs(CLng(estimated))): Put #channel, , value: Put #channel, , uncertainty
        Close #channel: channel = 0
    End If
    Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\ASDStrainStatus.txt", True, True)
    report.WriteLine solver.ResultMeta.resultComment: report.WriteLine solver.ResultMeta.diagnosticDetails: report.Close
    TestRunASDCompressionDrive = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    TestRunASDCompressionDrive = "RUNTIME ERROR: " & Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет точное равенство силовых уравнений, интегралов и матриц в принятом поле и восьми независимых возмущениях.
Private Sub TestForceEquationProjection(ByVal folder As String, ByVal solver As CCoupledNewtonSolver)
    Dim anchor() As Double, field() As Double, maximum As Double, mode As Long, matrix As Long, degree As Long, channel As Integer, value As Double
    solver.CopyAccepted anchor
    channel = FreeFile: Open folder & "\ASDForceProjectionTest.bin" For Binary Access Write As #channel
    For mode = 0 To 8
        field = anchor
        If mode > 0 Then
            For degree = 1 To UBound(field)
                field(degree) = anchor(degree) + 0.01 * GeomMax(Abs(anchor(degree)), 0.000001) * Sin(mode * 0.31 + degree * 0.73)
            Next degree
        End If
        For matrix = 0 To 1
            If Not solver.TestCompareForceEquationProjection(field, matrix = 1, maximum) Then
                Close #channel: Err.Raise 5, "TestForceEquationProjection", "Силовая читающая проекция изменила уравнения, матрицу или принятую историю."
            End If
            value = mode: Put #channel, , value: value = matrix: Put #channel, , value: Put #channel, , maximum
        Next matrix
    Next mode
    Close #channel
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проходит материальный участок собственными шагами VBA; только равновесные допустимые поля принимаются в историю.
Private Function TestRunASDCompressionSeries(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, _
        ByVal trajectory As CLoadPathVector, ByVal point As Long, ByVal side As Long, ByVal firstTarget As Double, _
        ByVal currentLambda As Double) As String
    On Error GoTo Failed
    Dim budget As New CCoupledWallBudget: budget.Initialize 240#: solver.SetWallBudget budget
    Dim offset() As Double, direction() As Double, anchor() As Double, previous() As Double, prediction() As Double
    Dim field() As Double, actual() As Double, history As New Collection, seed As Variant
    trajectory.Components offset, direction: solver.CopyAccepted anchor: previous = anchor
    Dim measure As Double, previousMeasure As Double, previousLambda As Double, target As Double, nominal As Double, step As Double
    If Not solver.TryReadAcceptedASDCompression(point, side, measure) Then Err.Raise 5, , "Не прочитана принятая мера сжатия ASD."
    nominal = firstTarget - measure: step = nominal: previousMeasure = measure: previousLambda = currentLambda
    If nominal <= 0# Then Err.Raise 5, , "Цель материального продолжения должна превышать принятую координату."
    Dim initialFraction As Double, initialChannel As Integer
    If Len(Dir$(folder & "\ASDStrainInitialStep.bin")) > 0 Then
        initialChannel = FreeFile: Open folder & "\ASDStrainInitialStep.bin" For Binary Access Read As #initialChannel
        If LOF(initialChannel) <> 8 Then Err.Raise 5, , "Неверная запись начального материального шага."
        Get #initialChannel, , initialFraction: Close #initialChannel
        If initialFraction < 0.0625 Or initialFraction > 1# Then Err.Raise 5, , "Доля начального материального шага должна быть от 1/16 до 1."
        step = nominal * initialFraction
    End If
    Dim attempt As Long, degree As Long, factor As Double, initialLambda As Double, ratio As Double, solved As Boolean
    Dim material As Double, steel As Double, critical As Long, kind As Long, maximumLambda As Double, reached As Boolean
    Dim reason As String, packet As String, channel As Integer, item As Variant, value As Double
    maximumLambda = currentLambda
    channel = FreeFile: Open folder & "\ASDStrainTargets.bin" For Binary Access Write As #channel
    For attempt = 1 To 128
        If solver.WallTimeExpired Then reason = "Время": Exit For
        target = measure + step: Put #channel, , target
        prediction = anchor: initialLambda = currentLambda
        If measure > previousMeasure Then
            ratio = step / (measure - previousMeasure)
            For degree = 1 To UBound(anchor): prediction(degree) = anchor(degree) + ratio * (anchor(degree) - previous(degree)): Next degree
            initialLambda = currentLambda + ratio * (currentLambda - previousLambda)
        End If
        seed = prediction
        solved = solver.TryASDCompressionDriveStep(offset, direction, point, side, target, initialLambda, factor, 0.0001, 0.001, 30, initialField:=seed)
        packet = folder & "\ASDStrainStep_" & Format$(attempt, "0000") & ".bin"
        TestWriteASDDrivePacket packet, solver, solved, factor, budget.ElapsedSeconds
        If solved Then
            solver.ReadSpatialMaterialUtilization material, steel, critical, kind
            If material > 1# Then
                solver.DiscardStep: step = step * 0.5
            ElseIf factor > 100# Then
                reason = "Граница поиска": solver.DiscardStep: Exit For
            Else
                solver.copyTrial field, actual
                previous = anchor: previousLambda = currentLambda: previousMeasure = measure
                solver.AcceptStep: history.Add field
                anchor = field: currentLambda = factor: maximumLambda = GeomMax(maximumLambda, factor)
                If Not solver.TryReadAcceptedASDCompression(point, side, measure) Then Err.Raise 5, , "Не прочитана новая принятая координата ASD."
                If material >= 0.99 Then reached = True: reason = "Материальная окрестность": Exit For
                step = GeomMin(nominal, step * 1.25)
            End If
        Else
            step = step * 0.5
        End If
        If step < nominal / 16# Then reason = "Исчерпан конечный шаг": Exit For
    Next attempt
    Close #channel: channel = 0
    If Len(reason) = 0 Then reason = "Бюджет проб"
    If history.Count > 0 Then TestWriteCapacityFields folder, history
    channel = FreeFile: Open folder & "\ASDStrainSeries.bin" For Binary Access Write As #channel
    For Each item In Array(Abs(CLng(reached)), currentLambda, maximumLambda, material, steel, critical, kind, budget.ElapsedSeconds, history.Count, attempt)
        value = CDbl(item): Put #channel, , value
    Next item
    Close #channel: channel = 0
    Dim report As Object: Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\ASDStrainSeriesStatus.txt", True, True)
    report.WriteLine reason: report.WriteLine solver.ResultMeta.diagnosticDetails: report.Close
    TestRunASDCompressionSeries = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    TestRunASDCompressionSeries = "RUNTIME ERROR: " & Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Снимает матрицу и невязку в собственном прогнозе и в независимом поле от одной принятой истории.
Private Function TestCheckShearLinearization(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, _
        ByVal operators As CCoupledElasticState, ByVal trajectory As CLoadPathVector, ByVal history As Collection, _
        ByVal previousLambda As Double, ByVal currentLambda As Double, ByRef referenceField As Variant, _
        ByVal referenceLambda As Double) As String
    On Error GoTo Failed
    Dim channel As Integer, target As Double
    channel = FreeFile: Open folder & "\ShearLinearization.bin" For Binary Access Read As #channel
    If LOF(channel) <> 8 Then Err.Raise 5, , "Неверная запись уровня среднего сдвига."
    Get #channel, , target: Close #channel: channel = 0
    Dim previous() As Double, anchor() As Double, field() As Double, offset() As Double, direction() As Double, projection() As Double
    Dim coordinate As Double, spacing As Double, controlName As String, degree As Long, equation As Long, probe As Long
    previous = history(history.Count - 1): anchor = history(history.Count): trajectory.Components offset, direction
    If Not solver.SelectTransverseDeformationControl(previous, anchor, direction, projection, coordinate, spacing, controlName) Then _
        Err.Raise 5, , "Не определено направление среднего сдвига."
    Dim ratio As Double, factor As Double, load(1 To 6) As Double, external() As Double, residual() As Double, matrix() As Double
    Dim revision As Long
    ratio = (target - coordinate) / spacing: field = anchor
    For degree = 1 To UBound(field): field(degree) = anchor(degree) + ratio * (anchor(degree) - previous(degree)): Next degree
    factor = currentLambda + ratio * (currentLambda - previousLambda)
    Dim ownSeed As Variant, initialLambda As Double, solved As Boolean, budget As CCoupledWallBudget, iterationLimit As Variant
    ownSeed = field: initialLambda = factor
    For Each iterationLimit In Array(30, 80)
        Set budget = New CCoupledWallBudget: budget.Initialize 30#: solver.SetWallBudget budget
        solved = solver.TryDeformationStep(offset, direction, projection, target, initialLambda, factor, 0.0001, 0.001, CLng(iterationLimit), _
                initialField:=ownSeed, allowHybridRecovery:=True)
        TestWriteASDDrivePacket folder & "\OwnTrial" & CStr(iterationLimit) & ".bin", solver, solved, factor, budget.ElapsedSeconds
        solver.DiscardStep
        If Not solver.ReplayAcceptedFields(history, history.Count) Then Err.Raise 5, , "Не восстановлена исходная история корректировщика."
    Next iterationLimit
    revision = solver.AcceptedRevision: factor = initialLambda
    For probe = 1 To 2
        If probe = 2 Then field = referenceField: factor = referenceLambda
        For degree = 1 To 6: load(degree) = offset(degree) + factor * direction(degree): Next degree
        operators.LoadEquations load(1), load(2), load(3), load(4), load(5), load(6), external
        If Not solver.TestEquilibriumLinearization(field, True, False, residual, matrix) Then Err.Raise 5, , "Не собрана касательная контрольного поля."
        channel = FreeFile: Open folder & "\ShearMatrix_" & CStr(probe) & ".bin" For Binary Access Write As #channel
        Put #channel, , factor
        For degree = 1 To UBound(field): Put #channel, , field(degree): Next degree
        For degree = 1 To UBound(field): Put #channel, , projection(degree): Next degree
        For equation = 1 To UBound(field)
            residual(equation) = residual(equation) - external(equation): Put #channel, , residual(equation)
            For degree = 1 To UBound(field): Put #channel, , matrix(degree, equation): Next degree
        Next equation
        Close #channel: channel = 0
    Next probe
    If solver.AcceptedRevision <> revision Then Err.Raise 5, , "Сверка касательной изменила историю материалов."
    Set budget = New CCoupledWallBudget: budget.Initialize 30#: solver.SetWallBudget budget
    solved = solver.TryDeformationStep(offset, direction, projection, target, referenceLambda, factor, 0.0001, 0.001, 30, _
            initialField:=referenceField, allowHybridRecovery:=True)
    TestWriteASDDrivePacket folder & "\ReferenceTrial.bin", solver, solved, factor, budget.ElapsedSeconds
    If solved Then solver.DiscardStep
    TestCheckShearLinearization = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    TestCheckShearLinearization = "RUNTIME ERROR: " & Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Ведёт собственный прогноз поля по заданным уровням среднего сдвига от принятой предыстории.
Private Function TestRunMeanShearTargets(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, _
        ByVal trajectory As CLoadPathVector, ByVal history As Collection, ByVal previousLambda As Double, _
        ByVal currentLambda As Double) As String
    On Error GoTo Failed
    Dim channel As Integer, count As Long, i As Long, degree As Long, targets() As Double
    Dim solveAbsolute As Double, solveRelative As Double, recoveryAbsolute As Double, recoveryRelative As Double
    solveAbsolute = 0.0001: solveRelative = 0.001
    channel = FreeFile: Open folder & "\MeanShearTargets.bin" For Binary Access Read As #channel
    Get #channel, , count
    If count < 1 Or count > 128 Then Err.Raise 5, , "Неверное число заданных уровней сдвига."
    If LOF(channel) <> 4 + 8 * count And LOF(channel) <> 20 + 8 * count Then Err.Raise 5, , "Неверная длина записи уровней сдвига."
    ReDim targets(1 To count)
    For i = 1 To count: Get #channel, , targets(i): Next i
    If LOF(channel) = 20 + 8 * count Then
        recoveryAbsolute = solveAbsolute: recoveryRelative = solveRelative
        Get #channel, , solveAbsolute: Get #channel, , solveRelative
        If solveAbsolute <= 0# Or solveAbsolute > recoveryAbsolute Or solveRelative < 0# Or solveRelative > recoveryRelative Then _
            Err.Raise 5, , "Допуски уточнения должны лежать в пределах штатной приёмки."
    End If
    Close #channel: channel = 0
    Dim previous() As Double, anchor() As Double, prediction() As Double, projection() As Double, seed As Variant
    Dim offset() As Double, direction() As Double, field() As Double, actual() As Double
    Dim coordinate As Double, spacing As Double, controlName As String
    previous = history(history.Count - 1): anchor = history(history.Count)
    trajectory.Components offset, direction
    If Not solver.SelectTransverseDeformationControl(previous, anchor, direction, projection, coordinate, spacing, controlName) Then _
        Err.Raise 5, , "Не определено направление среднего сдвига."
    Dim budget As New CCoupledWallBudget: budget.Initialize 90#: solver.SetWallBudget budget
    Dim ratio As Double, initialLambda As Double, factor As Double, achieved As Double, solved As Boolean
    Dim material As Double, steel As Double, point As Long, kind As Long, reason As String, accepted As Long
    For i = 1 To count
        If solver.WallTimeExpired Then reason = "TimeLimit": Exit For
        If targets(i) <= coordinate Or spacing <= 0# Then Err.Raise 5, , "Цель сдвига должна возрастать вдоль выбранного направления."
        ratio = (targets(i) - coordinate) / spacing: prediction = anchor
        For degree = 1 To UBound(anchor)
            prediction(degree) = anchor(degree) + ratio * (anchor(degree) - previous(degree))
        Next degree
        initialLambda = currentLambda + ratio * (currentLambda - previousLambda): seed = prediction
        solved = solver.TryDeformationStep(offset, direction, projection, targets(i), initialLambda, factor, _
                solveAbsolute, solveRelative, 30, initialField:=seed, allowHybridRecovery:=True, _
                recoveryAbsoluteTolerance:=recoveryAbsolute, recoveryRelativeTolerance:=recoveryRelative)
        TestWriteASDDrivePacket folder & "\MeanShearStep_" & Format$(i, "0000") & ".bin", solver, solved, factor, budget.ElapsedSeconds
        If Not solved Then
            If solver.WallTimeExpired Then reason = "TimeLimit" Else reason = "NumFail"
            Exit For
        End If
        solver.copyTrial field, actual: achieved = 0#
        For degree = 1 To UBound(field): achieved = achieved + projection(degree) * field(degree): Next degree
        solver.ReadSpatialMaterialUtilization material, steel, point, kind
        If Abs(achieved - targets(i)) * 30000# > 0.0001 Or achieved <= coordinate Then reason = "ShearResidual"
        If factor <= 0# Then reason = "NonpositiveLoad"
        If material > 1# Or steel > 1# Then reason = "MaterialLimit"
        If Len(reason) > 0 Then solver.DiscardStep: Exit For
        solver.AcceptStep: accepted = accepted + 1
        spacing = achieved - coordinate: coordinate = achieved
        previous = anchor: anchor = field: previousLambda = currentLambda: currentLambda = factor
    Next i
    If accepted = count Then reason = "AllTargets"
    Dim report As Object: Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\MeanShearStatus.txt", True, True)
    report.WriteLine reason: report.WriteLine CStr(accepted): report.Close
    TestRunMeanShearTargets = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    TestRunMeanShearTargets = "RUNTIME ERROR: " & Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет фактическую пробу общего корректировщика, включая отклонённую, без принятия материала.
Private Sub TestWriteASDDrivePacket(ByVal file As String, ByVal solver As CCoupledNewtonSolver, _
        ByVal solved As Boolean, ByVal factor As Double, ByVal seconds As Double)
    Dim channel As Integer, field() As Double, actual() As Double, material As Double, steel As Double, critical As Long, kind As Long
    If solved Then
        solver.copyTrial field, actual: solver.ReadSpatialMaterialUtilization material, steel, critical, kind
    End If
    Dim item As Variant, value As Double, i As Long
    channel = FreeFile: Open file For Binary Access Write As #channel
    For Each item In Array(Abs(CLng(solved)), factor, seconds, material, steel, critical, kind, solver.IterationCount)
        value = CDbl(item): Put #channel, , value
    Next item
    If solved Then
        For i = 1 To 6: Put #channel, , actual(i): Next i
        For i = 1 To UBound(field): Put #channel, , field(i): Next i
    End If
    Close #channel
    Dim report As Object: Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(Left$(file, Len(file) - 4) & ".txt", True, True)
    report.WriteLine solver.ResultMeta.resultComment: report.WriteLine solver.ResultMeta.diagnosticDetails: report.Close
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сверяет производные по независимым разностям на силовых и граничных точках всех трёх станций; принятая история должна сохраниться.
Private Sub TestReadASDCompressionGradients(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, _
        ByVal operators As CCoupledElasticState, ByVal controlPoint As Long)
    Dim before() As Double, after() As Double, strain(1 To 6) As Double, slope(1 To 6) As Double
    Dim trial(1 To 6) As Double, gradient(1 To 6) As Double, numeric(1 To 6) As Double
    Dim revision As Long, point As Variant, side As Long, component As Long, i As Long, channel As Integer
    Dim value As Double, step As Double, error As Double, maximum As Double
    Dim previousSlope As Double, refined As Long
    solver.CopyAccepted before: revision = solver.AcceptedRevision
    channel = FreeFile: Open folder & "\ASDStrainGradients.bin" For Binary Access Write As #channel
    For Each point In Array(1, 14, 25, controlPoint, operators.ConcretePointCount)
        operators.PointStrain CLng(point), before, strain: operators.AxialGradientAtPoint CLng(point), before, slope
        For side = -1 To 1
            For i = 1 To 6: trial(i) = strain(i) + side * 0.001 * slope(i): Next i
            If Not solver.TryReadASDCompressionDriveAtStation(CLng(point), side, trial, value, gradient) Then Err.Raise 5, , "Не прочитана текущая мера сжатия ASD."
            maximum = 0#
            For component = 1 To 6
                step = 0.0000005 * GeomMax(0.001, Abs(trial(component)))
                previousSlope = TestCompressionDifference(solver, CLng(point), side, trial, component, step)
                ' Около смены знака главного напряжения первая проба может пересекать две ветви.
                ' Подбираем шаг по сходимости самих разностей, независимо от проверяемого градиента.
                For refined = 1 To 6
                    step = step / 4#
                    numeric(component) = TestCompressionDifference(solver, CLng(point), side, trial, component, step)
                    If Abs(previousSlope - numeric(component)) <= 0.00002 * GeomMax(1#, Abs(numeric(component))) Then Exit For
                    previousSlope = numeric(component)
                Next refined
                If refined > 6 Then Close #channel: Err.Raise 5, , "Разностная проверка ASD не выделила локальную производную."
                error = Abs(gradient(component) - numeric(component)) / GeomMax(1#, Abs(numeric(component)))
                maximum = GeomMax(maximum, error)
            Next component
            Put #channel, , CDbl(point): Put #channel, , CDbl(side): Put #channel, , value
            For component = 1 To 6: Put #channel, , gradient(component): Next component
            For component = 1 To 6: Put #channel, , numeric(component): Next component
            Put #channel, , maximum
            If maximum > 0.00005 Then Close #channel: Err.Raise 5, , "Градиент текущей меры сжатия ASD не совпал с независимой разностью."
        Next side
    Next point
    Close #channel
    solver.CopyAccepted after
    If solver.AcceptedRevision <> revision Then Err.Raise 5, , "Чтение координаты ASD изменило ревизию принятой истории."
    For i = 1 To UBound(before)
        If before(i) <> after(i) Then Err.Raise 5, , "Чтение координаты ASD изменило принятое поле."
    Next i
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает симметричную разность одной компоненты при одной истории, точно возвращает исходную деформацию.
Private Function TestCompressionDifference(ByVal solver As CCoupledNewtonSolver, ByVal point As Long, ByVal side As Long, _
        ByRef trial() As Double, ByVal component As Long, ByVal step As Double) As Double
    Dim center As Double, plus As Double, minus As Double, unused(1 To 6) As Double
    center = trial(component)
    trial(component) = center + step
    If Not solver.TryReadASDCompressionDriveAtStation(point, side, trial, plus, unused, False) Then Err.Raise 5, , "Не прочитана положительная разностная проба ASD."
    trial(component) = center - step
    If Not solver.TryReadASDCompressionDriveAtStation(point, side, trial, minus, unused, False) Then Err.Raise 5, , "Не прочитана отрицательная разностная проба ASD."
    trial(component) = center
    TestCompressionDifference = (plus - minus) / (2# * step)
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет силовой прогноз и два деформационных полушага. В историю принимается только решённая допустимая середина.
' Полный шаг начинается с этой середины; силовая направляющая проба материал не принимает и пределом не считается.
Private Function TestRunForceGuidedControl(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, _
        ByVal trajectory As CLoadPathVector, ByVal history As Collection, _
        ByVal previousLambda As Double, ByVal currentLambda As Double) As String
    On Error GoTo Failed
    Dim channel As Integer, factor As Double, i As Long, width As Long
    channel = FreeFile: Open folder & "\FrozenLoad.bin" For Binary Access Read As #channel
    If LOF(channel) <> 8 Then Err.Raise 5, , "Неверная запись множителя силовой направляющей пробы."
    Get #channel, , factor: Close #channel: channel = 0
    Dim previous() As Double, anchor() As Double, prediction() As Double, offset() As Double, direction() As Double
    Dim seed As Variant, fallback As Variant, load(1 To 6) As Double, ratio As Double
    previous = history(history.Count - 1): anchor = history(history.Count): width = UBound(anchor)
    prediction = anchor
    If currentLambda = previousLambda Then Err.Raise 5, , "Не различается исходная силовая секущая."
    ratio = (factor - currentLambda) / (currentLambda - previousLambda)
    For i = 1 To width: prediction(i) = anchor(i) + ratio * (anchor(i) - previous(i)): Next i
    trajectory.Components offset, direction
    For i = 1 To 6: load(i) = offset(i) + factor * direction(i): Next i
    seed = prediction: fallback = anchor
    Dim budget As New CCoupledWallBudget: budget.Initialize 120#: solver.SetWallBudget budget
    Dim solved As Boolean, field() As Double, guide() As Double, actual() As Double
    Dim material As Double, steel As Double, point As Long, kind As Long, report As Object
    Dim values As Variant, item As Variant, value As Double, phase As Long, lambdaValue As Double, guideLambda As Double
    Dim movement() As Double, projection() As Double, coordinate As Double, spacing As Double, increment As Double
    Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\ForceControlStatus.txt", True, True)
    solved = solver.TryStep(load(1), load(2), load(3), load(4), load(5), load(6), _
        0.0001, 0.001, 80, initialField:=seed, fallbackField:=fallback)
    For phase = 0 To 2
        If phase > 0 Then
            solved = solver.TryDeformationStep(offset, direction, projection, coordinate + phase * increment / 2#, _
                lambdaValue, factor, 0.0001, 0.001, 30, initialField:=seed, allowHybridRecovery:=True)
            lambdaValue = factor
        End If
        report.WriteLine "Фаза: " & CStr(phase) & "; решено: " & CStr(solved) & "; lambda: " & CStr(factor)
        report.WriteLine solver.ResultMeta.diagnosticDetails
        channel = FreeFile: Open folder & "\ForceControl" & CStr(phase) & ".bin" For Binary Access Write As #channel
        material = 0#: steel = 0#: point = 0: kind = 0
        If solved Then
            solver.copyTrial field, actual
            solver.ReadSpatialMaterialUtilization material, steel, point, kind
        End If
        values = Array(Abs(CLng(solved)), factor, budget.ElapsedSeconds, material, steel, point, kind, solver.IterationCount)
        For Each item In values: value = CDbl(item): Put #channel, , value: Next item
        If solved Then
            For i = 1 To 6: Put #channel, , actual(i): Next i
            For i = 1 To width: Put #channel, , field(i): Next i
        End If
        Close #channel: channel = 0
        If Not solved Or material > 1# Or factor <= 0# Then Exit For
        If phase = 0 Then
            guide = field: guideLambda = factor
            movement = guide
            For i = 1 To width: movement(i) = guide(i) - anchor(i): Next i
            If Len(Dir$(folder & "\UseOldProjection.flag")) > 0 Then
                For i = 1 To width: movement(i) = anchor(i) - previous(i): Next i
            End If
            If Not solver.SelectSpatialDirectionControl(previous, anchor, movement, projection, coordinate, spacing) Then _
                Err.Raise 5, , "Не определена мера силового направляющего поля."
            For i = 1 To width: increment = increment + projection(i) * (guide(i) - anchor(i)): Next i
            If increment <= 0# Then Err.Raise 5, , "Направляющая проба не продвигается по выбранной мере."
            report.WriteLine "Приращение меры: " & CStr(increment) & "; исходный шаг: " & CStr(spacing)
            prediction = anchor
            For i = 1 To width: prediction(i) = anchor(i) + (guide(i) - anchor(i)) / 2#: Next i
            seed = prediction: lambdaValue = (currentLambda + factor) / 2#
            solver.DiscardStep
        ElseIf phase = 1 Then
            solver.AcceptStep: history.Add field
            seed = guide: lambdaValue = guideLambda
        End If
    Next phase
    report.WriteLine "Предел несущей способности этой пробой не подтверждается."
    report.Close
    TestRunForceGuidedControl = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    TestRunForceGuidedControl = "RUNTIME ERROR: " & Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
    If Not report Is Nothing Then report.Close
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Продолжает исходную историю собственными силовыми пробами; численный отказ уменьшает только следующий прирост нагрузки.
' Сохраняет каждое принятое поле. Материальная близость здесь не подтверждает определяющий пик полного пути.
Private Function TestRunFrozenLoadSeries(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, _
        ByVal trajectory As CLoadPathVector, ByVal history As Collection, _
        ByVal previousLambda As Double, ByVal currentLambda As Double) As String
    On Error GoTo Failed
    Dim channel As Integer, initialTarget As Double, increment As Double, target As Double
    channel = FreeFile: Open folder & "\FrozenLoad.bin" For Binary Access Read As #channel
    Get #channel, , initialTarget: Close #channel: channel = 0
    increment = initialTarget - currentLambda
    If increment = 0# Or initialTarget < 0# Then Err.Raise 5, , "Задайте отличающуюся неотрицательную цель силовой серии."
    If increment < 0# And currentLambda >= previousLambda Then Err.Raise 5, , "Серия разгрузки требует двух состояний на нисходящей ветви."
    Dim budget As New CCoupledWallBudget
    budget.Initialize 180#: solver.SetWallBudget budget
    Dim stepIndex As Long, attempt As Long, accepted As Long, child As String, execution As String, reason As String
    Dim solved As Double, material As Double, steel As Double, point As Long, kind As Long, passed As Boolean
    Dim field() As Double, actual() As Double, unused As Double, report As Object
    For stepIndex = 1 To 12
        passed = False
        For attempt = 1 To 4
            If budget.IsExpired Then reason = "Время; предел не подтверждён.": Exit For
            child = folder & "\Step" & Format$(stepIndex, "00") & "-" & CStr(attempt)
            MkDir child
            If Len(Dir$(folder & "\FrozenTolerance.bin")) > 0 Then _
                FileCopy folder & "\FrozenTolerance.bin", child & "\FrozenTolerance.bin"
            target = GeomMax(0#, currentLambda + increment)
            channel = FreeFile: Open child & "\FrozenLoad.bin" For Binary Access Write As #channel
            Put #channel, , target: Close #channel: channel = 0
            execution = TestRunFrozenLoad(child, solver, trajectory, history, previousLambda, currentLambda)
            If execution <> "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0" Then
                If budget.IsExpired Then reason = "Время; предел не подтверждён.": Exit For
                Err.Raise 5, , execution
            End If
            channel = FreeFile: Open child & "\FrozenLoadResult.bin" For Binary Access Read As #channel
            Get #channel, , solved: Get #channel, , unused: Get #channel, , unused: Get #channel, , material
            Close #channel: channel = 0
            If solved <> 0# And material <= 1# Then
                solver.copyTrial field, actual
                solver.ReadSpatialMaterialUtilization material, steel, point, kind
                solver.AcceptStep: history.Add field
                previousLambda = currentLambda: currentLambda = target
                channel = FreeFile: Open child & "\Accepted.flag" For Output As #channel
                Print #channel, "Accepted": Close #channel: channel = 0
                accepted = accepted + 1: passed = True
                If material >= 0.99 Then reason = "Материальная близость; определяющий пик ещё не проверен."
                If target = 0# And Len(reason) = 0 Then reason = "Достигнута нулевая переменная нагрузка на выбранном пути."
                increment = increment * 1.25
                Exit For
            End If
            increment = increment * 0.5
        Next attempt
        If Not passed Or Len(reason) > 0 Then Exit For
    Next stepIndex
    If Len(reason) = 0 Then reason = "Пробная серия завершена; предел не подтверждён."
    Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\SeriesStatus.txt", True, True)
    report.WriteLine "Принято: " & CStr(accepted) & "; lambda: " & CStr(currentLambda) & "; время, с: " & CStr(budget.ElapsedSeconds)
    report.WriteLine reason: report.Close
    TestRunFrozenLoadSeries = "TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0"
    Exit Function
Failed:
    TestRunFrozenLoadSeries = "RUNTIME ERROR: " & Err.Description
    On Error Resume Next
    If channel <> 0 Then Close #channel
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет, даёт ли отклонённая дуговая поправка разрешимый переход через материальную границу.
Private Sub TestArcPrincipalEvent(ByVal folder As String, ByVal solver As CCoupledNewtonSolver, _
        ByRef offset() As Double, ByRef direction() As Double, ByRef previous() As Double, ByVal currentLambda As Double)
    Dim report As Object
    Set report = CreateObject("Scripting.FileSystemObject").CreateTextFile(folder & "\TransitionStatus.txt", True, True)
    Dim canPrepare As Boolean
    canPrepare = solver.CanPreparePrincipalTransition(previous, currentLambda, 0.000000001, 0.0000000001)
    report.WriteLine "Отклонённый сегмент: " & CStr(solver.HasPrincipalTransitionSegment)
    report.WriteLine "Распознана материальная граница: " & CStr(canPrepare)
    If canPrepare Then
        Dim transition As CCoupledPrincipalTransition, factor As Double, projection() As Double, incoming As Boolean, outgoing As Boolean
        solver.TestBeginPrincipalEventCapture
        incoming = solver.TryPreparePrincipalTransition(offset, direction, previous, currentLambda, 0.000000001, 0.0000000001, _
            60, transition, factor, projection)
        report.WriteLine "Решена входящая сторона: " & CStr(incoming)
        report.WriteLine solver.ResultMeta.diagnosticDetails
        If incoming Then
            Dim material As Double, steel As Double, point As Long, kind As Long
            solver.ReadSpatialMaterialUtilization material, steel, point, kind
            report.WriteLine "Входящий lambda: " & CStr(factor) & "; использование материалов: " & CStr(material)
            report.WriteLine "Точка события: " & CStr(transition.point) & "; станция: " & CStr(transition.side) & _
                "; главное напряжение: " & CStr(transition.principalIndex)
            If factor > 0# And material <= 1# Then
                solver.AcceptStep
                outgoing = solver.TryCompletePrincipalTransition(transition, offset, direction, factor, 60, _
                    currentLambda, projection, 0.000000001, 0.0000000001)
                report.WriteLine "Решена исходящая сторона: " & CStr(outgoing)
                report.WriteLine solver.ResultMeta.diagnosticDetails
                If outgoing Then
                    solver.ReadSpatialMaterialUtilization material, steel, point, kind
                    report.WriteLine "Исходящий lambda: " & CStr(currentLambda) & "; использование материалов: " & CStr(material)
                    If currentLambda > 0# And material <= 1# Then
                        Dim departure As Boolean, departureDirection() As Double, departureLambda As Double, coordinate As Double
                        Dim seed As Variant, seedLambda As Double
                        solver.AcceptStep
                        departure = solver.TryPrincipalDepartureControl(transition, currentLambda, departureDirection, _
                            departureLambda, projection, coordinate, linearizationField:=seed, linearizationLambda:=seedLambda, _
                            maxIterations:=60, forceAbsoluteTolerance:=0.000000001, forceRelativeTolerance:=0.0000000001)
                        report.WriteLine "Проверено направление выхода: " & CStr(departure)
                        report.WriteLine solver.TestPrincipalDepartureDiagnostic(transition, currentLambda)
                    Else
                        solver.DiscardStep
                    End If
                End If
            End If
        End If
        Dim records As Collection: Set records = solver.TestCopyPrincipalEventCapture()
        report.WriteLine "Записано проб события: " & CStr(records.Count)
    End If
    report.Close
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет параметры каждого принятого состояния для независимой проверки всех шести усилий.
Private Sub TestWriteCapacityLoadTrace(ByVal folder As String, ByVal trace As CCoupledLoadTrace, _
        Optional ByVal fileName As String = "LoadTrace.bin")
    If trace Is Nothing Then Exit Sub
    Dim channel As Integer, i As Long, fraction As Double, factor As Double
    channel = FreeFile: Open folder & "\" & fileName For Binary Access Write As #channel
    Put #channel, , CLng(trace.Count)
    For i = 1 To trace.Count
        trace.ReadPoint i, fraction, factor
        Put #channel, , fraction: Put #channel, , factor
    Next i
    Close #channel
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сохраняет полную историю допустимых полей для независимого интегрирования напряжений по шести усилиям.
Private Sub TestWriteCapacityFields(ByVal folder As String, ByVal fields As Collection)
    Dim channel As Integer, field() As Double, i As Long, j As Long
    channel = FreeFile: Open folder & "\History.bin" For Binary Access Write As #channel
    For i = 1 To fields.Count
        field = fields(i)
        If i = 1 Then Put #channel, , CLng(UBound(field))
        For j = 1 To UBound(field): Put #channel, , field(j): Next j
    Next i
    Close #channel
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сверяет шесть сохранённых признаков масштабирования и чтение порогов при ручном пересчёте.
Public Function TestRunCapacityCriteriaConfig() As String
    On Error GoTo Failed
    Dim table As Object, pathCell As Object, criteria As Object, component As Long, previousValue As Variant
    Set table = ThisWorkbook.Names("rngLoadCombinations").RefersToRange
    Set criteria = ThisWorkbook.Names("rngCapacityCriteria").RefersToRange
    If table.Columns.Count <> 15 Then Err.Raise 5, , "Отсутствуют шесть полей масштабирования."
    For component = 1 To 6
        Set pathCell = table.Cells(2, 9 + component)
        previousValue = pathCell.Value2
        pathCell.Value2 = 1
        If Not pathCell.Validation.Value Then Err.Raise 5, , "Excel отклонил единицу в признаке масштабирования."
        pathCell.Value2 = 0
        If Not pathCell.Validation.Value Then Err.Raise 5, , "Excel отклонил ноль в признаке масштабирования."
        pathCell.Value2 = 2
        If pathCell.Validation.Value Then Err.Raise 5, , "Excel разрешил два в признаке масштабирования."
        pathCell.Value2 = previousValue
    Next component
    Dim descriptor As New CLoadPathDescriptor
    If descriptor.CombinationKey("Auto") <> "LambdaAll6" Or descriptor.CombinationKey("") <> "LambdaAll6" Then _
        Err.Raise 5, , "Пустая ячейка и сохранённый Auto должны означать All6."
    Dim originalCalculation As Long, reader As New CSystemSettingsReader
    originalCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    criteria.Cells(2, 2).Value2 = 0.012
    criteria.Cells(2, 3).Value2 = 0.019
    criteria.Cells(5, 2).Value2 = 0.0034
    criteria.Cells(5, 3).ClearContents
    criteria.Cells(6, 2).Value2 = 7#
    reader.LoadFromWorkbook ThisWorkbook: reader.LoadCoupledSettings ThisWorkbook
    If reader.GetRequiredDouble("Steel.TwoLine.Esc2") <> 0.012 Or reader.GetRequiredDouble("Steel.TwoLine.Es2") <> 0.019 Then _
        Err.Raise 5, , "Не прочитаны отдельные пределы стали с общей таблицы."
    If reader.GetRequiredDouble("Coupled.ASDCompressionLimit") <> 0.0034 Then Err.Raise 5, , "Не прочитан предел сжатия ASD."
    If Not reader.GetRequiredBoolean("Capacity.StopAfterFirstPeak") Or reader.GetRequiredDouble("Capacity.PeakDropPercent") <> 7# Then _
        Err.Raise 5, , "Введённый процент спада не включил остановку по пику."
    criteria.Cells(6, 2).ClearContents
    reader.LoadFromWorkbook ThisWorkbook: reader.LoadCoupledSettings ThisWorkbook
    If reader.GetRequiredBoolean("Capacity.StopAfterFirstPeak") Then Err.Raise 5, , "Пустой процент включил остановку по пику."
    Application.Calculation = originalCalculation
    TestRunCapacityCriteriaConfig = "TOTAL_CONFIG_CAPACITY_CRITERIA: passed=1; failed=0"
    Exit Function
Failed:
    Dim reason As String: reason = Err.Description
    If originalCalculation <> 0 Then Application.Calculation = originalCalculation
    TestRunCapacityCriteriaConfig = "RUNTIME ERROR: " & reason
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Меняет три ввода на Config изолированной копии. Диаграммы далее строятся штатным reader.
Private Sub TestReadCapacityLimits(ByVal folder As String, ByVal steel As CSteelMaterialParameters, ByRef limits As CCoupledASDStrainLimits, _
        ByVal configuredDrop As Double, ByRef dropPercent As Double)
    Dim f As Integer, sc As Double, st As Double, bc As Double
    f = FreeFile: Open folder & "\Limits.bin" For Binary Access Read As #f
    Get #f, , sc: Get #f, , st: Get #f, , bc: Close #f
    Dim table As Object, row As Object, settings As New CSystemSettingsReader
    Dim criteria As Object
    On Error Resume Next
    Set criteria = ThisWorkbook.Names("rngCapacityCriteria").RefersToRange
    On Error GoTo 0
    If Not criteria Is Nothing Then
        criteria.Cells(2, 2).Value2 = sc
        criteria.Cells(2, 3).Value2 = st
        criteria.Cells(5, 2).Value2 = bc
        criteria.Cells(5, 3).ClearContents
        If configuredDrop > 0# Then
            criteria.Cells(6, 2).Value2 = configuredDrop
        Else
            criteria.Cells(6, 2).ClearContents
        End If
        GoTo LoadSettings
    End If
    Set table = ThisWorkbook.Names("rngSteelMaterialParameters").RefersToRange
    For Each row In table.Rows
        If row.Cells(1, 1).Value2 = "Steel.TwoLine.Es2" Then row.Cells(1, 2).Value2 = sc: row.Cells(1, 3).Value2 = st
    Next row
    Set table = ThisWorkbook.Names("rngCoupledMaterialSettings").RefersToRange
    For Each row In table.Rows
        If row.Cells(1, 1).Value2 = "Coupled.ASDCompressionLimit" Then row.Cells(1, 2).Value2 = bc
        If row.Cells(1, 1).Value2 = "Coupled.ASDTensionLimit" Then row.Cells(1, 2).ClearContents
    Next row
    If configuredDrop > 0# Then Err.Raise 5, , "В тестовой книге отсутствует блок критериев."
LoadSettings:
    settings.LoadFromWorkbook ThisWorkbook: settings.LoadCoupledSettings ThisWorkbook
    Dim units As New CUnitSystem: units.LoadFromSettings settings
    If Len(Dir$(folder & "\ReferenceSteel.bin")) > 0 Then
        TestSetReferenceSteel folder, units.InputStressToInternal(1#)
        settings.LoadFromWorkbook ThisWorkbook: settings.LoadCoupledSettings ThisWorkbook
    End If
    steel.LoadFromSettings settings, units
    Set limits = ReadWorkbookASDStrainLimits(settings, "ASD")
    If Not criteria Is Nothing Then
        If settings.GetRequiredBoolean("Capacity.StopAfterFirstPeak") Then dropPercent = settings.GetRequiredDouble("Capacity.PeakDropPercent")
    End If
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' В собственной копии задаёт диаграмму продольной стали из паспорта численного эталона.
Private Sub TestSetReferenceSteel(ByVal folder As String, ByVal inputFactor As Double)
    Dim channel As Integer, compression As Double, tension As Double, modulus As Double
    channel = FreeFile: Open folder & "\ReferenceSteel.bin" For Binary Access Read As #channel
    If LOF(channel) <> 24 Then Close #channel: Err.Raise 5, , "Неверная запись параметров эталонной стали."
    Get #channel, , compression: Get #channel, , tension: Get #channel, , modulus: Close #channel
    Dim row As Object, strengthsSet As Boolean, modulusSet As Boolean
    For Each row In ThisWorkbook.Names("rngSteelMaterialParameters").RefersToRange.Rows
        Select Case LCase$(Trim$(CStr(row.Cells(1, 1).Value2)))
            Case "steel.r.uls(i)", "steel.r.i(uls)", "steel.r.uls"
                row.Cells(1, 2).Value2 = compression / inputFactor: row.Cells(1, 3).Value2 = tension / inputFactor
                strengthsSet = True
            Case "steel.e"
                row.Cells(1, 2).Value2 = modulus / inputFactor: row.Cells(1, 3).Value2 = modulus / inputFactor
                modulusSet = True
        End Select
    Next row
    If Not strengthsSet Or Not modulusSet Then Err.Raise 5, , "В тестовой книге не найдены параметры эталонной стали."
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Повторяет материальные приращения в каждой точке трёх станций, включая граничные точки с нулевой площадью.
Private Sub TestReplayMaterialPath(ByVal analysis As CCoupledSectionAnalysis, ByVal spec As CMaterialModelSpec, ByVal fields As Collection, _
        ByRef material As Double, ByRef longitudinal As Double, ByRef transverse As Double, ByRef kind As Long, ByRef previousMaximum As Double, ByRef signedBarStrain As Double)
    Dim solver As CCoupledNewtonSolver, response As CCoupledReinforcedResponse, operators As CCoupledElasticState
    analysis.TestPreparedFrozenSolver spec, solver, response, operators
    Dim model As ICoupledPointResponse: Set model = response
    Dim strain(1 To 6) As Double, slope(1 To 6) As Double, stress(1 To 6) As Double, tangent(1 To 6, 1 To 6) As Double
    Dim field() As Double, station As Long, stepIndex As Long, point As Long, j As Long
    For station = -1 To 1
        model.ClearHistory
        For stepIndex = 1 To fields.Count
            field = fields(stepIndex)
            For point = 1 To operators.pointCount
                operators.PointStrain point, field, strain
                If station <> 0 Then
                    operators.AxialGradientAtPoint point, field, slope
                    For j = 1 To 6: strain(j) = strain(j) + station * 0.001 * slope(j): Next j
                End If
                If model.EvaluatePoint(point, strain, stress, tangent, ctmStressOnly) <> sfcNone Then Err.Raise 5, , "Не воспроизведено состояние материала контрольной ветви."
            Next point
            model.AcceptTrial
            If stepIndex < fields.Count Then previousMaximum = GeomMax(previousMaximum, response.AcceptedMaterialUtilization)
        Next stepIndex
        If response.AcceptedMaterialUtilization > material Then
            material = response.AcceptedMaterialUtilization: kind = response.AcceptedMaterialKind
            If kind = cplSteel Then
                Dim projection() As Double
                operators.CopySteelStrainProjection response.AcceptedMaterialPoint, projection, station * 0.001
                signedBarStrain = 0#
                For j = 1 To UBound(projection): signedBarStrain = signedBarStrain + projection(j) * field(j): Next j
            End If
        End If
        longitudinal = GeomMax(longitudinal, response.AcceptedLongitudinalUtilization)
        transverse = GeomMax(transverse, response.AcceptedTransverseSteelUtilization)
    Next station
End Sub
