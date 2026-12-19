Attribute VB_Name = "modTestCoupledASDTangent"
Option Explicit

' ==========================================================================
' ДЛЯ ТЕСТОВ: алгоритмическая касательная спектрального материала
' ==========================================================================
' Экспортирует все 36 компонент и исходную принятую историю для независимой
' проверки собственных векторов и правила цепочки вне VBA. Не меняет диаграммы.

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет обе калибровки, возврат на разностный путь и точные ключи пробной истории.
Public Function RunTestCoupledASDTangent(ByVal folder As String) As String
    On Error GoTo Failed
    Dim passed As Long, failed As Long, report As String, name As Variant
    TestBackboneSlopes passed, failed, report
    For Each name In Array("default", "ndm_uniaxial")
        TestTangentHistory folder, CStr(name), passed, failed, report
        TestPrincipalBoundary folder, CStr(name), passed, failed, report
    Next name
    RunTestCoupledASDTangent = report & "TOTAL_COUPLED_ASD_TANGENT: passed=" & passed & "; failed=" & failed
    Exit Function
Failed:
    RunTestCoupledASDTangent = report & "RUNTIME ERROR: " & Err.Source & " " & Err.Description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет читающий кэш при смене режима касательной и восстановлении принятой истории.
Public Function RunTestCoupledASDResponseCache(ByVal folder As String) As String
    On Error GoTo Failed
    Dim native As Variant, passed As Long, failed As Long, report As String
    For Each native In Array(False, True)
        TestResponseCacheLifecycle folder, CBool(native), passed, failed, report
    Next native
    RunTestCoupledASDResponseCache = report & "TOTAL_COUPLED_ASD_RESPONSE_CACHE: passed=" & passed & "; failed=" & failed
    Exit Function
Failed:
    RunTestCoupledASDResponseCache = report & "RUNTIME ERROR: " & Err.Source & " " & Err.Description
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сверяет границы интерполяции, обновление истории и градиенты от одной принятой опоры.
Public Function RunTestCoupledASDBackboneBranches() As String
    On Error GoTo Failed
    Dim passed As Long, failed As Long, report As String
    TestBackboneSlopes passed, failed, report
    TestBackboneLimits passed, failed, report
    TestReadingBackboneCoordinate passed, failed, report
    RunTestCoupledASDBackboneBranches = report & "TOTAL_COUPLED_ASD_BACKBONE_BRANCHES: passed=" & passed & "; failed=" & failed
    Exit Function
Failed:
    RunTestCoupledASDBackboneBranches = report & "RUNTIME ERROR: " & Err.Source & " " & Err.Description
End Function

Private Sub TestBackboneLimits(ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    Dim x(1 To 4) As Double, n(1 To 4) As Double, e(1 To 4) As Double
    x(2) = 0.001: x(3) = 0.003: x(4) = 0.005
    n(2) = 10#: n(3) = 8#: n(4) = 2#: e(2) = 12#: e(3) = 18#: e(4) = 20#
    Dim branch As New CCoupledConcreteBackbone: branch.Initialize x, n, e, 4, 0.01
    Dim lower As Double, upper As Double, nominal As Double, effective As Double, slopeN As Double, slopeE As Double
    Dim node As Long, coordinate As Double, boundary As Double, limits As Long
    For node = 2 To 4
        coordinate = x(node)
        limits = branch.ReadSegmentLimits(coordinate, lower, boundary)
        branch.StressesAndSlopes boundary, nominal, effective, slopeN, slopeE
        TestRecord (limits And 2) <> 0 And Abs(boundary - x(node) - 0.000000001) < 0.00000000000001, _
            "верхняя граница " & node, passed, failed, report
        TestRecord slopeN < 0# Or node = 2, "наклон на верхней границе " & node, passed, failed, report
        limits = branch.ReadSegmentLimits(boundary + 0.0000000001, lower, upper)
        TestRecord (limits And 1) <> 0 And Abs(lower - boundary) < 0.00000000000001, _
            "нижняя граница следующего отрезка " & node, passed, failed, report
        If node = 4 Then TestRecord limits = 1, "открытый хвост", passed, failed, report
    Next node
End Sub

Private Sub TestReadingBackboneCoordinate(ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    Dim x(1 To 4) As Double, n(1 To 4) As Double, e(1 To 4) As Double
    x(2) = 0.0002: x(3) = 0.0008: x(4) = 0.003
    n(2) = 3#: n(3) = 1#: n(4) = 0.05: e(2) = 5#: e(3) = 8#: e(4) = 12#
    Dim tension As New CCoupledConcreteBackbone, compression As New CCoupledConcreteBackbone
    tension.Initialize x, n, e, 4, 0.001
    n(2) = 8#: n(3) = 21#: n(4) = 30#: e(2) = 9#: e(3) = 24#: e(4) = 40#
    compression.Initialize x, n, e, 4, 0.001
    Dim flow As New CCoupledASDFlow: flow.Initialize tension, compression, 30000#, 0.2, True
    Dim material As New CCoupledConcreteResponse, response As ICoupledPointResponse
    material.InitializeASD 1, flow: Set response = material
    Dim strain(1 To 6) As Double, gradient(1 To 6) As Double, unused(1 To 6) As Double
    Dim stress(1 To 6) As Double, tangent(1 To 6, 1 To 6) As Double
    Dim priorT As Double, priorC As Double, acceptedT As Double, acceptedC As Double, trialT As Double, trialC As Double
    Dim lower As Double, upper As Double, value As Double, expected As Double, amplitude As Variant
    Dim branch As Long, limits As Long, prior As Double, regular As Boolean, code As ESolverFailureCode
    Dim plus As Double, minus As Double, original As Double, ignoredLower As Double, ignoredUpper As Double, ignoredLimits As Long
    Const H As Double = 0.000000001
    For Each amplitude In Array(0.00055, -0.0012, 0.00008, -0.00016, 0.0014, -0.0028, 0.00025)
        If Not material.TryReadAcceptedASDStrains(1, priorT, priorC) Then Err.Raise 5, , "Нет принятой истории."
        strain(1) = CDbl(amplitude): strain(2) = -0.13 * CDbl(amplitude): strain(3) = 0.04 * CDbl(amplitude)
        strain(4) = 0.16 * CDbl(amplitude): strain(5) = 0.055 * CDbl(amplitude)
        If Not material.TryReadASDStrains(1, strain, trialT, trialC) Then Err.Raise 5, , "Нет пробной истории."
        For branch = 1 To 2
            If branch = 1 Then prior = priorT: expected = trialT Else prior = priorC: expected = trialC
            regular = material.TryReadASDBackboneCoordinate(1, strain, branch = 2, value, gradient, lower, upper, limits)
            TestRecord regular, "чтение координаты " & branch, passed, failed, report
            If Not regular Then GoTo NextBranch
            TestRecord Abs(GeomMax(prior, value) - expected) < 0.0000000000005, _
                "координата пробной истории " & branch, passed, failed, report
            TestRecord ((limits And 1) = 0 Or value >= lower) And ((limits And 2) = 0 Or value <= upper), _
                "принадлежность ветви " & branch, passed, failed, report
            original = strain(1): strain(1) = original + H
            If Not material.TryReadASDBackboneCoordinate(1, strain, branch = 2, plus, unused, _
                ignoredLower, ignoredUpper, ignoredLimits, False, False) Then Err.Raise 5, , "Правая проба."
            strain(1) = original - H
            If Not material.TryReadASDBackboneCoordinate(1, strain, branch = 2, minus, unused, _
                ignoredLower, ignoredUpper, ignoredLimits, False, False) Then Err.Raise 5, , "Левая проба."
            strain(1) = original
            TestRecord Abs((plus - minus) / (2# * H) - gradient(1)) < 0.00001, _
                "производная движущей координаты " & branch, passed, failed, report
NextBranch:
        Next branch
        If Not material.TryReadAcceptedASDStrains(1, acceptedT, acceptedC) Then Err.Raise 5, , "Проверка принятой истории."
        TestRecord acceptedT = priorT And acceptedC = priorC, "история не изменена читающей пробой", passed, failed, report
        code = response.EvaluatePoint(1, strain, stress, tangent, ctmStressOnly)
        If code <> sfcNone Then Err.Raise 5, , "Не рассчитан принимаемый отклик."
        response.AcceptTrial
    Next amplitude
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Сравнивает один и тот же пробный тензор при двух историях и после возврата к первой.
Private Sub TestResponseCacheLifecycle(ByVal folder As String, ByVal native As Boolean, ByRef passed As Long, _
        ByRef failed As Long, ByRef report As String)
    Dim flow As CCoupledASDFlow: Set flow = modTestCoupledASDMaterial.TestReadFlow(folder, "default", native)
    Dim concrete As New CCoupledConcreteResponse, response As ICoupledPointResponse
    concrete.InitializeASD 1, flow: Set response = concrete
    Dim strain(1 To 6) As Double, probe(1 To 6) As Double, baseStress(1 To 6) As Double, actualStress(1 To 6) As Double
    Dim baseTangent(1 To 6, 1 To 6) As Double, tangent(1 To 6, 1 To 6) As Double
    Dim row As Long, column As Long, exact As Boolean, changed As Boolean
    probe(1) = -0.00015: probe(2) = 0.0001: probe(3) = -0.0005
    probe(4) = 0.000085: probe(5) = -0.00035: probe(6) = 0.00025
    For row = 1 To 6: strain(row) = 0.2 * probe(row): Next row
    If response.EvaluatePoint(1, strain, actualStress, tangent, ctmStressOnly) <> sfcNone Then Err.Raise 5, , "Начальная история."
    response.AcceptTrial
    Dim snapshot As CCoupledConcreteStateSnapshot: Set snapshot = concrete.CaptureAcceptedHistory()
    If response.EvaluatePoint(1, probe, baseStress, baseTangent, ctmFull, False) <> sfcNone Then Err.Raise 5, , "Полная проба."
    If response.EvaluatePoint(1, probe, actualStress, tangent, ctmAxialGradient, False) <> sfcNone Then Err.Raise 5, , "Частичная проба."
    exact = True
    For row = 1 To 6
        exact = exact And actualStress(row) = baseStress(row)
        For column = 3 To 6
            If column <> 4 Then exact = exact And tangent(row, column) = baseTangent(row, column)
        Next column
    Next row
    TestRecord exact, flow.LawIdentifier & " axial request", passed, failed, report
    For row = 1 To 6: strain(row) = 4# * probe(row): Next row
    If response.EvaluatePoint(1, strain, actualStress, tangent, ctmStressOnly) <> sfcNone Then Err.Raise 5, , "Нагруженная история."
    response.AcceptTrial
    If response.EvaluatePoint(1, probe, actualStress, tangent, ctmFull, False) <> sfcNone Then Err.Raise 5, , "Разгрузочная проба."
    For row = 1 To 6: changed = changed Or Abs(actualStress(row) - baseStress(row)) > 0.00000001: Next row
    TestRecord changed, flow.LawIdentifier & " invalidated on accept", passed, failed, report
    concrete.RestoreAcceptedHistory snapshot
    If response.EvaluatePoint(1, probe, actualStress, tangent, ctmFull, False) <> sfcNone Then Err.Raise 5, , "Проба после восстановления."
    exact = True
    For row = 1 To 6
        exact = exact And actualStress(row) = baseStress(row)
        For column = 1 To 6: exact = exact And tangent(row, column) = baseTangent(row, column): Next column
    Next row
    TestRecord exact, flow.LawIdentifier & " exact restored response", passed, failed, report
    If response.EvaluatePoint(1, probe, baseStress, baseTangent, ctmCenteredProbe, False) <> sfcNone Then Err.Raise 5, , "Опорная центрированная проба."
    If response.EvaluatePoint(1, strain, actualStress, tangent, ctmFull, False) <> sfcNone Then Err.Raise 5, , "Читающая проба другого режима."
    If response.EvaluatePoint(1, probe, actualStress, tangent, ctmCenteredProbe, False) <> sfcNone Then Err.Raise 5, , "Повтор центрированной пробы."
    exact = True
    For row = 1 To 6
        exact = exact And actualStress(row) = baseStress(row)
        For column = 1 To 6: exact = exact And tangent(row, column) = baseTangent(row, column): Next column
    Next row
    TestRecord exact, flow.LawIdentifier & " exact centered response after another mode", passed, failed, report
    concrete.UseRefinedSpectralTangent
    If response.EvaluatePoint(1, probe, actualStress, tangent, ctmCenteredProbe, False) <> sfcNone Then Err.Raise 5, , "Центрированная проба после сброса кэша."
    exact = True
    For row = 1 To 6
        exact = exact And actualStress(row) = baseStress(row)
        For column = 1 To 6: exact = exact And tangent(row, column) = baseTangent(row, column): Next column
    Next row
    TestRecord exact, flow.LawIdentifier & " exact centered response after reset", passed, failed, report
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет ординаты, наклоны, отрицательный хвост и отсечение численным нижним уровнем.
Private Sub TestBackboneSlopes(ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    Dim x(1 To 4) As Double, n(1 To 4) As Double, e(1 To 4) As Double
    x(2) = 0.001: x(3) = 0.003: x(4) = 0.005
    n(2) = 10#: n(3) = 8#: n(4) = 2#: e(2) = 12#: e(3) = 18#: e(4) = 20#
    Dim branch As New CCoupledConcreteBackbone: branch.Initialize x, n, e, 4, 0.01
    Dim coordinate As Variant, nominal As Double, effective As Double, ns As Double, es As Double
    Dim slopeN As Double, slopeE As Double, expectedN As Double, expectedE As Double
    For Each coordinate In Array(-0.001, 0#, 0.0005, 0.002, 0.004, 0.006)
        branch.Stresses CDbl(coordinate), nominal, effective
        branch.StressesAndSlopes CDbl(coordinate), ns, es, slopeN, slopeE
        Select Case CDbl(coordinate)
            Case Is <= 0#: expectedN = 0#: expectedE = 0#
            Case Is < 0.001: expectedN = 10000#: expectedE = 12000#
            Case Is < 0.003: expectedN = -1000#: expectedE = 3000#
            Case Is < 0.005: expectedN = -3000#: expectedE = 1000#
            Case Else: expectedN = 0#: expectedE = 1000#
        End Select
        TestRecord nominal = ns And effective = es And Abs(slopeN - expectedN) < 0.000001 And _
            Abs(slopeE - expectedE) < 0.000001, "backbone ordinates and slopes " & CStr(coordinate), passed, failed, report
    Next coordinate
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Передаёт каждой пробе только её принятую историю, сверяет оболочку и сохраняет полный тензор производных.
Private Sub TestTangentHistory(ByVal folder As String, ByVal name As String, ByRef passed As Long, _
        ByRef failed As Long, ByRef report As String)
    Dim flow As CCoupledASDFlow: Set flow = modTestCoupledASDMaterial.TestReadFlow(folder, name)
    Dim source As Integer, output As Integer, line As String, row As Variant, path As String
    Dim priorStrain(1 To 6) As Double, priorEffective(1 To 6) As Double, strain(1 To 6) As Double
    Dim nominal(1 To 6) As Double, effective(1 To 6) As Double, plastic(1 To 6) As Double
    Dim tangent(1 To 6, 1 To 6) As Double, actual(1 To 6, 1 To 6) As Double, stress(1 To 6) As Double
    Dim oldT As Double, oldC As Double, newT As Double, newC As Double, dt As Double, dc As Double
    Dim analytic As Boolean, available As Long, fallback As Long, i As Long, j As Long, error As Double
    Dim concrete As CCoupledConcreteResponse, response As ICoupledPointResponse, code As ESolverFailureCode
    On Error GoTo Failed
    source = FreeFile: Open folder & "/History.csv" For Input As #source
    output = FreeFile: Open folder & "/" & name & ".Tangent.csv" For Output As #output
    Do While Not EOF(source)
        Line Input #source, line: row = Split(line, ";")
        If path <> row(0) Then
            path = row(0): oldT = 0#: oldC = 0#: Erase priorStrain: Erase priorEffective
            Set concrete = New CCoupledConcreteResponse: concrete.InitializeASD 1, flow: Set response = concrete
        End If
        For i = 1 To 6: strain(i) = Val(row(i + 1)): Next i
        If Not flow.TryStep(strain, priorStrain, priorEffective, oldT, oldC, newT, newC, _
                effective, nominal, plastic, dt, dc) Then Err.Raise 5, , "Не замкнулась контрольная история касательной."
        analytic = flow.TryTangent(strain, priorStrain, priorEffective, oldT, oldC, nominal, effective, newT, newC, tangent)
        Print #output, "STATE;" & name & ";" & path & ";" & row(1) & ";" & CStr(analytic) & TestVector(strain) & _
            TestVector(priorStrain) & TestVector(priorEffective) & ";" & Trim$(Str$(oldT)) & ";" & Trim$(Str$(oldC)) & _
            TestVector(nominal) & TestVector(effective) & ";" & Trim$(Str$(newT)) & ";" & Trim$(Str$(newC))
        If analytic Then
            available = available + 1
            For i = 1 To 6
                line = "TANGENT;" & name & ";" & path & ";" & row(1) & ";" & CStr(i)
                For j = 1 To 6: line = line & ";" & Trim$(Str$(tangent(i, j))): Next j
                Print #output, line
            Next i
        Else
            fallback = fallback + 1
        End If
        code = response.EvaluatePoint(1, strain, stress, actual, ctmStressOnly)
        If code = sfcNone Then code = response.EvaluatePoint(1, strain, stress, actual, ctmAxialGradient)
        If code = sfcNone Then code = response.EvaluatePoint(1, strain, stress, actual, ctmFull)
        If code <> sfcNone Then Err.Raise 5, , "Не рассчитана оболочка при проверке касательной."
        error = 0#
        For i = 1 To 6
            error = GeomMax(error, Abs(stress(i) - nominal(i)))
            If analytic Then
                For j = 1 To 6: error = GeomMax(error, Abs(actual(i, j) - tangent(i, j))): Next j
            End If
        Next i
        TestRecord error < 0.00000001, name & "/" & path & "/" & row(1) & " tangent cache and unchanged stress", passed, failed, report
        response.AcceptTrial
        For i = 1 To 6: priorStrain(i) = strain(i): priorEffective(i) = effective(i): Next i
        oldT = newT: oldC = newC
    Loop
    Close #source: source = 0: Close #output: output = 0
    TestRecord available >= 25 And fallback >= 10, name & " analytic and fallback coverage " & available & "/" & fallback, passed, failed, report
    Exit Sub
Failed:
    Dim number As Long, reason As String: number = Err.Number: reason = Err.Description
    On Error Resume Next
    If source <> 0 Then Close #source
    If output <> 0 Then Close #output
    On Error GoTo 0
    Err.Raise number, "modTestCoupledASDTangent.TestTangentHistory", reason
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет знаковые координаты, их градиенты, принятую историю и допустимую кратность двух других корней.
Private Sub TestPrincipalBoundary(ByVal folder As String, ByVal name As String, ByRef passed As Long, _
        ByRef failed As Long, ByRef report As String)
    On Error GoTo Failed
    Dim flow As CCoupledASDFlow: Set flow = modTestCoupledASDMaterial.TestReadFlow(folder, name)
    Dim concrete As New CCoupledConcreteResponse, response As ICoupledPointResponse
    concrete.InitializeASD 1, flow: Set response = concrete
    Dim base(1 To 6) As Double, requested(1 To 6) As Double, prior(1 To 6) As Double, oldEffective(1 To 6) As Double
    Dim zero(1 To 6) As Double, effective(1 To 6) As Double, nominal(1 To 6) As Double, plastic(1 To 6) As Double
    Dim gradient(1 To 6) As Double, actualGradient(1 To 6) As Double, unused(1 To 6) As Double, perturbed(1 To 6) As Double
    Dim tangent(1 To 6, 1 To 6) As Double, stress(1 To 6) As Double, t As Double, c As Double, dt As Double, dc As Double
    Dim value As Double, actual As Double, plus As Double, minus As Double, error As Double, i As Long, j As Long, rank As Long, epoch As Long
    Dim handle As Integer: handle = FreeFile
    Open folder & "/" & name & ".Boundary.csv" For Output As #handle
    base(1) = 0.0001: base(2) = -0.0002: base(3) = 0.00015
    base(4) = 0.00017: base(5) = -0.00013: base(6) = 0.00019
    For epoch = 0 To 1
        If epoch = 1 Then
            If Not flow.TryStep(base, zero, zero, 0#, 0#, t, c, effective, nominal, plastic, dt, dc) Then Err.Raise 5, , "Нет принятой истории знаковой координаты."
            If response.EvaluatePoint(1, base, stress, tangent, ctmStressOnly) <> sfcNone Then Err.Raise 5, , "Нет пробы принятой истории."
            response.AcceptTrial
            For i = 1 To 6: prior(i) = base(i): oldEffective(i) = effective(i): Next i
        End If
        For i = 1 To 6: requested(i) = base(i) + epoch * 0.00003 * i: Next i
        For rank = 1 To 3
            TestRecord flow.TryReadPrincipalBoundary(requested, prior, oldEffective, rank, value, gradient), _
                name & " boundary available " & epoch & "/" & rank, passed, failed, report
            Dim row As String
            row = "BOUNDARY;" & name & ";" & epoch & ";" & rank & TestVector(requested) & TestVector(prior) & _
                TestVector(oldEffective) & ";" & Trim$(Str$(value)) & TestVector(gradient)
            Print #handle, row
            error = 0#
            For i = 1 To 6
                For j = 1 To 6: perturbed(j) = requested(j): Next j
                perturbed(i) = requested(i) + 0.0000000001
                If Not flow.TryReadPrincipalBoundary(perturbed, prior, oldEffective, rank, plus, unused, False) Then Err.Raise 5, , "Нет положительной пробы границы."
                perturbed(i) = requested(i) - 0.0000000001
                If Not flow.TryReadPrincipalBoundary(perturbed, prior, oldEffective, rank, minus, unused, False) Then Err.Raise 5, , "Нет отрицательной пробы границы."
                error = GeomMax(error, Abs(gradient(i) - (plus - minus) / 0.0000000002))
            Next i
            TestRecord error < 0.01, name & " boundary finite difference " & epoch & "/" & rank, passed, failed, report
            If Not concrete.TryReadPrincipalBoundary(1, requested, rank, actual, actualGradient) Then Err.Raise 5, , "Нет координаты через оболочку."
            error = Abs(value - actual)
            For i = 1 To 6: error = GeomMax(error, Abs(gradient(i) - actualGradient(i))): Next i
            TestRecord error < 0.000000001, name & " boundary committed history " & epoch & "/" & rank, passed, failed, report
        Next rank
    Next epoch
    Close #handle: handle = 0
    Erase requested
    requested(1) = (3# - flow.Poisson) / flow.Modulus
    requested(2) = (1# - 3# * flow.Poisson) / flow.Modulus
    requested(3) = -4# * flow.Poisson / flow.Modulus
    TestRecord flow.TryReadPrincipalBoundary(requested, zero, zero, 3, value, gradient) And Abs(value) < 0.000000000001, _
        name & " zero principal has boundary gradient", passed, failed, report
    requested(1) = 3# / flow.Modulus: requested(2) = -3# * flow.Poisson / flow.Modulus: requested(3) = requested(2)
    TestRecord flow.TryReadPrincipalBoundary(requested, zero, zero, 1, value, gradient), _
        name & " repeated other roots permit simple principal", passed, failed, report
    TestRecord Not flow.TryReadPrincipalBoundary(requested, zero, zero, 3, value, gradient), _
        name & " repeated selected root rejects gradient", passed, failed, report
    TestRecord Not flow.TryReadPrincipalBoundary(requested, zero, zero, 0, value, gradient), _
        name & " invalid principal rejected", passed, failed, report
    Exit Sub
Failed:
    Dim number As Long, reason As String: number = Err.Number: reason = Err.Description
    On Error Resume Next
    If handle <> 0 Then Close #handle
    On Error GoTo 0
    Err.Raise number, "modTestCoupledASDTangent.TestPrincipalBoundary", reason
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Выводит инженерный вектор с инвариантным десятичным разделителем без потери текущей точности Str$.
Private Function TestVector(ByRef values() As Double) As String
    Dim i As Long
    For i = 1 To 6: TestVector = TestVector & ";" & Trim$(Str$(values(i))): Next i
End Function

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Добавляет именованный результат без изменения ожидаемых допусков.
Private Sub TestRecord(ByVal ok As Boolean, ByVal name As String, ByRef passed As Long, ByRef failed As Long, ByRef report As String)
    If ok Then passed = passed + 1 Else failed = failed + 1
    report = report & IIf(ok, "PASS ", "FAIL ") & name & vbCrLf
End Sub
