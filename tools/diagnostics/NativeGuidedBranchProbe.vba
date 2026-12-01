    Dim started As Double, budget As New CCoupledWallBudget
    started = Timer: budget.Initialize 240#: solver.SetWallBudget budget
    Dim revision As Long, log As String, factor As Double, fieldOut() As Double, actual() As Double
    Dim solved As Boolean, oriented As Boolean, distance As Double, advance As Double, spacing As Double
    Dim material As Double, steel As Double, crit As Long, kind As Long, sequence As Long, reference As Double
    Dim strict As Boolean, seedFactor As Double, prevFactor As Double, acceptedFactor As Double
    Dim row() As Double, move() As Double, coordinateNow As Double, normFromZero As Double
    Dim initialStep As Double, target As Double, stepSize As Double, firstOnly As Boolean, useGuideOnly As Boolean
    Dim weakState As Variant, rawM() As Double, rawR() As Double, packedHistory() As Double
    Dim verifiedRow() As Double, verifiedState() As Double, infoRaw As Variant, i As Long
    Dim elapsed As Double, acceptedCount As Long, zeroField() As Double
    Dim haveHigh As Boolean, highX() As Double, highLambda As Double, highStep As Double, highUse As Double
    Dim haveLow As Boolean, lowX() As Double, lowLambda As Double, lowStep As Double, lowUse As Double, ratio As Double
    Dim materialConfirmed As Boolean, stopReason As String, maxFactor As Double, usage As Double
    firstOnly = Len(Dir$(folder & "\Input\Single.flag")) > 0
    useGuideOnly = Len(Dir$(folder & "\Input\ForceGuide.flag")) > 0
    prevFactor = factors(count - 1): acceptedFactor = factors(count)
    For i = 1 To count: maxFactor = GeomMax(maxFactor, factors(i)): Next i
    ReDim zeroField(1 To UBound(current))
    initialStep = solver.SpatialFieldDistance(previous, current): stepSize = initialStep
    Do
        If solver.WallTimeExpired Then stopReason = "time": Exit Do
        sequence = sequence + 1
        move = current
        For i = 1 To UBound(move): move(i) = current(i) - previous(i): Next i
        If Not solver.SelectSpatialDirectionControl(previous, current, move, row, coordinateNow, spacing) Then stopReason = "projection": Exit Do
        If firstOnly Then
            row = projection: stepSize = requested: target = task(1): seedFactor = task(2)
        Else
            target = coordinateNow + stepSize
            If haveHigh Then
                If Not haveLow Then lowStep = 0#: lowX = current: lowLambda = acceptedFactor
                ratio = (stepSize - lowStep) / (highStep - lowStep)
                For i = 1 To UBound(seed): seed(i) = lowX(i) + ratio * (highX(i) - lowX(i)): Next i
                seedFactor = lowLambda + ratio * (highLambda - lowLambda)
            Else
                For i = 1 To UBound(seed): seed(i) = current(i) + stepSize / spacing * move(i): Next i
                seedFactor = acceptedFactor + stepSize / spacing * (acceptedFactor - prevFactor)
            End If
        End If
        log = vbNullString: revision = solver.acceptedRevision
        Dim ordinaryCalls As Long, usedGuide As Boolean
        solved = solver.TryGuidedSpatialPoint(offset, direction, row, target, acceptedFactor, seed, seedFactor, factor, log, ordinaryCalls, usedGuide, useGuideOnly)
        If solver.acceptedRevision <> revision Then Err.Raise 5, , "Commit in trial."
        oriented = False: strict = False: material = 0#: steel = 0#: distance = 0#: advance = 0#
        If solved Then
            solver.copyTrial fieldOut, actual
            solver.TestSpatialMaterialUtilization material, steel, crit, kind
            oriented = solver.SpatialIncrementAdvances(previous, current, fieldOut, advance, reference)
            distance = solver.SpatialFieldDistance(current, fieldOut)
            oriented = oriented And advance > 0# And distance <= 3# * GeomMin(stepSize, advance)
            Dim physicalInfo As Variant, lastMatrix() As Double, checkResidual() As Double, checkPrefix() As Double
            solver.TestCopyControlledLinearization 0.000001, 0#, physicalInfo, verifiedRow, verifiedState, lastMatrix, checkResidual, checkPrefix
            strict = True
            Dim file As Integer: file = FreeFile
            Open folder & "\Native\Field" & Format$(sequence, "000") & ".bin" For Binary Access Write As #file
            magic = "NDMGUIDEPOINT001": Put #file, , magic
            TestWriteVector file, Array(factor, target, stepSize, spacing, distance, advance, material, steel, crit, kind, revision, acceptedCount, TestElapsedSeconds(started))
            TestWriteVector file, fieldOut: TestWriteVector file, actual: TestWriteVector file, row: TestWriteVector file, checkResidual: TestWriteVector file, seed
            Close #file
        End If
        Dim logFile As Integer: logFile = FreeFile
        Open folder & "\Native\Guided.log" For Append As #logFile
        Print #logFile, "probe=" & sequence & " revision=" & revision & " accepted=" & acceptedCount & " ds=" & stepSize & " lambda=" & factor & _
            " strict=" & strict & " oriented=" & oriented & " material=" & material & " steel=" & steel & " elapsed=" & TestElapsedSeconds(started) & log
        Close #logFile
        If firstOnly Then stopReason = "single": Exit Do
        If Not (solved And oriented) Then
            solver.DiscardStep
            If haveHigh Then stopReason = "material_localization_unsolved": Exit Do
            stepSize = 0.5 * stepSize
            If stepSize < spacing / 64# Then stopReason = "minimum_step": Exit Do
        ElseIf factor <= 0# Then
            stopReason = "nonpositive_lambda": Exit Do
        Else
            usage = GeomMax(material, steel)
            If usage > 1# Or haveHigh Then
                If usage > 1# Then
                    haveHigh = True: highX = fieldOut: highStep = stepSize: highLambda = factor: highUse = usage
                Else
                    haveLow = True: lowX = fieldOut: lowStep = stepSize: lowLambda = factor: lowUse = usage
                End If
                solver.DiscardStep
                If haveLow And lowUse >= 0.99 And Abs(highLambda - lowLambda) <= GeomMin(0.1, 0.02 * lowLambda) Then
                    materialConfirmed = True: stopReason = "localized_material": Exit Do
                End If
                If haveLow Then
                    ratio = GeomMax(0.15, GeomMin(0.85, (0.998 - lowUse) / (highUse - lowUse)))
                    stepSize = lowStep + ratio * (highStep - lowStep)
                Else
                    stepSize = 0.5 * highStep
                End If
            Else
                solver.AcceptStep: acceptedCount = acceptedCount + 1
                previous = current: current = fieldOut: prevFactor = acceptedFactor: acceptedFactor = factor
                maxFactor = GeomMax(maxFactor, factor)
                normFromZero = solver.SpatialFieldDistance(zeroField, current)
                ratio = 1#
                If Not usedGuide And ordinaryCalls <= 30 And advance > 0.8 * distance Then ratio = 1.35
                stepSize = GeomMin(GeomMax(initialStep, 0.25 * normFromZero), ratio * distance)
            End If
        End If
    Loop
    solver.DiscardStep
    TestSaveFrozenText folder & "\Native\GuidedSummary.txt", "stop=" & stopReason & "; accepted=" & acceptedCount & "; last=" & acceptedFactor & _
        "; max=" & maxFactor & "; material_event=" & materialConfirmed & "; low_lambda=" & lowLambda & "; high_lambda=" & highLambda & "; seconds=" & TestElapsedSeconds(started)
    TestRunNativeGuided = "TOTAL_NATIVE_GUIDED: passed=1; failed=0": Exit Function
Failed:
    Dim why As String: why = CStr(Err.Number) & ": " & Err.Description
    On Error Resume Next
    If handle > 0 Then Close #handle
    TestSaveFrozenText folder & "\Native\GuidedError.txt", why & " sequence=" & sequence & " accepted=" & acceptedCount & " stage=" & log
    TestRunNativeGuided = "RUNTIME ERROR: " & why
End Function
