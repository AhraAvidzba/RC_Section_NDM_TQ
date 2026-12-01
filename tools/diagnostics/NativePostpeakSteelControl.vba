' Выбирает стальную точку с наибольшим принятым использованием её собственного предела.
' Рост проверяется на двух последовательных приращениях. Проекция нормируется на длину последней секущей поля.
Friend Function SelectPostpeakSteelControl(ByVal fields As Collection, ByVal tensorSpacing As Double, _
        ByRef row() As Double, ByRef coordinate As Double, ByRef bar As Long, ByRef station As Long, _
        Optional ByRef utilization As Double, Optional ByRef utilizationChange As Double) As Boolean
    If fields.Count < 3 Or tensorSpacing <= 0# Or Not mUseSpatialHistory Then Exit Function
    Dim response As CCoupledReinforcedResponse, side As Long, selected As Long, chosenSide As Long, highest As Double
    For side = -1 To 1
        Select Case side
            Case -1: Set response = mMinusResponse
            Case 0: Set response = mResponse
            Case 1: Set response = mPlusResponse
        End Select
        If response.AcceptedSteelUtilization > highest Then
            highest = response.AcceptedSteelUtilization: selected = response.AcceptedSteelCriticalPoint: chosenSide = side
        End If
    Next side
    If selected = 0 Then Exit Function
    Dim previous() As Double, older() As Double, raw() As Double, i As Long
    Dim strain As Double, change As Double, preceding As Double, rowFactor As Double
    previous = fields(fields.Count - 1): older = fields(fields.Count - 2)
    mSection.CopySteelStrainProjection selected, raw, chosenSide * SPATIAL_HALF_STEP
    For i = 1 To UBound(raw)
        strain = strain + raw(i) * mAccepted(i)
        change = change + raw(i) * (mAccepted(i) - previous(i))
        preceding = preceding + raw(i) * (previous(i) - older(i))
    Next i
    If strain * change <= 0# Or strain * preceding <= 0# Then Exit Function
    If Abs(change) <= 0.00000001 * GeomMax(Abs(strain), Abs(preceding)) Then Exit Function
    rowFactor = tensorSpacing / change
    For i = 1 To UBound(raw): raw(i) = rowFactor * raw(i): Next i
    row = raw: coordinate = rowFactor * strain: bar = selected: station = chosenSide
    utilization = highest: utilizationChange = highest * change / strain
    SelectPostpeakSteelControl = True
End Function
