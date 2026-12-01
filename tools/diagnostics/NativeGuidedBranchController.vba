' В полном режиме отделяем плечо уже проверенного пика на величину действующей погрешности нагрузки.
' В первом пике применяется пользовательский процент. В полном режиме эта настройка не читается.
Private Function SpatialVerificationShoulder(ByVal peak As Double, ByVal peakError As Double, _
        ByVal following As Double, ByVal followingError As Double) As Boolean
    If mSearchAccuracy.StopAfterFirstPeak Then
        SpatialVerificationShoulder = mSearchAccuracy.HasRequiredPeakDrop(peak, peakError, following, followingError)
    Else
        SpatialVerificationShoulder = peak - peakError - following - followingError >= mSearchAccuracy.PeakTolerance(peak)
    End If
End Function

' Продолжает фактически принятый уточнённый хвост; промежуточные поправки не поступают в trace или материал.
Private Function FollowVerifiedSpatialTail(ByVal fields As Collection, ByVal trace As CCoupledLoadTrace) As Boolean
    On Error GoTo Interrupted
    Dim a() As Double, b() As Double, x() As Double, row() As Double, move() As Double, seed() As Double, zero() As Double
    Dim force() As Double, fa As Double, fb As Double, fraction As Double, lambda As Double, seedFactor As Double
    Dim i As Long, stepSize As Double, incoming As Double, ds As Double, value As Double, target As Double
    Dim actualAdvance As Double, reference As Double, distance As Double, tensorSpacing As Double
    Dim solved As Boolean, oriented As Boolean, log As String, use As Double, steel As Double, critical As Long, kind As Long
    Dim highField() As Double, lowField() As Double, haveHigh As Boolean, haveLow As Boolean
    Dim highStep As Double, lowStep As Double, highLambda As Double, lowLambda As Double, highUse As Double, lowUse As Double
    Dim highUncertainty As Double, lowUncertainty As Double, q As Double
    Dim previousUse As Double, previousKind As Long, previousPoint As Long, previousStation As Long, station As Long
    Dim highKind As Long, highPoint As Long, highStation As Long, lowKind As Long, lowPoint As Long, lowStation As Long
    Set mCurrentFields = fields: Set mTrace = trace: Set mLimitTrace = Nothing
    a = fields(fields.Count - 1): b = fields(fields.Count)
    trace.ReadPoint fields.Count - 1, fraction, fa: trace.ReadPoint fields.Count, fraction, fb
    ReDim zero(1 To UBound(b))
    incoming = mSolver.SpatialFieldDistance(a, b): stepSize = incoming
    mProbeDetails = "Начало продолжения от подтверждённого пика, длина истории " & fields.Count
    mLocalPeak = mVerifiedPeak.Lambda: mLocalPeakAccuracy = mVerifiedPeakAccuracy
    mPeakVerificationDetails = mPeakVerificationDetails & " | starting full spatial tail after " & mSolver.GuidedWallElapsed & " s, H=" & fields.Count & ", lambda=" & fb
    NotifyProgress
    Do While Not mSolver.WallTimeExpired And mProbeCount + 1 < mProbeBudget
        move = b
        For i = 1 To UBound(b): move(i) = b(i) - a(i): Next i
        If Not mSolver.SelectSpatialDirectionControl(a, b, move, row, value, tensorSpacing) Then Exit Do
        ds = stepSize: target = value + ds: seed = b
        If haveHigh Then
            If Not haveLow Then lowField = b: lowLambda = fb: lowStep = 0#
            q = (ds - lowStep) / (highStep - lowStep)
            For i = 1 To UBound(b): seed(i) = lowField(i) + q * (highField(i) - lowField(i)): Next i
            seedFactor = lowLambda + q * (highLambda - lowLambda)
        Else
            q = ds / tensorSpacing
            For i = 1 To UBound(b): seed(i) = b(i) + q * move(i): Next i
            seedFactor = fb + q * (fb - fa)
        End If
        mProbeCount = mProbeCount + 1: log = vbNullString
        mProbeDetails = "Проверка следующего состояния от H=" & fields.Count & ", lambda=" & fb & ", шаг=" & ds
        Dim ordinaryCalls As Long, usedGuide As Boolean
        solved = mSolver.TryGuidedSpatialPoint(mOffset, mDirection, row, target, fb, seed, seedFactor, lambda, log, ordinaryCalls, usedGuide)
        oriented = False
        If solved Then
            mSolver.copyTrial x, force
            oriented = mSolver.SpatialIncrementAdvances(a, b, x, actualAdvance, reference)
            distance = mSolver.SpatialFieldDistance(b, x)
            oriented = oriented And distance <= 3# * GeomMin(actualAdvance, ds)
        End If
        mProbeDetails = "Число принятых полей " & fields.Count & "; проба " & mProbeCount & "; шаг " & ds & "; lambda " & lambda & "; " & log
        If Not (solved And oriented) Then
            mSolver.DiscardStep
            If haveHigh Then Exit Do
            stepSize = ds * 0.5
            If stepSize < tensorSpacing / 64# Then Exit Do
        Else
            If lambda <= 0# Or lambda > mMaximumLambda Then mSolver.DiscardStep: Exit Do
            mSolver.TestSpatialMaterialUtilization use, steel, critical, kind
            use = GeomMax(use, steel)
            station = mSolver.GuidedMaterialStation
            If haveHigh Or use > 1# Then
                Dim uncertainty As Double
                If Not mSolver.TrialLambdaUncertainty(0.000001, 0#, uncertainty) Then mSolver.DiscardStep: Exit Do
                If use > 1# Then
                    haveHigh = True: highField = x: highLambda = lambda: highUse = use: highStep = ds: highUncertainty = uncertainty
                    highKind = kind: highPoint = critical: highStation = station
                Else
                    haveLow = True: lowField = x: lowLambda = lambda: lowUse = use: lowStep = ds: lowUncertainty = uncertainty
                    lowKind = kind: lowPoint = critical: lowStation = station
                End If
                mSolver.DiscardStep
                If haveLow Then
                    Dim tolerance As Double: tolerance = mSearchAccuracy.MaterialTolerance(lowLambda, highLambda, False, mDesignHistoryIndex > 0)
                    If mSearchAccuracy.IsMaterialStrainLocalized(lowUse) And Abs(highLambda - lowLambda) + lowUncertainty + highUncertainty <= tolerance And _
                            lowKind = highKind And lowPoint = highPoint And lowPoint > 0 And lowStation = highStation Then
                        Dim upper As Double: upper = GeomMax(lowLambda + lowUncertainty, highLambda + highUncertainty)
                        mMaterialEventPoint = lowPoint: mMaterialEventKind = lowKind
                        mMaterialEventDetails = CoupledPhysicalLimitText(mSolver.GuidedMaterialLabel(lowPoint, mMaterialEventKind) & ", точка " & lowPoint & ", станция " & lowStation & ", lambda " & lowLambda & _
                            " / " & highLambda & ", координата " & value + lowStep & ", использование " & lowUse & " / " & highUse, mMaterialEventKind)
                        mPeakVerificationDetails = mPeakVerificationDetails & " | Локализован материальный предел: отношение " & lowUse & " / " & highUse & _
                            "; lambda " & lowLambda & " / " & highLambda & "; неопределённости " & lowUncertainty & " / " & highUncertainty
                        FollowVerifiedSpatialTail = CompleteVerifiedPeak(fields, fields.Count, upper)
                        If FollowVerifiedSpatialTail Then mMeta.resultComment = mMeta.resultComment & " " & mMaterialEventDetails
                        Exit Function
                    End If
                    q = GeomMax(0.15, GeomMin(0.85, (0.998 - lowUse) / (highUse - lowUse)))
                    stepSize = lowStep + q * (highStep - lowStep)
                Else
                    stepSize = highStep * 0.5
                End If
            Else
                Dim previousPointState As TBranchPoint, currentPointState As TBranchPoint, estimate As Double
                Dim nearLimit As Boolean: nearLimit = False
                If critical > 0 And critical = previousPoint And kind = previousKind And station = previousStation And mSearchAccuracy.IsMaterialStrainLocalized(use) Then
                    previousPointState.Lambda = fb: currentPointState.Lambda = lambda
                    If Not mSolver.TrialLambdaUncertainty(0.000001, 0#, currentPointState.uncertainty) Then
                        mSolver.DiscardStep: mProbeDetails = "Не получена оценка неопределённости возле материального ограничения.": Exit Do
                    End If
                    nearLimit = TryEstimateMaterialProximity(previousPointState, currentPointState, previousUse, use, estimate)
                End If
                mSolver.AcceptStep: fields.Add x: trace.Add 1#, lambda: mCurrentResultants = force
                mBestLambda = GeomMax(mBestLambda, lambda)
                If lambda > mVerifiedPeak.Lambda + mVerifiedPeakAccuracy Then mProbeDetails = "Поздний подъём превысил подтверждённый максимум. " & mProbeDetails: Exit Do
                If nearLimit And lambda + estimate < mBestLambda And (mDesignHistoryIndex > 0 Or Abs(lambda - 1#) > estimate) Then
                    mMaterialEventPoint = critical: mMaterialEventKind = kind
                    mMaterialEventDetails = CoupledPhysicalLimitText(mSolver.GuidedMaterialLabel(critical, mMaterialEventKind) & ", точка " & critical & ", станция " & station & ", lambda " & lambda & _
                        ", координата " & target & ", использование " & use & ", оценка " & estimate, mMaterialEventKind)
                    FollowVerifiedSpatialTail = CompleteVerifiedPeak(fields, fields.Count, lambda + estimate)
                    If FollowVerifiedSpatialTail Then mMaterialProximityReached = True: mMeta.resultComment = mMeta.resultComment & " " & mMaterialEventDetails
                    Exit Function
                End If
                previousUse = use: previousPoint = critical: previousKind = kind: previousStation = station
                a = b: b = x: fa = fb: fb = lambda
                q = 1#
                If Not usedGuide And ordinaryCalls <= 30 And actualAdvance > 0.8 * distance Then q = 1.35
                stepSize = GeomMin(GeomMax(incoming, 0.25 * mSolver.SpatialFieldDistance(zero, b)), distance * q)
                NotifyProgress
            End If
        End If
    Loop
    mPeakVerificationDetails = mPeakVerificationDetails & " | Незавершённое продолжение, допустимых полей " & fields.Count & "; lambda=" & fb & "; " & mProbeDetails
    Exit Function
Interrupted:
    Dim errorCode As Long, errorMessage As String: errorCode = Err.Number: errorMessage = Err.Description
    On Error GoTo 0
    If Not mSolver.WallTimeExpired Then Err.Raise errorCode, "FollowVerifiedSpatialTail", errorMessage
    mProbeDetails = mProbeDetails & ". Таймер полного поиска истёк. " & log
    mPeakVerificationDetails = mPeakVerificationDetails & " | " & mProbeDetails
End Function
