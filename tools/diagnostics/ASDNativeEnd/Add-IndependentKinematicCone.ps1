# ДЛЯ ТЕСТОВ. Разводит координату сжатия и геометрический конус продвижения.
param(
    [Parameter(Mandatory)][string]$Continuation,
    [Parameter(Mandatory)][string]$Newton,
    [Parameter(Mandatory)][string]$Window,
    [switch]$UsePhysicalStepScale,
    [switch]$UseRecentPhysicalWidth
)

function Edit-Once([string]$Code, [string]$Before, [string]$After) {
    $Before = $Before.Replace("`r`n", "`n")
    if ([regex]::Matches($Code, [regex]::Escape($Before)).Count -ne 1) {
        throw "Недоступна точка независимого геометрического конуса: $Before"
    }
    return $Code.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Continuation = $Continuation.Replace("`r`n", "`n")
$Newton = $Newton.Replace("`r`n", "`n")
$Window = $Window.Replace("`r`n", "`n")

$site = '    If alignment < 0.5 Then'
$Newton = Edit-Once $Newton $site '    If alignment < 0.5 And Not mTestPureKinematicPhase Then'
$site = 'Private mTestCompressionMetric As CCoupledLinearSystem'
$Newton = Edit-Once $Newton $site @'
Private mTestCompressionMetric As CCoupledLinearSystem
Private mTestPureKinematicPhase As Boolean, mTestWindowRadius As Double, mTestConeNormal() As Double
'@
$site = '    Set mTestCompressionMetric = Nothing'
$Newton = Edit-Once $Newton $site @'
    Set mTestCompressionMetric = Nothing
    mTestPureKinematicPhase = False: mTestWindowRadius = 0#: Erase mTestConeNormal
'@
$site = '        ByRef advance As Double, ByRef length As Double, ByRef dual() As Double) As Boolean' + "`n" +
    '    If Not mHybridActive Or WallTimeExpired Then Exit Function'
$Newton = Edit-Once $Newton $site @'
        ByRef advance As Double, ByRef length As Double, ByRef dual() As Double, _
        Optional ByRef coneAdvance As Double = 0#) As Boolean
    If Not mHybridActive Or WallTimeExpired Then Exit Function
'@
$site = '    length = Sqr(GeomMax(0#, ArcPhysicalSquare(motion, dual, True)))' + "`n" +
    '    TryReadPhaseWindowMotion = True'
$Newton = Edit-Once $Newton $site @'
    length = Sqr(GeomMax(0#, ArcPhysicalSquare(motion, dual, True)))
    coneAdvance = advance
    If mTestPureKinematicPhase Then
        coneAdvance = 0#
        For i = 1 To mGaugeStart - 1: coneAdvance = coneAdvance + mTestConeNormal(i) * motion(i): Next i
    End If
    TryReadPhaseWindowMotion = True
'@
$Newton += @'

' Фазу и независимый конус задаёт только диагностическая проба.
Friend Sub TestSetKinematicCone(ByRef normal() As Double, ByVal radius As Double)
    mTestPureKinematicPhase = (radius > 0#): mTestWindowRadius = radius
    If mTestPureKinematicPhase Then mTestConeNormal = normal Else Erase mTestConeNormal
End Sub

Friend Function TestReadKinematicCone(ByRef normal() As Double, ByRef radius As Double) As Boolean
    If Not mTestPureKinematicPhase Then Exit Function
    normal = mTestConeNormal: radius = mTestWindowRadius
    TestReadKinematicCone = True
End Function
'@
if ($UsePhysicalStepScale) {
    $site = '    mMinimaxBasis.CopyFieldLoadProjection strainStep, right'
    $Newton = Edit-Once $Newton $site @'
    Dim testBasisStep As Double: testBasisStep = strainStep
    If mTestPureKinematicPhase And Not windowCorrector Is Nothing Then
        testBasisStep = mTestWindowRadius / 2.5
    End If
    mMinimaxBasis.CopyFieldLoadProjection testBasisStep, right
'@
    $site = '        seedCoordinates(j) = value / (strainStep * strainStep)'
    $Newton = Edit-Once $Newton $site '        seedCoordinates(j) = value / (testBasisStep * testBasisStep)'
}

$site = 'Private mPureLoadCoordinate As Boolean'
$Window = Edit-Once $Window $site @'
Private mPureLoadCoordinate As Boolean
Private mTestConeForward() As Double, mTestPhysicalRadius As Double, mTestSeparateCone As Boolean
'@
$site = '    mOwner.CopyPhaseWindowProjection right, mPhysical, mForward'
$Window = Edit-Once $Window $site @'
    mOwner.CopyPhaseWindowProjection right, mPhysical, mForward
    Dim testNormal() As Double, testColumn As Long, testDegree As Long
    mTestSeparateCone = mOwner.TestReadKinematicCone(testNormal, mTestPhysicalRadius)
    If mTestSeparateCone Then
        ReDim mTestConeForward(1 To UBound(mForward))
        For testColumn = 1 To UBound(mForward)
            For testDegree = 1 To UBound(mPhysical, 1)
                mTestConeForward(testColumn) = mTestConeForward(testColumn) + testNormal(testDegree) * mPhysical(testDegree, testColumn)
            Next testDegree
        Next testColumn
    End If
'@
$site = '    Dim advance As Double, length As Double, dual() As Double, roundoff As Double' + "`n" +
    '    If Not ReadMotion(coordinates, advance, length, dual) Then Exit Function'
$Window = Edit-Once $Window $site @'
    Dim advance As Double, length As Double, dual() As Double, roundoff As Double, coneAdvance As Double
    If Not ReadMotion(coordinates, advance, length, dual, coneAdvance) Then Exit Function
    If mTestSeparateCone And length > mTestPhysicalRadius Then Exit Function
'@
$Window = Edit-Once $Window '        length > 0# And advance + roundoff >= 0.5 * length)' @'
        length > 0# And coneAdvance + roundoff >= 0.5 * length)
'@
$site = '    If Not mOwner.ReadProjectedEquilibriumBounds(full, 2# * mMaximum, tolerance) Then Exit Function'
$Window = Edit-Once $Window $site @'
    Dim radius As Double: radius = 2# * mMaximum
    If mTestSeparateCone Then radius = mTestPhysicalRadius
    If Not mOwner.ReadProjectedEquilibriumBounds(full, radius, tolerance) Then Exit Function
'@
$site = '    Dim advance As Double, length As Double, dual() As Double, cone() As Double' + "`n" +
    '    If Not ReadMotion(coordinates, advance, length, dual) Or length <= 0# Then Exit Function'
$Window = Edit-Once $Window $site @'
    Dim advance As Double, length As Double, dual() As Double, cone() As Double, coneAdvance As Double
    If Not ReadMotion(coordinates, advance, length, dual, coneAdvance) Or length <= 0# Then Exit Function
'@
$Window = Edit-Once $Window '    AppendPlane cone, widths, advance - 0.5 * length, planes, bounds, count' @'
    AppendPlane cone, widths, coneAdvance - 0.5 * length, planes, bounds, count
'@
$site = '    Dim advance As Double, length As Double, dual() As Double' + "`n" +
    '    If Not ReadMotion(coordinates, advance, length, dual) Then Exit Function' + "`n" +
    '    excess = 0.5 * length - advance'
$Window = Edit-Once $Window $site @'
    Dim advance As Double, length As Double, dual() As Double, coneAdvance As Double
    If Not ReadMotion(coordinates, advance, length, dual, coneAdvance) Then Exit Function
    excess = 0.5 * length - coneAdvance
'@
$site = 'Private Function ReadMotion(ByRef coordinates() As Double, ByRef advance As Double, ByRef length As Double, _' + "`n" +
    '        ByRef dual() As Double) As Boolean'
$Window = Edit-Once $Window $site @'
Private Function ReadMotion(ByRef coordinates() As Double, ByRef advance As Double, ByRef length As Double, _
        ByRef dual() As Double, Optional ByRef coneAdvance As Double = 0#) As Boolean
'@
$Window = Edit-Once $Window '    ReadMotion = mOwner.TryReadPhaseWindowMotion(mEquations, coordinates, advance, length, dual)' @'
    ReadMotion = mOwner.TryReadPhaseWindowMotion(mEquations, coordinates, advance, length, dual, coneAdvance)
'@
$Window = Edit-Once $Window '        cone(j) = 0.5 * rate / length - mForward(j)' @'
        If mTestSeparateCone Then
            cone(j) = 0.5 * rate / length - mTestConeForward(j)
        Else
            cone(j) = 0.5 * rate / length - mForward(j)
        End If
'@

$site = '    If Not mSolver.TestKinematicCompressionPhase(anchor, motion, recent, length, phase, alignment) Then Exit Function'
$Continuation = Edit-Once $Continuation $site @'
    Dim phaseReady As Boolean, physicalWidth As Double, radius As Double, recentOrigin As Double
    physicalWidth = 0.5 * GeomMin(requested, length): radius = 2.5 * physicalWidth: recentOrigin = origin
    mSolver.TestSetKinematicCone recent, radius
    phaseReady = mSolver.TestKinematicCompressionPhase(anchor, motion, recent, length, phase, alignment)
    If Not phaseReady Then mSolver.TestSetKinematicCone recent, 0#: Exit Function
'@
if ($UseRecentPhysicalWidth) {
    $site = '    physicalWidth = 0.5 * GeomMin(requested, length): radius = 2.5 * physicalWidth: recentOrigin = origin'
    $Continuation = Edit-Once $Continuation $site @'
    ' Пробуем ширину по недавнему физическому движению. Конус и проверка равновесия остаются обязательными.
    physicalWidth = GeomMin(requested, 1.3 * GeomMax(length, MedianStep(SHORT_WINDOW)))
    radius = 2.5 * physicalWidth: recentOrigin = origin
'@
}
$site = '    width = alignment * GeomMin(requested, length)' + "`n" + '    If width <= 0# Then Exit Function'
$Continuation = Edit-Once $Continuation $site @'
    width = 0.5 * alignment * physicalWidth
    If width <= 0# Then mSolver.TestSetKinematicCone recent, 0#: Exit Function
'@
$site = '    For i = 1 To UBound(field): field(i) = anchor(i) + (width / spacing) * motion(i): Next i' + "`n" +
    '    rate = WindowLoadRate(index - 1)' + "`n" +
    '    guess = GeomMax(factor * 0.1, factor + width / alignment * rate)'
$Continuation = Edit-Once $Continuation $site @'
    For i = 1 To UBound(field): field(i) = anchor(i) + (2# * width / spacing) * motion(i): Next i
    rate = WindowLoadRate(index - 1)
    guess = GeomMax(factor * 0.1, factor + physicalWidth * rate)
'@
$site = '    ready = SolveWindowTrial(wcDirect, phase, target, width, guess, factor, reached, field, WINDOW_DIRECT_CALLS, _' + "`n" +
    '        False, arcCalls, arcNorm)'
$Continuation = Edit-Once $Continuation $site @'
    Dim control As New CCoupledFieldPhaseControl, corrector As New CCoupledWindowCorrector
    control.Initialize phase, target
    corrector.Configure 2#, True, False, False
    ready = mSolver.TryGuidedEquilibrium(mOffset, mDirection, phase, target, guess, reached, field, width, _
        mAbsolute, mRelative, (WINDOW_DIRECT_CALLS + 4) \ 5, constraint:=control, refinedControl:=True, _
        acceptedFieldRadius:=radius / 2#, acceptedLambda:=factor, maximumFieldCalls:=WINDOW_DIRECT_CALLS, _
        rectangularFieldCorrection:=True, windowCorrector:=corrector)
    arcCalls = corrector.Evaluations: arcNorm = corrector.InitialNorm
    mSolver.TestSetKinematicCone recent, 0#
'@
$Continuation = Edit-Once $Continuation '        oriented = (physicalAdvance >= 0.5 * moved And moved <= 2.5 * width / alignment)' @'
        Dim use As Double, point As Long, kind As ECoupledPhysicalLimitKind
        use = mSolver.GoverningMaterialUse(False, point, kind)
        oriented = (physicalAdvance >= 0.5 * moved And moved <= radius And Not mPolicy.IsMaterialStrainLocalized(use))
'@
$site = '        ready = AcceptWindowTrial(previous, anchor, phase, origin, target, width, spacing, factor, _' + "`n" +
    '            field, reached, wcDirect, revision, moved, forward)'
$Continuation = Edit-Once $Continuation $site @'
        ' Оконный корректор уже проверил скалярную фазу. Приёмка сохраняет геометрический конус.
        ready = AcceptWindowTrial(previous, anchor, recent, recentOrigin, recentOrigin + physicalAdvance, _
            physicalAdvance, length, factor, field, reached, wcDirect, revision, moved, forward)
'@
return @{ Continuation = $Continuation; Newton = $Newton; Window = $Window }
