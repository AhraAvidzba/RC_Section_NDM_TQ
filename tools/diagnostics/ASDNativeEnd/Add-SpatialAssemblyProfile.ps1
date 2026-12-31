# ДЛЯ ТЕСТОВ. Отдельно измеряет материал и накопление уравнений при читающих пробах ASD.
param([Parameter(Mandatory)][string]$Source)

$Source = $Source.Replace("`r`n", "`n")

function Insert-Profile([string]$InputCode, [string]$Marker, [string]$Insertion, [switch]$Before) {
    $index = $InputCode.IndexOf($Marker, [StringComparison]::Ordinal)
    if ($index -lt 0 -or $InputCode.IndexOf($Marker, $index + $Marker.Length, [StringComparison]::Ordinal) -ge 0) {
        throw "Неоднозначная точка профиля сборки: $Marker"
    }
    $Insertion = $Insertion.Replace("`r`n", "`n")
    if ($Before) { return $InputCode.Insert($index, $Insertion + "`n") }
    return $InputCode.Insert($index + $Marker.Length, "`n" + $Insertion)
}

$Source = Insert-Profile $Source 'Private mTestForceHits As Long, mTestForceReads As Long' @'
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef tick As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef frequency As Currency) As Long
Private mTestAssemblyFrequency As Currency
Private mTestAssemblyCalls(1 To 2) As Long, mTestAssemblyPoints(1 To 2) As Long, mTestAssemblyFailures(1 To 2) As Long
Private mTestAssemblyTotal(1 To 2) As Currency, mTestAssemblyMaterial(1 To 2) As Currency, mTestAssemblyProjection(1 To 2) As Currency
'@
$Source = Insert-Profile $Source '    mSection.StartEquations field, mExternal, mResidual, mMatrix, withMatrix' @'
    Dim testAssemblyMode As Long, testAssemblyStart As Currency, testMaterialStart As Currency
    Dim testProjectionStart As Currency, testAssemblyTick As Currency
    If mUseSpatialHistory And forceEquationsOnly And Not recordTrial Then
        If mTestAssemblyFrequency = 0 Then
            If QueryPerformanceFrequency(mTestAssemblyFrequency) = 0 Then Err.Raise 5, , "Недоступен точный счётчик времени сборки."
        End If
        testAssemblyMode = 1
        If withMatrix Then testAssemblyMode = 2
        QueryPerformanceCounter testAssemblyStart
        mTestAssemblyCalls(testAssemblyMode) = mTestAssemblyCalls(testAssemblyMode) + 1
    End If
'@ -Before
$materialCall = '        mFailureCode = EvaluatePointResponses(point, field, responseMode, recordTrial, failedSide)'
if (-not $Source.Contains($materialCall)) {
    $materialCall = '        mFailureCode = EvaluatePointResponses(point, field, responseMode, recordTrial, failedSide, _' +
        "`n" + '            preparedKinematics:=preparedKinematics)'
}
$Source = Insert-Profile $Source $materialCall @'
        If testAssemblyMode > 0 Then QueryPerformanceCounter testMaterialStart
'@ -Before
$Source = Insert-Profile $Source $materialCall @'
        If testAssemblyMode > 0 Then
            QueryPerformanceCounter testProjectionStart
            mTestAssemblyMaterial(testAssemblyMode) = mTestAssemblyMaterial(testAssemblyMode) + (testProjectionStart - testMaterialStart)
            mTestAssemblyPoints(testAssemblyMode) = mTestAssemblyPoints(testAssemblyMode) + 1
            If mFailureCode <> sfcNone Then mTestAssemblyFailures(testAssemblyMode) = mTestAssemblyFailures(testAssemblyMode) + 1
        End If
'@
$Source = Insert-Profile $Source 'NextEquationPoint:' @'
        If testAssemblyMode > 0 Then
            QueryPerformanceCounter testAssemblyTick
            mTestAssemblyProjection(testAssemblyMode) = mTestAssemblyProjection(testAssemblyMode) + (testAssemblyTick - testProjectionStart)
        End If
'@ -Before
$Source = Insert-Profile $Source '    If flatAssembly Then mSection.FinishSpatialFlatAssembly mMatrix' @'
    If testAssemblyMode > 0 Then
        QueryPerformanceCounter testAssemblyTick
        mTestAssemblyTotal(testAssemblyMode) = mTestAssemblyTotal(testAssemblyMode) + (testAssemblyTick - testAssemblyStart)
    End If
'@
$Source = Insert-Profile $Source '        "; force_tangent_hits=" & CStr(mTestForceHits) & "; force_tangent_reads=" & CStr(mTestForceReads)' @'
    If mTestAssemblyFrequency = 0 Then Exit Property
    Dim testProfileMode As Long, testProfileName As String
    For testProfileMode = 1 To 2
        If testProfileMode = 1 Then testProfileName = "; assembly_residual_" Else testProfileName = "; assembly_matrix_"
        TestPerformanceDetails = TestPerformanceDetails & testProfileName & "calls=" & CStr(mTestAssemblyCalls(testProfileMode)) & _
            testProfileName & "points=" & CStr(mTestAssemblyPoints(testProfileMode)) & _
            testProfileName & "failures=" & CStr(mTestAssemblyFailures(testProfileMode)) & _
            testProfileName & "total_s=" & CStr(CDbl(mTestAssemblyTotal(testProfileMode)) / CDbl(mTestAssemblyFrequency)) & _
            testProfileName & "material_s=" & CStr(CDbl(mTestAssemblyMaterial(testProfileMode)) / CDbl(mTestAssemblyFrequency)) & _
            testProfileName & "projection_s=" & CStr(CDbl(mTestAssemblyProjection(testProfileMode)) / CDbl(mTestAssemblyFrequency))
    Next testProfileMode
'@
return $Source
