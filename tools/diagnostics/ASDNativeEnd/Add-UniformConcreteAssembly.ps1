# ДЛЯ ТЕСТОВ. Переиспользует сборку бетонных точек при точном совпадении касательных трёх станций.
param(
    [Parameter(Mandatory)][string]$Section,
    [Parameter(Mandatory)][string]$Newton
)
$ErrorActionPreference = 'Stop'

function Edit-Once([string]$Code, [string]$Before, [string]$After) {
    if ([regex]::Matches($Code, [regex]::Escape($Before)).Count -ne 1) {
        throw "Недоступна точка проверки постоянной касательной: $Before"
    }
    $Code.Replace($Before, $After.Replace("`r`n", "`n"))
}

$Section = $Section.Replace("`r`n", "`n")
$Newton = $Newton.Replace("`r`n", "`n")
$site = 'Private mSteelMatrices() As TSteelPointMatrix'
$Section = Edit-Once $Section $site ($site + "`n" + @'
Private mTestConcreteMatrices() As TSteelPointMatrix, mTestConcreteKeys() As Boolean
Private mTestConcreteCalls As Long, mTestConcreteHits As Long, mTestConcreteStores As Long
'@)
$site = '    Erase mSteelMatrices'
$Section = Edit-Once $Section $site ($site + "`n" + @'
    ReDim mTestConcreteMatrices(1 To mConcreteCount), mTestConcreteKeys(1 To mConcreteCount)
    mTestConcreteCalls = 0: mTestConcreteHits = 0: mTestConcreteStores = 0
'@)
$site = '        AddSpatialFlatTangent point, centerTangent, strainTangent, slopeTangent'
$Section = Edit-Once $Section $site @'
        If point <= mConcreteCount Then
            mTestConcreteCalls = mTestConcreteCalls + 1
            If TestUseUniformConcreteMatrix(point, centerTangent, strainTangent, slopeTangent, linearized, _
                    mTestConcreteMatrices(point)) Then Exit Sub
        End If
        AddSpatialFlatTangent point, centerTangent, strainTangent, slopeTangent
'@
$Section += @'

' Повторяет штатный расчёт при любом изменении касательных. Кэш содержит только коэффициенты матрицы.
Private Function TestUseUniformConcreteMatrix(ByVal point As Long, ByRef center() As Double, _
        ByRef derivative() As Double, ByRef slope() As Double, ByRef linearized() As Double, _
        ByRef cache As TSteelPointMatrix) As Boolean
    Dim i As Long, j As Long, matches As Boolean
    matches = mTestConcreteKeys(point)
    For j = 1 To STRESS_COMPONENTS
        For i = 1 To STRESS_COMPONENTS
            If derivative(i, j) <> 0# Or center(i, j) <> slope(i, j) Then Exit Function
            If center(i, j) <> cache.tangent(i, j) Then matches = False
        Next i
    Next j
    If Not matches Then
        ' Не готовим разреженный вклад, пока не встретили вторую такую же касательную.
        For j = 1 To STRESS_COMPONENTS
            For i = 1 To STRESS_COMPONENTS: cache.tangent(i, j) = center(i, j): Next i
        Next j
        cache.ready = False: mTestConcreteKeys(point) = True
        Exit Function
    End If
    If cache.ready Then
        mTestConcreteHits = mTestConcreteHits + 1
    Else
        mTestConcreteStores = mTestConcreteStores + 1
    End If
    TestUseUniformConcreteMatrix = AddUniformSteelMatrix(point, center, derivative, slope, linearized, cache, True)
End Function

Friend Property Get TestUniformConcreteDetails() As String
    TestUniformConcreteDetails = "; concrete_matrix_calls=" & CStr(mTestConcreteCalls) & _
        "; concrete_matrix_hits=" & CStr(mTestConcreteHits) & "; concrete_matrix_stores=" & CStr(mTestConcreteStores)
End Property
'@
$site = '    If mTestAssemblyFrequency = 0 Then Exit Property'
$Newton = Edit-Once $Newton $site ($site + "`n" + '    TestPerformanceDetails = TestPerformanceDetails & mSection.TestUniformConcreteDetails')
return @{ Section = $Section; Newton = $Newton }
