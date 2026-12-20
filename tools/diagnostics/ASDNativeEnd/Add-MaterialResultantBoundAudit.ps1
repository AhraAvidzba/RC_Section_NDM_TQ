# ДЛЯ ТЕСТОВ. Сохраняет сопряжённые веса и проекцию шести усилий в той же материальной опоре.
param([Parameter(Mandatory)][string]$Source)
$ErrorActionPreference = 'Stop'

$Source = $Source.Replace("`r`n", "`n")
$site = '        uncertainty = Abs(weights(size)) * GeomMax(absoluteTolerance, residual)'
if ([regex]::Matches($Source, [regex]::Escape($site)).Count -ne 1) {
    throw 'Недоступна покомпонентная оценка погрешности нагрузки.'
}
$Source = $Source.Replace($site, '        TestWriteResultantBound weights, absoluteTolerance, residual' + "`n" + $site)
$Source + @'

' Сохраняет все строки исходной оценки и отдельно проверяемые интегралы в том же масштабе.
Private Sub TestWriteResultantBound(ByRef weights() As Double, ByVal absolute As Double, ByVal control As Double)
    Dim projection() As Double, area As Double, length As Double
    mSection.CopyResultantResidualProjection projection
    mSection.CopyResultantResidualScales area, length
    Dim channel As Long, weak As Long, rows As Long, i As Long, k As Long, value As Double, actual As Double
    channel = FreeFile: weak = mGaugeStart - 1: rows = UBound(weights)
    Open ThisWorkbook.Path & "\TestMaterialResultantBound.bin" For Binary Access Write As #channel
    Seek #channel, LOF(channel) + 1
    Put #channel, , rows: Put #channel, , weak: Put #channel, , mTrialLambda: Put #channel, , absolute
    For i = 1 To rows
        If i = rows Then
            value = control
        ElseIf i > weak Then
            value = mResidual(i) * mReferenceModulus
        Else
            value = mResidual(i)
        End If
        Put #channel, , value: Put #channel, , weights(i)
    Next i
    For k = 1 To COMPONENT_COUNT
        actual = (mTrialResultants(k) - (mBaseLoad(k) + mTrialLambda * mLoadDirection(k))) / area
        If k >= 2 And k <= 4 Then actual = actual / length
        Put #channel, , actual
        For i = 1 To weak: Put #channel, , projection(i, k): Next i
    Next k
    Close #channel

    Dim tangent() As Double
    BuildControlledMatrix tangent, rows, mCandidate
    For i = mGaugeStart To mDegreeCount
        For k = 1 To rows: tangent(k, i) = tangent(k, i) * mReferenceModulus: Next k
    Next i
    channel = FreeFile
    Open ThisWorkbook.Path & "\TestMaterialResultantTangent.bin" For Binary Access Write As #channel
    Seek #channel, LOF(channel) + 1
    Put #channel, , rows: Put #channel, , mTrialLambda
    For i = 1 To rows
        For k = 1 To rows: Put #channel, , tangent(k, i): Next k
    Next i
    Close #channel
End Sub
'@
