# ДЛЯ ТЕСТОВ. Сравнивает порядок фазовых и материальных проб после замедления повторного роста.
param([Parameter(Mandatory)][string]$Source)

$Source = $Source.Replace("`r`n", "`n")
$for = '    For sweep = fsTangent To fsRemainingMaterial'
$next = "NextSweep:`n    Next sweep"
if ([regex]::Matches($Source, [regex]::Escape($for)).Count -ne 1 -or
    [regex]::Matches($Source, [regex]::Escape($next)).Count -ne 1) {
    throw 'Недоступен исходный порядок фазовых проб.'
}
$trialOrder = @'
    Dim testSweepIndex As Long, testNearbyDeferred As Boolean
    testNearbyDeferred = (interleave And lastTangentCut = 1 And factor > previousLoad And factor < mPeak And priorUse < bandFloor)
    If testNearbyDeferred Then TestWriteNearbyOrder "deferred", factor, priorUse
    For testSweepIndex = fsTangent To fsRemainingMaterial
        sweep = testSweepIndex
        If testNearbyDeferred Then
            If testSweepIndex = fsNearbyMaterial Then
                sweep = fsRemainingTangent
            ElseIf testSweepIndex = fsRemainingTangent Then
                sweep = fsNearbyMaterial
                TestWriteNearbyOrder "resumed", factor, priorUse
            End If
        End If
'@
$afterTrial = @'
NextSweep:
        ' После перенесённой серии аффинный прогноз снова использует фазовую плоскость.
        If testNearbyDeferred And sweep = fsNearbyMaterial Then Set material = Nothing
    Next testSweepIndex
'@
$helper = @'

' ДЛЯ ТЕСТОВ. Фиксирует решение о переносе и фактический возврат к материальной фазе.
Private Sub TestWriteNearbyOrder(ByVal eventName As String, ByVal factor As Double, ByVal materialUse As Double)
    Dim file As Integer: file = FreeFile
    Open ThisWorkbook.Path & "\TestNearbyMaterialOrder.tsv" For Append As #file
    Print #file, CStr(mFields.Count) & vbTab & eventName & vbTab & Trim$(Str$(factor)) & vbTab & _
        Trim$(Str$(materialUse)) & vbTab & Trim$(Str$(mBudget.ElapsedSeconds))
    Close #file
End Sub
'@
$Source = $Source.Replace($for, $trialOrder.Replace("`r`n", "`n"))
$Source.Replace($next, $afterTrial.Replace("`r`n", "`n")) + "`n" + $helper.Replace("`r`n", "`n")
