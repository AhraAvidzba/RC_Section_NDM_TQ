# ДЛЯ ТЕСТОВ. Сравнивает минимизацию невязки с короткой поправкой до полосы равновесия.
param([Parameter(Mandatory)][string]$Source)

$Source = $Source.Replace("`r`n", "`n")
$site = '        accepted = False: fraction = 1#: triedSecant = False: acceptedSecant = False'
if ([regex]::Matches($Source, [regex]::Escape($site)).Count -ne 1) {
    throw 'Недоступна точка проверки короткой оконной поправки.'
}
$trial = @'
        ' Сначала проверяем короткую часть того же шага. При отказе пробуется исходный шаг целиком.
        If mDefectScale = 0# And Not projectStep And old > 1# And predicted < 0.9 And evaluations + 1 < limit Then
            fraction = TestAdmissibleFraction(matrix, residual, movement, 0.9)
            If fraction > 0# And fraction < 0.8 Then
                trial = solution
                For i = 1 To UBound(initial): trial(i) = trial(i) + fraction * movement(i): Next i
                evaluations = evaluations + 1
                If TryEvaluate(trial, False, trialResidual, unused) Then
                    actual = MaximumResidual(trialResidual)
                    If StageConverged(actual) Then
                        TestWriteAdmissibleCorrection old, predicted, actual, fraction
                        solution = trial: CorrectArc = True: Exit Function
                    End If
                End If
            End If
        End If
'@
$helper = @'

' На линейном отрезке ищет первый вход всех строк в заданную полосу.
' Вызов допустим, только если весь исходный шаг попадает внутрь полосы.
Private Function TestAdmissibleFraction(ByRef matrix() As Double, ByRef residual() As Double, _
        ByRef movement() As Double, ByVal target As Double) As Double
    Dim row As Long, col As Long, before As Double, decrease As Double, fraction As Double
    For row = 1 To UBound(residual)
        before = Abs(residual(row)): decrease = 0#
        If before > target Then
            For col = 1 To UBound(movement): decrease = decrease + matrix(col, row) * movement(col): Next col
            decrease = -Sgn(residual(row)) * decrease
            If decrease <= 0# Then TestAdmissibleFraction = 1#: Exit Function
            fraction = GeomMax(fraction, (before - target) / decrease)
        End If
    Next row
    TestAdmissibleFraction = fraction
End Function

' Пишет только короткие пробы, выдержавшие полную нелинейную проверку.
Private Sub TestWriteAdmissibleCorrection(ByVal initial As Double, ByVal predicted As Double, _
        ByVal measured As Double, ByVal fraction As Double)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestWindowAdmissibleCorrection.csv" For Append As #channel
    Write #channel, initial, predicted, measured, fraction
    Close #channel
End Sub
'@
$Source.Replace($site, $trial.Replace("`r`n", "`n") + "`n" + $site) + $helper.Replace("`r`n", "`n")
