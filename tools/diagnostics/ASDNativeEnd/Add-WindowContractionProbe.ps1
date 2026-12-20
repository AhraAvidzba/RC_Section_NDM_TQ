# -------------------- ДЛЯ ТЕСТОВ --------------------
# Сравнивает раннее деление шага при скачке исходной невязки с полным штатным перебором.
param([Parameter(Mandatory)][string]$Source)

function Edit-Unique([string]$Text, [string]$Site, [string]$Replacement) {
    if ($Text.Split([string[]]@($Site), [StringSplitOptions]::None).Length -ne 2) {
        throw "Недоступна точка проверки сужения окна: $Site"
    }
    return $Text.Replace($Site, $Replacement.Replace("`r`n", "`n"))
}

$Source = $Source.Replace("`r`n", "`n")
$site = '    For cut = firstCut To WINDOW_CUTS'
$order = @'
    Dim testOriginalWidth As Double, testResidualJump As Boolean
    testOriginalWidth = width
    ' После дорогой принятой поправки сначала проверяется исходный остаток на полной ширине.
    If firstCut = 0 And mWindowUseLastStep And Not splitArc And maximumCalls > WINDOW_DIRECT_CALLS And _
            mWindowArcCalls > WINDOW_DIRECT_CALLS And mWindowArcNorm > 0# Then firstCut = -3
    For cut = firstCut To WINDOW_CUTS
        If firstCut = -3 Then
            Select Case cut
                Case -2
                    If Not testResidualJump Then GoTo NextContractionWidth
                    width = 0.25 * testOriginalWidth
                Case -1
                    GoTo NextContractionWidth
                Case 0
                    width = testOriginalWidth
            End Select
        End If
'@
$Source = Edit-Unique $Source $site $order
$site = '            If cut < 0 Then'
$choice = @'
            If cut <= -2 Then
                If choice > 1 Then Exit For
                If cut = -3 Then
                    mode = wcDirect: calls = WINDOW_DIRECT_CALLS
                Else
                    mode = wcCombined
                End If
            ElseIf cut < 0 Then
'@
$Source = Edit-Unique $Source $site $choice
$site = '            If splitArc And choice = 1 Then'
$Source = Edit-Unique $Source $site ('            If cut = -3 Then testResidualJump = (arcNorm > 4# * mWindowArcNorm)' + "`n" + $site)
$site = '        If cut < 0 Then width = 2# * width Else width = 0.5 * width'
Edit-Unique $Source $site ("NextContractionWidth:`n" + $site)
