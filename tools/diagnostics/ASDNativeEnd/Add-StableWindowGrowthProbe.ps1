# ДЛЯ ТЕСТОВ. Сравнивает оконный потолок со сдержанным ростом при устойчивом направлении.
param([Parameter(Mandatory)][string]$Source)

function Edit-Unique([string]$Text, [string]$Site, [string]$Replacement) {
    if ($Text.Split([string[]]@($Site), [StringSplitOptions]::None).Length -ne 2) {
        throw "Недоступна точка проверки роста ширины: $Site"
    }
    return $Text.Replace($Site, $Replacement.Replace("`r`n", "`n"))
}

$Source = $Source.Replace("`r`n", "`n")
if ($Source.Contains('Private mStableWindowSteps As Long')) {
    $site = '                mWindowArcCalls = 0: mWindowArcNorm = -1#'
    $acceptance = $site + "`n" + '                If mode <> wcOrdinary Then mWindowArcCalls = arcCalls: mWindowArcNorm = arcNorm'
    $record = '                TestRecordStableWindow width, phaseWidthLimit, cut, arcCalls, moved, forward, mStableWindowSteps'
    $Source = Edit-Unique $Source $acceptance ($record + "`n" + $acceptance)
} else {
    # Сохраняет возможность воспроизвести опыт на версии до переноса правила в ядро.
    $site = 'Private mWindowFirstIndex As Long, mWindowAccepted As Long, mWindowReturns As Long'
    $Source = Edit-Unique $Source $site ($site + "`n" + 'Private mTestStableWindowSteps As Long')
    $site = '                mWindowUseLastStep = False: mWindowTurned = False'
    $Source = Edit-Unique $Source $site ($site + "`n" + '                mTestStableWindowSteps = 0')
    $site = '    maximumWidth = WindowWidthLimit(factor)'
    $growth = @'
    maximumWidth = WindowWidthLimit(factor)
    Dim testPostPeak As Boolean: testPostPeak = (maximumWidth > WINDOW_WIDTH)
    If mTestStableWindowSteps >= 3 Then maximumWidth = GeomMax(maximumWidth, 2# * WINDOW_WIDTH)
'@
    $Source = Edit-Unique $Source $site $growth
    $site = '                (maximumWidth > WINDOW_WIDTH), arcCalls, arcNorm)'
    $Source = Edit-Unique $Source $site '                testPostPeak, arcCalls, arcNorm)'
    $site = '                mWindowAccepted = mWindowAccepted + 1'
    $streak = @'
                mWindowAccepted = mWindowAccepted + 1
                ' Увеличение разрешает серия шагов без деления с малой поправкой и согласованной фазой.
                If cut = 0 And width >= 0.95 * WINDOW_WIDTH And forward >= 0.9 * moved And arcCalls <= 18 Then
                    mTestStableWindowSteps = mTestStableWindowSteps + 1
                Else
                    mTestStableWindowSteps = 0
                End If
                TestRecordStableWindow width, maximumWidth, cut, arcCalls, moved, forward, mTestStableWindowSteps
'@
    $Source = Edit-Unique $Source $site $streak
}
$Source + "`n" + @'

' ДЛЯ ТЕСТОВ. Регистрирует фактически принятую ширину и условие продолжения роста.
Private Sub TestRecordStableWindow(ByVal width As Double, ByVal maximumWidth As Double, ByVal cut As Long, _
        ByVal calls As Long, ByVal moved As Double, ByVal forward As Double, ByVal stableSteps As Long)
    Dim channel As Long: channel = FreeFile
    Open ThisWorkbook.Path & "\TestStableWindowGrowth.csv" For Append As #channel
    Write #channel, mFields.Count, width, maximumWidth, cut, calls, moved, forward, stableSteps
    Close #channel
End Sub
'@
