# -------------------- ДЛЯ ТЕСТОВ --------------------
# Сравнивает дешёвые прямые поправки трёх ширин до расходования бюджета стадий.
param(
    [Parameter(Mandatory)][string]$Continuation,
    [Parameter(Mandatory)][string]$Corrector
)

# Подмена допустима только при единственной точке вставки в подготовленном исходнике.
function Edit-Unique([string]$Text, [string]$Site, [string]$Replacement) {
    if ($Text.Split([string[]]@($Site), [StringSplitOptions]::None).Length -ne 2) {
        throw "Недоступна точка проверки ширин окна: $Site"
    }
    return $Text.Replace($Site, $Replacement.Replace("`r`n", "`n"))
}

$Corrector = $Corrector.Replace("`r`n", "`n")
$site = 'Private mEvaluations As Long, mResultantRejections As Long, mInitialNorm As Double'
$Corrector = Edit-Unique $Corrector $site ($site + "`n" + 'Private mTestBestActual As Double')
$site = '    mEvaluations = 0: mResultantRejections = 0: mInitialNorm = -1#: mDefectScale = 0#'
$Corrector = Edit-Unique $Corrector $site ($site + "`n" + '    mTestBestActual = -1#')
$site = '    mMapped = full: TryEvaluate = True'
$observe = @'
    If mDefectScale = 0# Then
        Dim testMeasured As Double: testMeasured = MaximumResidual(residual)
        If mTestBestActual < 0# Or testMeasured < mTestBestActual Then mTestBestActual = testMeasured
    End If
'@
$Corrector = Edit-Unique $Corrector $site ($observe + "`n" + $site)
$Corrector += "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Минимальный приведённый остаток исходных уравнений, прочитанный в пробе.
Friend Property Get TestBestActual() As Double
    TestBestActual = mTestBestActual
End Property
'@

$Continuation = $Continuation.Replace("`r`n", "`n")
$site = 'Private mTestLastWindowOrdinary As Boolean'
$Continuation = Edit-Unique $Continuation $site ($site + "`n" + 'Private mTestArcBest As Double, mTestWindowSurveyDone As Boolean')
$site = '    If corrector.InitialNorm >= 0# Then arcNorm = corrector.InitialNorm'
$Continuation = Edit-Unique $Continuation $site ($site + "`n" + '    mTestArcBest = corrector.TestBestActual')
$site = '    For cut = firstCut To WINDOW_CUTS'
$survey = @'
    Dim testNominalWidth As Double, testSurveyWidth As Double, testSurveyNorm As Double
    Dim testSurveyInitial As Double, testSurveyCalls As Long
    testNominalWidth = width
    ' Однократный обзор после восстановления истории уже повернувшей ветви.
    If firstCut = 0 And splitArc And mWindowUseLastStep And factor < mPeak And Not mTestWindowSurveyDone Then
        firstCut = -4: mTestWindowSurveyDone = True
    End If
    For cut = firstCut To WINDOW_CUTS
        If cut <= -2 Then
            width = testNominalWidth * (0.5 ^ (cut + 4))
        ElseIf firstCut = -4 And cut = -1 Then
            If testSurveyWidth <= 0# Then GoTo NextSurveyWidth
            width = testSurveyWidth
        ElseIf firstCut = -4 And cut = 0 Then
            width = testNominalWidth
        End If
'@
$Continuation = Edit-Unique $Continuation $site $survey
$site = '        arcCalls = 0: arcNorm = -1#: ordinaryFirst = False'
$Continuation = Edit-Unique $Continuation $site ($site + "`n" +
    '        If firstCut = -4 And cut = -1 Then arcCalls = testSurveyCalls: arcNorm = testSurveyInitial')
$site = '            If cut < 0 Then'
$pick = @'
            If cut <= -2 Then
                If choice > 1 Then Exit For
                mode = wcDirect: calls = WINDOW_DIRECT_CALLS
            ElseIf firstCut = -4 And cut = -1 Then
                ' Не повторять прямую поправку до расходования остатка бюджета выбранной пробы.
                Select Case choice
                    Case 1: mode = wcStages: calls = maximumCalls - arcCalls
                    Case 2: mode = wcOrdinary
                    Case Else: Exit For
                End Select
            ElseIf cut < 0 Then
'@
$Continuation = Edit-Unique $Continuation $site $pick
$site = '            field = forecast: current = 0#' + "`n"
$Continuation = Edit-Unique $Continuation $site ($site + '            mTestArcBest = -1#' + "`n")
$site = '                Abs(CLng(ready)), current, testTrialStart, mBudget.ElapsedSeconds'
$Continuation = Edit-Unique $Continuation $site ($site + ', mTestArcBest')
$site = '            If splitArc And choice = 1 Then'
$record = @'
            If cut <= -2 And mTestArcBest >= 0# And mTestArcBest < arcNorm Then
                If testSurveyWidth = 0# Or mTestArcBest < testSurveyNorm Then
                    testSurveyWidth = width: testSurveyNorm = mTestArcBest
                    testSurveyInitial = arcNorm: testSurveyCalls = arcCalls
                End If
            End If
            If splitArc And choice = 1 Then
'@
$Continuation = Edit-Unique $Continuation $site $record
$site = '        If cut < 0 Then width = 2# * width Else width = 0.5 * width'
$Continuation = Edit-Unique $Continuation $site ('NextSurveyWidth:' + "`n" + $site)

@{ Continuation = $Continuation; Corrector = $Corrector }
