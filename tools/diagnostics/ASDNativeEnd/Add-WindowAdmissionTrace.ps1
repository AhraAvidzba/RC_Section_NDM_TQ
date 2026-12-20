# -------------------- ДЛЯ ТЕСТОВ --------------------
# Отличает отказ фазового прогноза от отказа внутри корректора.
param(
    [Parameter(Mandatory)][string]$Continuation,
    [Parameter(Mandatory)][string]$Newton,
    [Parameter(Mandatory)][string]$Corrector
)

function Edit-Unique([string]$Text, [string]$Site, [string]$Replacement) {
    if ($Text.Split([string[]]@($Site), [StringSplitOptions]::None).Length -ne 2) {
        throw "Недоступна точка записи фазового прогноза: $Site"
    }
    return $Text.Replace($Site, $Replacement.Replace("`r`n", "`n"))
}

$Newton = $Newton.Replace("`r`n", "`n")
$site = '        If Not window.Prepare(Me, equations, normalized, right, strainStep, strainStep * windowCorrector.Span, forceTolerance) Then GoTo RestoreContext'
$admission = @'
        Dim testPrepared As Boolean, testSecantReady As Boolean, testAffineReady As Boolean
        Dim testSecantAdvance As Double, testSecantLength As Double, testAffineAdvance As Double, testAffineLength As Double
        Dim testDual() As Double, testFile As Long
        testSecantReady = TryReadPhaseWindowMotion(equations, secantCoordinates, testSecantAdvance, testSecantLength, testDual)
        testAffineReady = TryReadPhaseWindowMotion(equations, seedCoordinates, testAffineAdvance, testAffineLength, testDual)
        testPrepared = window.Prepare(Me, equations, normalized, right, strainStep, strainStep * windowCorrector.Span, forceTolerance)
        testFile = FreeFile
        Open ThisWorkbook.Path & "\TestWindowSeedAdmission.csv" For Append As #testFile
        Write #testFile, mAcceptedRevision, acceptedLambda, strainStep, strainStep * windowCorrector.Span, Abs(CLng(useAffine)), _
            Abs(CLng(testSecantReady)), testSecantAdvance, testSecantLength, Abs(CLng(testAffineReady)), _
            testAffineAdvance, testAffineLength, Abs(CLng(testPrepared))
        Close #testFile
        If Not testPrepared Then
            mReducedFieldDetails = seedName & " вне фазового диапазона или конуса"
            GoTo RestoreContext
        End If
'@
$Newton = Edit-Unique $Newton $site $admission
$Newton += "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Возвращает последнюю стадию подготовки сокращённых уравнений.
Friend Property Get TestWindowPreparationDetail() As String
    TestWindowPreparationDetail = mReducedFieldDetails
End Property
'@

$Continuation = $Continuation.Replace("`r`n", "`n")
$site = '    If corrector.InitialNorm >= 0# Then arcNorm = corrector.InitialNorm'
$message = @'
    Dim testFile As Long: testFile = FreeFile
    Open ThisWorkbook.Path & "\TestWindowPreparation.tsv" For Append As #testFile
    Print #testFile, mFields.Count & vbTab & mode & vbTab & width & vbTab & corrector.Evaluations & vbTab & _
        corrector.TestPreparationStage & vbTab & mSolver.TestWindowPreparationDetail
    Close #testFile
'@
$Continuation = Edit-Unique $Continuation $site ($site + "`n" + $message)
$Corrector = $Corrector.Replace("`r`n", "`n")
$site = 'Private mEvaluations As Long, mResultantRejections As Long, mInitialNorm As Double'
$Corrector = Edit-Unique $Corrector $site ($site + "`n" + 'Private mTestPreparationStage As Long')
$sites = [ordered]@{
    '    If window Is Nothing Or maximumCalls < 1 Then Exit Function' = 1
    '        If Not PrepareFixedPhase() Then Exit Function' = 2
    '    If mCoordinateCount < 2 Or Not mWindow.TryEvaluate(seed, True, residual, matrix) Then Exit Function' = 3
    '    If Not mLoadProjection.Prepare(slope, mCoordinateCount - 1) Then Exit Function' = 4
    '    If Not TryEvaluate(initial, False, residual, matrix) Then Exit Function' = 5
    '    mEvaluations = 1: mDefect = residual: mInitialNorm = MaximumResidual(residual)' = 6
}
foreach ($site in $sites.Keys) {
    $padding = $site.Substring(0, $site.Length - $site.TrimStart().Length)
    $Corrector = Edit-Unique $Corrector $site ($padding + 'mTestPreparationStage = ' + $sites[$site] + "`n" + $site)
}
$Corrector += "`n" + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Номер последней начатой стадии до первой принятой оценки невязки.
Friend Property Get TestPreparationStage() As Long
    TestPreparationStage = mTestPreparationStage
End Property
'@
@{ Newton = $Newton; Continuation = $Continuation; Corrector = $Corrector }
