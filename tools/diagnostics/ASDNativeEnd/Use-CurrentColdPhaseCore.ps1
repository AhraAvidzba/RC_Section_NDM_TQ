# ДЛЯ ТЕСТОВ. Сохраняет диагностический фазовый корректор с действующим порядком обычных проб.
param(
    [Parameter(Mandatory)][string]$Continuation,
    [Parameter(Mandatory)][string]$Newton,
    [Parameter(Mandatory)][string]$CurrentContinuation,
    [Parameter(Mandatory)][string]$CurrentNewton
)

function Read-VbaFunction([string]$Text, [string]$Name) {
    $pattern = '(?ms)^(?:Friend|Private) Function ' + [regex]::Escape($Name) + '\(.*?^End Function(?=\r?\n|\z)'
    $matches = [regex]::Matches($Text, $pattern)
    if ($matches.Count -ne 1) { throw "Ожидался один метод $Name." }
    return $matches[0].Value
}

foreach ($name in 'AdvanceField', 'TryAdvanceCompression', 'TryAdvanceAfterCompression') {
    $current = Read-VbaFunction $CurrentContinuation $name
    if ($name -eq 'AdvanceField') {
        $site = '    mLastTrialAboveMaximum = False'
        if (!$current.Contains($site)) { throw 'Изменилась точка записи штатного шага.' }
        $current = $current.Replace($site, $site + "`n" + '    TestWriteAdvanceTime factor')
    }
    $Continuation = $Continuation.Replace((Read-VbaFunction $Continuation $name), $current)
}
$name = 'TryCompressionAdvanceTrial'
$Newton = $Newton.Replace((Read-VbaFunction $Newton $name), (Read-VbaFunction $CurrentNewton $name))
$Newton += "`n`n" + (Read-VbaFunction $CurrentNewton 'AppendCrossedBackbonePlanes') + "`n"
return @{ Continuation = $Continuation; Newton = $Newton }
