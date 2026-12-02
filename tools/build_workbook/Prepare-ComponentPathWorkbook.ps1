# Create a separate publication from a newly built XLSM and the actual user's
# workbook. Cell comparisons read the OOXML package without rewriting it.
param(
    [Parameter(Mandatory=$true)][string]$SourceWorkbook,
    [Parameter(Mandatory=$true)][string]$FormattedWorkbook,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [string]$Python = 'python'
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Export-WorkbookVbaText.ps1')
$comparator = Join-Path $PSScriptRoot 'Compare-ComponentPathInputs.py'
$source = (Resolve-Path -LiteralPath $SourceWorkbook).Path
$formatted = (Resolve-Path -LiteralPath $FormattedWorkbook).Path
$destination = [IO.Path]::GetFullPath($OutputDirectory)
$directory = [IO.Path]::GetDirectoryName($destination)
if ($source -eq $formatted -or (Test-Path -LiteralPath $destination)) {
    throw 'Migration requires two different input files and a new output directory.'
}
if (-not (Test-Path -LiteralPath $directory -PathType Container)) {
    throw "Output parent directory not found: $directory"
}
$stage = Join-Path $directory ('ComponentPathStage-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($stage)
$candidate = Join-Path $stage 'RC_Section_NDM.xlsm'
$planPath = Join-Path $stage 'InputLedger.json'
$proofPath = Join-Path $stage 'VerifiedInputs.json'
$sourceHash = (Get-FileHash -LiteralPath $source).Hash
$formattedHash = (Get-FileHash -LiteralPath $formatted).Hash
Copy-Item -LiteralPath $formatted -Destination $candidate
& $Python -X utf8 $comparator $source $candidate $planPath
if ($LASTEXITCODE -ne 0) { throw 'Input audit failed; no publication was produced.' }
$plan = Get-Content -LiteralPath $planPath -Encoding UTF8 -Raw | ConvertFrom-Json
$excel = $null
$working = $null
$prior = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    if (@($plan.changes).Count) {
        $working = $excel.Workbooks.Open($candidate, 0, $false)
        if ($working.ReadOnly) { throw 'Candidate opened read-only.' }
        foreach ($change in $plan.changes) {
            $cell = $working.Worksheets.Item($change.sheet).Range($change.address)
            if ($change.copyValue) {
                switch ($change.kind) {
                    'blank' { [void]$cell.ClearContents() }
                    'n'     { $cell.Value2 = [double]$change.value }
                    'b'     { $cell.Value2 = [bool]$change.value }
                    's'     { $cell.Value2 = [string]$change.value }
                    'f'     { $cell.Formula = [string]$change.value }
                    default { throw "Unsupported value at $($change.sheet)!$($change.address)" }
                }
            }
            if ($change.copyNote) {
                if (-not $prior) {
                    $priorPath = Join-Path $stage 'LegacyNotes.xlsm'
                    Copy-Item -LiteralPath $source -Destination $priorPath
                    $prior = $excel.Workbooks.Open($priorPath, 0, $true)
                }
                $prior.Worksheets.Item($change.sourceSheet).Range($change.sourceAddress).Copy()
                [void]$cell.PasteSpecial(-4144) # Excel xlPasteComments
            }
        }
        if ($prior) {
            $prior.Close($false)
            $prior = $null
            [IO.File]::Delete($priorPath)
        }
        $working.Save()
        $working.Close($false)
        $working = $null
    }
} finally {
    if ($prior) {
        $prior.Close($false)
        [IO.File]::Delete($priorPath)
    }
    if ($working) { $working.Close($false) }
    if ($excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
# Excel exposes VBA reliably in a newly opened, read-only session even when the
# previous session has just closed its last editable workbook.
function Export-ReadOnlyWorkbook([string]$Path, [string]$To) {
    $reader = New-Object -ComObject Excel.Application
    $book = $null
    try {
        $reader.Visible = $false
        $reader.DisplayAlerts = $false
        $reader.EnableEvents = $false
        $reader.AutomationSecurity = 3
        $book = $reader.Workbooks.Open($Path, 0, $true)
        $project = $book.VBProject
        $reader.VBE.ActiveVBProject = $project
        $count = [int]$project.VBComponents.Count
        if (-not $book.ReadOnly -or -not $book.HasVBProject -or $count -lt 1) {
            throw "Saved candidate: ReadOnly=$($book.ReadOnly), HasVBProject=$($book.HasVBProject), modules=$count"
        }
        Export-AllVba $book $To
    } finally {
        if ($book) { $book.Close($false) }
        $reader.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($reader)
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
$dump = Join-Path $stage 'VBA_All_Code.txt'
& $Python -X utf8 $comparator $formatted $candidate --restore-builtin-names
if ($LASTEXITCODE -ne 0) { throw 'Saved workbook lost its built-in print or filter names.' }
Export-ReadOnlyWorkbook $candidate $dump
if (@($plan.changes).Count) {
    $referenceDump = Join-Path $stage 'FormattedVbaReference.tmp'
    Export-ReadOnlyWorkbook $formatted $referenceDump
    $compiled = [IO.File]::ReadAllText($referenceDump)
    $published = [IO.File]::ReadAllText($dump)
    $separator = '=' * 100
    $compiledStart = $compiled.IndexOf($separator)
    $publishedStart = $published.IndexOf($separator)
    if ($compiledStart -lt 0 -or $publishedStart -lt 0 -or
        $compiled.Substring($compiledStart) -cne $published.Substring($publishedStart)) {
        throw 'VBA components in the saved candidate differ from the formatted build.'
    }
    [IO.File]::Delete($referenceDump)
}
& $Python -X utf8 $comparator $source $candidate $proofPath
if ($LASTEXITCODE -ne 0) { throw 'Verification of the saved workbook failed.' }
$proof = Get-Content -LiteralPath $proofPath -Encoding UTF8 -Raw | ConvertFrom-Json
if (@($proof.changes).Count -or $plan.ledgerSha256 -ne $proof.ledgerSha256) {
    throw "Input verification failed. See $proofPath"
}
if ((Get-FileHash -LiteralPath $source).Hash -ne $sourceHash -or
    (Get-FileHash -LiteralPath $formatted).Hash -ne $formattedHash) {
    throw 'A source changed during migration.'
}
if ([IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($stage)) -ne $directory -or
    [IO.Path]::GetDirectoryName($destination) -ne $directory) {
    throw 'Publication staging and output must share their designated parent directory.'
}
[IO.Directory]::Move($stage, $destination)
Write-Output ("PUBLISHED_COPY: " + $destination + "; sha256=" + $proof.targetSha256 +
              "; ledger=" + $proof.ledgerSha256 + "; sourceUnchanged=True")
