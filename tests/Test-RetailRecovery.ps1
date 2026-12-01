$ErrorActionPreference = 'Stop'

class RetailRecoveryTestProcess {
    [bool]$HasExited
    [bool]$Disposed

    [bool] WaitForExit([int]$milliseconds) { return $this.HasExited }
    [void] Dispose() { $this.Disposed = $true }
}

function Get-TestScriptAst([string]$Name) {
    $tokens = $null
    $parseErrors = $null
    $path = Join-Path $PSScriptRoot "..\scripts\$Name"
    $ast = [Management.Automation.Language.Parser]::ParseFile(
        $path, [ref]$tokens, [ref]$parseErrors
    )
    if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
    return $ast
}

$retailAst = Get-TestScriptAst 'Update-RetailSupportability.ps1'
foreach ($definition in $retailAst.FindAll({
    param($node)
    $node -is [Management.Automation.Language.FunctionDefinitionAst]
}, $false)) {
    Invoke-Expression $definition.Extent.Text
}
$refreshTry = $retailAst.EndBlock.Statements | Where-Object {
    $_ -is [Management.Automation.Language.TryStatementAst]
} | Select-Object -First 1
$failedAttempt = [scriptblock]::Create(
    "try { Invoke-TestWriteFailure }`n" +
    $refreshTry.CatchClauses[0].Extent.Text +
    "`nfinally " + $refreshTry.Finally.Extent.Text
)
$combinedAst = Get-TestScriptAst 'Update-SupportabilityReports.ps1'
$combinedBody = [scriptblock]::Create(
    (($combinedAst.EndBlock.Statements | Where-Object {
        -not ($_ -is [Management.Automation.Language.AssignmentStatementAst] -and
            $_.Left.VariablePath.UserPath -eq 'scriptDirectory')
    } | ForEach-Object { $_.Extent.Text }) -join "`n")
)

function Test-RetailRecovery {
    param(
        [string]$Failure = 'NullWrite',
        [bool]$SaveStarted = $false,
        [bool]$Exited = $true,
        [bool]$RepeatFailure = $false,
        [int]$ExpectedAttempts = 1,
        [bool]$ExpectFailure = $true
    )

    $state = @{
        Cmmr = 0
        Retail = 0
        Processes = [Collections.Generic.List[object]]::new()
    }
    $warnings = [Collections.Generic.List[object]]::new()
    $SourceWorkbookPath = 'source.xlsx'
    $CmmrDestinationWorkbookPath = $SourceWorkbookPath
    $RetailDestinationWorkbookPath = $SourceWorkbookPath
    $AsOfDate = [datetime]'2026-11-26'
    $scriptDirectory = 'test'

    function Join-Path($Path, $ChildPath) {
        switch ($ChildPath) {
            'Update-CmmrSupportability.ps1' { return 'Invoke-TestCmmr' }
            'Update-RetailSupportability.ps1' { return 'Invoke-TestRetail' }
            default { throw "Unexpected script: $ChildPath" }
        }
    }
    function Invoke-TestCmmr($SourceWorkbookPath, $DestinationWorkbookPath, $AsOfDate) {
        $state.Cmmr++
    }
    function Invoke-TestRetail($SourceWorkbookPath, $DestinationWorkbookPath, $AsOfDate) {
        $state.Retail++
        if ($Failure -eq 'None' -or
            ($state.Retail -eq 2 -and -not $RepeatFailure)) {
            return
        }
        $sameWorkbook = $true
        $excel = $null
        $sourceWorkbook = $null
        $destinationWorkbook = $null
        $comFilterRegistered = $false
        $refreshError = $null
        $saveStarted = $SaveStarted
        $excelExited = $false
        $excelProcessId = 123
        $excelProcess = [RetailRecoveryTestProcess]::new()
        $excelProcess.HasExited = $Exited
        $state.Processes.Add($excelProcess)
        $DestinationSheetName = 'Retail supportability'
        $destinationPath = 'source.xlsx'
        . $failedAttempt
    }
    function Get-ColumnVisibilityRuns($Worksheet, $StartColumn, $EndColumn) {
        return [pscustomobject]@{
            StartColumn = $StartColumn
            EndColumn = $EndColumn
        }
    }
    function Invoke-TestWriteFailure {
        if ($Failure -eq 'NullOutsideWrite') {
            $missing = $null
            $missing.Clear()
        }
        $cells = if ($Failure -eq 'OtherWrite') {
            [pscustomobject]@{}
        } else { $null }
        $sheet = [pscustomobject]@{
            Name = 'Retail supportability'
            Cells = $cells
        }
        Set-RangeValues -Worksheet $sheet `
            -Range ([pscustomobject]@{Row = 4; Column = 29}) `
            -Values ([object[,]]::new(2, 1)) `
            -RowRuns @([pscustomobject]@{StartRow = 4; EndRow = 5}) `
            -Context 'write Retail Supportability AC'
    }

    $caught = $null
    try {
        & { . $combinedBody } 3>&1 | ForEach-Object {
            if ($_ -is [Management.Automation.WarningRecord]) {
                $warnings.Add($_)
            }
        }
    }
    catch { $caught = $_ }
    if ($state.Cmmr -ne 1 -or $state.Retail -ne $ExpectedAttempts) {
        throw "Unexpected refresh counts: CMMR=$($state.Cmmr), Retail=$($state.Retail)."
    }
    if (($null -ne $caught) -ne $ExpectFailure) {
        throw "Unexpected recovery result for $Failure; error: $caught"
    }
    foreach ($process in $state.Processes) {
        if (-not $process.Disposed) { throw 'The Excel process handle was not released.' }
    }
    $retryWarnings = @($warnings | Where-Object {
        $_.Message -like '*Retrying Retail once*'
    })
    if ($retryWarnings.Count -ne ($ExpectedAttempts - 1)) {
        throw 'A Retail retry must emit exactly one diagnostic warning.'
    }
    if ($Failure -eq 'NullWrite') {
        $diagnostic = if ($ExpectedAttempts -eq 2) {
            $retryWarnings[0].Message
        } else { $caught.ErrorDetails.Message }
        foreach ($text in @(
            'source.xlsx', 'Retail supportability', 'rows 4-5',
            'columns 29-29', 'Save started:', 'Set-RangeValues'
        )) {
            if (-not $diagnostic.Contains($text)) {
                throw "Failure diagnostic is missing '$text': $diagnostic"
            }
        }
    }
}

Test-RetailRecovery -ExpectedAttempts 2 -ExpectFailure $false
Test-RetailRecovery -RepeatFailure $true -ExpectedAttempts 2
Test-RetailRecovery -Exited $false
Test-RetailRecovery -SaveStarted $true
Test-RetailRecovery -Failure 'OtherWrite'
Test-RetailRecovery -Failure 'NullOutsideWrite'
Test-RetailRecovery -Failure 'None' -ExpectFailure $false

Write-Output 'Retail controlled recovery regression tests passed.'
