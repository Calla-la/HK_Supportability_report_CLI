[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SourceWorkbookPath,

    [ValidateNotNullOrEmpty()]
    [string]$CmmrDestinationWorkbookPath = $SourceWorkbookPath,

    [ValidateNotNullOrEmpty()]
    [string]$RetailDestinationWorkbookPath = $SourceWorkbookPath,

    [datetime]$AsOfDate = (Get-Date)
)

$ErrorActionPreference = 'Stop'
$scriptDirectory = Split-Path -Parent $MyInvocation.MyCommand.Path

& (Join-Path $scriptDirectory 'Update-CmmrSupportability.ps1') `
    -SourceWorkbookPath $SourceWorkbookPath `
    -DestinationWorkbookPath $CmmrDestinationWorkbookPath `
    -AsOfDate $AsOfDate

for ($retailAttempt = 1; $retailAttempt -le 2; $retailAttempt++) {
    try {
        & (Join-Path $scriptDirectory 'Update-RetailSupportability.ps1') `
            -SourceWorkbookPath $SourceWorkbookPath `
            -DestinationWorkbookPath $RetailDestinationWorkbookPath `
            -AsOfDate $AsOfDate
        break
    }
    catch {
        if ($retailAttempt -eq 2 -or
            $_.Exception.Data['RetailRetryAllowed'] -ne $true) {
            throw $_
        }
        Write-Warning (
            "Retail failed before saving and its Excel process has exited. " +
            "Retrying Retail once; CMMR will not be rerun.`n" +
            $_.ErrorDetails.Message
        )
    }
}

Write-Host 'CMMR and Retail supportability report refresh succeeded.'
