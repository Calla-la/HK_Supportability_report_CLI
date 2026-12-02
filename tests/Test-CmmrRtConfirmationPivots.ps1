$ErrorActionPreference = 'Stop'

$scriptPath = Join-Path $PSScriptRoot '..\scripts\Update-CmmrRt.ps1'
$tokens = $null
$parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile(
    $scriptPath, [ref]$tokens, [ref]$parseErrors
)
if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
foreach ($name in @('Update-ConfirmationPivots', 'Release-ComObject')) {
    $definition = $ast.Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and
            $node.Name -eq $name
    }, $true)
    if ($null -eq $definition) { throw "Function not found: $name" }
    Invoke-Expression $definition.Extent.Text
}

function New-TestPivot([string]$Name) {
    $pivot = [pscustomobject]@{
        Name = $Name
        Cache = [pscustomobject]@{ SourceType = 1; SourceData = '#REF!' }
        PreserveFormatting = $false
        HasAutoFormat = $true
        RefreshCount = 0
        Result = $true
        Fail = $false
        Filter = 'Existing selection'
    }
    $pivot | Add-Member ScriptMethod PivotCache { return $this.Cache }
    $pivot | Add-Member ScriptMethod RefreshTable {
        if ($this.Cache.SourceData -eq '#REF!') { throw 'Deleted source was not rebound.' }
        if (-not $this.PreserveFormatting -or $this.HasAutoFormat) {
            throw 'Formatting was not protected during refresh.'
        }
        $this.RefreshCount++
        if ($this.Fail) { throw 'Simulated refresh failure' }
        return $this.Result
    }
    return $pivot
}

function New-TestBook {
    $sheets = @{}
    foreach ($name in @('CMMR pvt', 'RT pvt', 'HK OOR Pivot', 'IB PO pvt')) {
        $collection = [pscustomobject]@{ Items = @((New-TestPivot $name)); Count = 1 }
        $collection | Add-Member ScriptMethod Item { param($index) return $this.Items[$index - 1] }
        $sheet = [pscustomobject]@{ Pivots = $collection }
        $sheet | Add-Member ScriptMethod PivotTables { return $this.Pivots }
        $sheets[$name] = $sheet
    }
    $worksheets = [pscustomobject]@{ Sheets = $sheets }
    $worksheets | Add-Member ScriptMethod Item {
        param($name)
        if (-not $this.Sheets.ContainsKey($name)) { throw "Missing worksheet: $name" }
        return $this.Sheets[$name]
    }
    return [pscustomobject]@{ Worksheets = $worksheets }
}

$book = New-TestBook
$extra = New-TestPivot 'Second CMMR pivot'
$book.Worksheets.Sheets['CMMR pvt'].Pivots.Items += $extra
$book.Worksheets.Sheets['CMMR pvt'].Pivots.Count = 2
Update-ConfirmationPivots $book
foreach ($name in @('CMMR pvt', 'RT pvt', 'HK OOR Pivot', 'IB PO pvt')) {
    foreach ($pivot in $book.Worksheets.Sheets[$name].Pivots.Items) {
        $expectedCount = if ($name -in @('CMMR pvt', 'RT pvt')) { 1 } else { 0 }
        if ($pivot.RefreshCount -ne $expectedCount) { throw "Wrong refresh count for $name." }
        if ($pivot.PreserveFormatting -or -not $pivot.HasAutoFormat -or
            $pivot.Filter -ne 'Existing selection') {
            throw "Existing settings changed for $name."
        }
        if ($expectedCount) {
            $prefix = $name.Split(' ')[0]
            if ($pivot.Cache.SourceData -ne "'$prefix confirmation'!C1:C76") {
                throw "Wrong local source for $name."
            }
        }
    }
}

foreach ($failure in @('FalseResult', 'Exception', 'UnsupportedSource', 'NoPivots', 'MissingSheet')) {
    $book = New-TestBook
    $pivot = $book.Worksheets.Sheets['CMMR pvt'].Pivots.Items[0]
    switch ($failure) {
        'FalseResult' { $pivot.Result = $false }
        'Exception' { $pivot.Fail = $true }
        'UnsupportedSource' { $pivot.Cache.SourceType = 2 }
        'NoPivots' { $book.Worksheets.Sheets['CMMR pvt'].Pivots.Count = 0 }
        'MissingSheet' { $book.Worksheets.Sheets.Remove('CMMR pvt') }
    }
    $caught = $null
    try { Update-ConfirmationPivots $book } catch { $caught = $_ }
    if ($null -eq $caught -or $caught.Exception.Message -notmatch 'CMMR pvt') {
        throw "Failure was not reported with worksheet context: $failure"
    }
    if ($pivot.PreserveFormatting -or -not $pivot.HasAutoFormat) {
        throw "Formatting settings were not restored after $failure."
    }
    if ($book.Worksheets.Sheets['RT pvt'].Pivots.Items[0].RefreshCount -ne 0) {
        throw "Refresh continued after $failure."
    }
}

$body = $ast.EndBlock.Statements | Where-Object {
    $_ -is [Management.Automation.Language.TryStatementAst]
} | Select-Object -Last 1
$text = $body.Extent.Text
$copyPosition = $text.IndexOf('$rtOorWorksheet.Copy(')
$refreshPosition = $text.IndexOf('Update-ConfirmationPivots -Workbook $workbook')
$savePosition = $text.IndexOf('Save-WorkbookWithRetry', $copyPosition)
if ($copyPosition -lt 0 -or $refreshPosition -le $copyPosition -or
    $savePosition -le $refreshPosition) {
    throw 'Confirmation pivots must refresh after both sheet copies and before saving.'
}

Write-Output 'Confirmation pivot regression tests passed.'
