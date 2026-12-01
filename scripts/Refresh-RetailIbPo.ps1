[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$WorkbookPath,
    [datetime]$AsOfDate = (Get-Date)
)

$ErrorActionPreference = 'Stop'

foreach ($file in @('Update-CmmrSupportability.ps1', 'Refresh-HkIbPo.ps1')) {
    $tokens = $null
    $parseErrors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $PSScriptRoot $file), [ref]$tokens, [ref]$parseErrors
    )
    if ($parseErrors.Count) { throw ($parseErrors.Message -join '; ') }
    $names = if ($file -eq 'Update-CmmrSupportability.ps1') {
        @('Release-ComObject', 'Register-CmmrExcelComFilter', 'Invoke-ExcelComRetry',
          'Get-NormalizedKey', 'ConvertTo-Number', 'Get-LastDataRow',
          'Get-RowVisibilityRuns', 'Get-ColumnVisibilityRuns', 'Set-RangeValues')
    } else {
        @('Get-CmmrHkWeekly', 'Get-IbPoWeeklyPlan', 'Get-IbPoDsPlan',
          'Assert-IbPoValues', 'Get-IbPoZeroBlankFormat', 'Get-IbPoCellFormats',
          'Get-IbPoProtection')
    }
    foreach ($name in $names) {
        $node = $ast.Find({
            param($n)
            $n -is [Management.Automation.Language.FunctionDefinitionAst] -and
            $n.Name -eq $name
        }, $true)
        if ($null -eq $node) { throw "Required helper missing: $file $name" }
        . ([scriptblock]::Create($node.Extent.Text))
    }
}

function Invoke-RetailAllSkuRead {
    param([object]$Field, [scriptblock]$Read)

    $filters = $null
    $items = $null
    $selection = @{}
    $changed = $false
    try {
        $filters = $Field.PivotFilters
        if ($filters.Count -ne 0) {
            throw 'RT pvt SKU has label/value filters; manual SKU expansion cannot safely restore them.'
        }
        Release-ComObject $filters
        $filters = $null
        $items = $Field.PivotItems()
        foreach ($item in $items) {
            try { $selection[[string]$item.Name] = [bool]$item.Visible }
            finally { Release-ComObject $item }
        }
        if ($selection.Count -eq 0 -or -not ($selection.Values -contains $true)) {
            throw 'RT pvt SKU has no visible items.'
        }
        if (-not $Field.AllItemsVisible) {
            $changed = $true
            $Field.ClearManualFilter()
            if (-not $Field.AllItemsVisible) { throw 'RT pvt SKU filter did not expand to all items.' }
        }
        $result = & $Read
        return ,$result
    }
    finally {
        if ($changed) {
            # Start with all items visible so Excel never has to hide its last item.
            $Field.ClearManualFilter()
            foreach ($item in $items) {
                try {
                    $name = [string]$item.Name
                    if (-not $selection.ContainsKey($name)) { throw "RT pvt SKU item changed: $name" }
                    if (-not $selection[$name]) { $item.Visible = $false }
                }
                finally { Release-ComObject $item }
            }
            foreach ($item in $items) {
                try {
                    if ([bool]$item.Visible -ne $selection[[string]$item.Name]) {
                        throw "RT pvt SKU filter restoration failed: $($item.Name)"
                    }
                }
                finally { Release-ComObject $item }
            }
        }
        Release-ComObject $items
        Release-ComObject $filters
    }
}

function Get-RetailIbPoPlan {
    param(
        [object[,]]$Confirmation,
        [object[,]]$Source,
        [object[,]]$Target,
        [datetime]$Date
    )
    if ($Target.GetLength(1) -lt 38) { throw 'Expected Retail target columns A:AL.' }
    # Adapt only read-only inputs; retain the accepted planners and their plant totals.
    $mapped = [Array]::CreateInstance(
        [object], [int[]]@($Target.GetLength(0), 22), [int[]]@(1, 1)
    )
    for ($row = 1; $row -le $Target.GetLength(0); $row++) {
        $mapped[$row, 12] = $Target[$row, 14]
        $mapped[$row, 20] = ConvertTo-Number $Target[$row, 29] "Retail supportability!AC$($row + 3)"
        $mapped[$row, 22] = ConvertTo-Number $Target[$row, 38] "Retail supportability!AL$($row + 3)"
    }
    $weekly = Get-IbPoWeeklyPlan $Confirmation $mapped $Date
    $ds = Get-IbPoDsPlan $Source $mapped $Date
    $values = New-Object 'object[,]' $Target.GetLength(0), 10
    $headers = New-Object 'object[,]' 1, 10
    for ($column = 0; $column -lt 5; $column++) {
        $headers[0, $column] = $weekly.Headers[0, $column]
        $headers[0, ($column + 5)] = $ds.Headers[0, $column]
        for ($row = 0; $row -lt $Target.GetLength(0); $row++) {
            $values[$row, $column] = $weekly.Values[$row, $column]
            $values[$row, ($column + 5)] = $ds.Values[$row, $column]
        }
    }
    return @{
        Values = $values; Headers = $headers
        WeeklyEligible = $weekly.Eligible; DsEligible = $ds.Eligible
        WeekCount = [math]::Min(5, $weekly.WeekCount)
    }
}

function Get-RetailIbPoProtection {
    param([object]$Workbook)
    $snapshot = Get-IbPoProtection $Workbook
    $sheet = $null
    $range = $null
    try {
        $sheet = $Workbook.Worksheets.Item('Retail supportability')
        $range = $sheet.UsedRange
        $snapshot['Retail supportability'].Format = Get-IbPoCellFormats `
            ([xml]$range.Value(11)) $range.Rows.Count $range.Columns.Count
    }
    finally {
        Release-ComObject $range
        Release-ComObject $sheet
    }
    return $snapshot
}

function Assert-RetailIbPoProtection {
    param(
        [hashtable]$Before, [hashtable]$After, [int]$LastRow,
        [hashtable]$NumberFormats = @{}
    )
    if ($Before.Count -ne $After.Count) { throw 'Worksheet count changed.' }
    foreach ($name in $Before.Keys) {
        if (-not $After.ContainsKey($name)) { throw "Worksheet missing: $name" }
        $a = $Before[$name]
        $b = $After[$name]
        if ($a.Address -ne $b.Address) { throw "Used range changed: $name" }
        $values = $a.Formula
        if ($values -is [array]) {
            for ($r = 1; $r -le $values.GetLength(0); $r++) {
                for ($c = 1; $c -le $values.GetLength(1); $c++) {
                    $row = $a.Row + $r - 1
                    $col = $a.Column + $c - 1
                    $allowed = $name -eq 'Retail supportability' -and
                        $row -ge 3 -and $row -le $LastRow -and $col -ge 39 -and $col -le 48
                    if (-not $allowed -and -not [object]::Equals(
                        ($values[$r, $c]), ($b.Formula[$r, $c]))) {
                        throw "Protected content changed: $name row $row column $col"
                    }
                }
            }
        } elseif (-not [object]::Equals($values, $b.Formula)) {
            throw "Protected content changed: $name"
        }
        if ($a.ContainsKey('Format')) {
            if ($a.Format.Count -ne $b.Format.Count) { throw "Formatting count changed: $name" }
            foreach ($key in $a.Format.Keys) {
                $old = $a.Format[$key]
                $new = $b.Format[$key]
                if ($null -eq $new -or $old.Other -ne $new.Other) {
                    throw "Cell formatting changed: $name $key"
                }
                if ($old.NumberFormat -ne $new.NumberFormat) {
                    $position = $key.Split(',')
                    $row = $a.Row + [int]$position[0] - 1
                    $col = $a.Column + [int]$position[1] - 1
                    if ($name -ne 'Retail supportability' -or
                        -not $NumberFormats.ContainsKey("$row,$col") -or
                        $new.NumberFormat -ne $NumberFormats["$row,$col"]) {
                        throw "Number format changed: $name $key"
                    }
                }
            }
        }
    }
}

function Assert-RetailIbPoWrites {
    param([object]$Worksheet, [object[]]$Writes)
    foreach ($write in $Writes) {
        $range = $null
        try {
            $range = $Worksheet.Range($write.Address)
            Assert-IbPoValues $range.Value2 $write.Values $write.Address
        }
        finally { Release-ComObject $range }
        for ($r = 0; $r -lt $write.Values.GetLength(0); $r++) {
            for ($c = 0; $c -lt 10; $c++) {
                if ($null -eq $write.Values[$r, $c] -or $write.Values[$r, $c] -ne 0) { continue }
                $cell = $Worksheet.Cells.Item(($write.Start + $r), (39 + $c))
                try {
                    if (-not [string]::IsNullOrEmpty([string]$cell.Text)) {
                        throw "Zero must display blank: Retail row $($write.Start + $r) column $(39 + $c)"
                    }
                }
                finally { Release-ComObject $cell }
            }
        }
    }
}

$path = (Resolve-Path -LiteralPath $WorkbookPath).Path
$excel = $null
$book = $null
$targetSheet = $null
$sourceSheet = $null
$confirmationSheet = $null
$pivotTables = $null
$pivot = $null
$skuField = $null
$range = $null
$process = $null
$saved = $false
try {
    if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
        throw 'Close Excel safely before running the Retail inbound refresh; no workbook was opened.'
    }
    Register-CmmrExcelComFilter
    if (-not ('RetailIbPoExcelProcess' -as [type])) {
        Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class RetailIbPoExcelProcess {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
}
'@
    }
    $excel = New-Object -ComObject Excel.Application
    $excelPid = [uint32]0
    [void][RetailIbPoExcelProcess]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    $process = [Diagnostics.Process]::GetProcessById($excelPid)
    [void]$process.Handle
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $excel.ScreenUpdating = $false
    # Discard transient pivot expansion, including its enlarged used range and styles.
    $book = $excel.Workbooks.Open($path, 0, $true)
    if ($book.Date1904) { throw '1904 date-system workbooks are not supported.' }
    $confirmationSheet = $book.Worksheets.Item('RT pvt')
    $pivotTables = $confirmationSheet.PivotTables()
    if ($pivotTables.Count -ne 1) { throw 'Expected exactly one RT pvt PivotTable.' }
    $pivot = $pivotTables.Item(1)
    $skuField = $pivot.PivotFields('SKU')
    if ($skuField.Orientation -ne 1) { throw 'Expected RT pvt SKU as a row field.' }
    $confirmation = Invoke-RetailAllSkuRead -Field $skuField -Read {
        $confirmationLast = Get-LastDataRow $confirmationSheet 1
        if ($confirmationLast -lt 6) { throw 'RT pvt source product data is missing.' }
        $readRange = $null
        try {
            $readRange = $confirmationSheet.Range("A1:BZ$confirmationLast")
            return ,$readRange.Value2
        }
        finally { Release-ComObject $readRange }
    }
    foreach ($item in @($skuField, $pivot, $pivotTables, $confirmationSheet)) {
        Release-ComObject $item
    }
    $skuField = $null; $pivot = $null; $pivotTables = $null; $confirmationSheet = $null
    $book.Close($false)
    Release-ComObject $book
    $book = $null
    $book = $excel.Workbooks.Open($path, 0, $false)
    if ($book.ReadOnly) { throw "Workbook is read-only: $path" }
    if ($book.Date1904) { throw '1904 date-system workbooks are not supported.' }
    $autoSaveWasOn = [bool]$book.AutoSaveOn
    if ($autoSaveWasOn) { $book.AutoSaveOn = $false }
    $protection = Get-RetailIbPoProtection $book
    $targetSheet = $book.Worksheets.Item('Retail supportability')
    $range = $targetSheet.Range('N3')
    try {
        if ($range.Value2 -ne 'Product ID') { throw 'Expected Retail supportability!N3 = Product ID.' }
    }
    finally { Release-ComObject $range; $range = $null }
    $last = Get-LastDataRow $targetSheet 14
    if ($last -lt 4) { throw 'Retail product data is missing.' }
    $range = $targetSheet.Range("A4:AL$last")
    try { $target = $range.Value2 }
    finally { Release-ComObject $range; $range = $null }
    $sourceSheet = $book.Worksheets.Item('IB PO pvt')
    $sourceLast = Get-LastDataRow $sourceSheet 79
    if ($sourceLast -lt 6) { throw 'Required inbound source product data is missing.' }
    $range = $sourceSheet.Range("CA1:DZ$sourceLast")
    try { $source = $range.Value2 }
    finally { Release-ComObject $range; $range = $null }
    $plan = Get-RetailIbPoPlan $confirmation $source $target $AsOfDate
    $writes = @(
        @{ Address = "AM4:AV$last"; Values = $plan.Values; Start = 4; End = $last },
        @{ Address = 'AM3:AV3'; Values = $plan.Headers; Start = 3; End = 3 }
    )
    foreach ($write in $writes) {
        $range = $targetSheet.Range($write.Address)
        try {
            $runs = @(Get-RowVisibilityRuns $targetSheet $write.Start $write.End)
            Set-RangeValues $targetSheet $range $write.Values $runs
            Assert-IbPoValues $range.Value2 $write.Values $write.Address
        }
        finally { Release-ComObject $range; $range = $null }
    }
    $numberFormats = @{}
    # Only missing DS dates may need the accepted zero-as-blank header format.
    for ($c = 5; $c -lt 10; $c++) {
        if ($plan.Headers[0, $c] -ne 0) { continue }
        $cell = $targetSheet.Cells.Item(3, (39 + $c))
        try {
            if (-not [string]::IsNullOrEmpty([string]$cell.Text)) {
                $cell.NumberFormat = Get-IbPoZeroBlankFormat ([string]$cell.NumberFormat)
                $serialized = Get-IbPoCellFormats ([xml]$cell.Value(11)) 1 1
                $numberFormats["3,$(39 + $c)"] = $serialized['1,1'].NumberFormat
            }
        }
        finally { Release-ComObject $cell }
    }
    Assert-RetailIbPoWrites $targetSheet $writes
    Invoke-ExcelComRetry -Context 'restore Automatic calculation' -Operation { $excel.Calculation = -4105 }
    Assert-RetailIbPoProtection $protection (Get-RetailIbPoProtection $book) $last $numberFormats
    $book.Save()
    $saved = $true
    if ($excel.Calculation -ne -4105) { throw 'Calculation must be Automatic.' }
    if ($autoSaveWasOn) { $book.AutoSaveOn = $true }
    foreach ($item in @($targetSheet, $sourceSheet, $confirmationSheet)) { Release-ComObject $item }
    $targetSheet = $null; $sourceSheet = $null; $confirmationSheet = $null
    $book.Close($false)
    Release-ComObject $book
    $book = $null
    $book = $excel.Workbooks.Open($path, 0, $true)
    $targetSheet = $book.Worksheets.Item('Retail supportability')
    Assert-RetailIbPoWrites $targetSheet $writes
    Assert-RetailIbPoProtection $protection (Get-RetailIbPoProtection $book) $last $numberFormats
    if ($excel.Calculation -ne -4105) { throw 'Persisted calculation must be Automatic.' }
    Write-Output "Retail AM:AQ: $($plan.WeeklyEligible) eligible rows; $($plan.WeekCount) selected weeks."
    Write-Output "Retail AR:AV: $($plan.DsEligible) eligible rows."
    foreach ($write in $writes) {
        if ($write.Start -ne 3) { continue }
        $labels = for ($c = 0; $c -lt 10; $c++) {
            $value = $write.Values[0, $c]
            if ($null -eq $value -or $value -eq 0) { '(blank)' }
            else { [datetime]::FromOADate($value).ToString('yyyy-MM-dd') }
        }
        Write-Output ("AM:AV headers: " + ($labels -join ', '))
    }
    Write-Output "Retail inbound saved and validated: $path (product rows 4:$last)."
}
catch {
    Write-Error -ErrorAction Continue ("Retail inbound failed; saved=$saved. " +
        $_.Exception.Message + "`n" + $_.ScriptStackTrace)
    throw
}
finally {
    Release-ComObject $range
    if ($null -ne $book) {
        try { $book.Close($false) } catch { Write-Warning "Workbook close failed: $($_.Exception.Message)" }
    }
    if ($null -ne $excel) {
        for ($attempt = 1; $attempt -le 2; $attempt++) {
            try { $excel.Quit() } catch { Write-Warning "Excel Quit attempt ${attempt}: $($_.Exception.Message)" }
            if ($null -eq $process -or $process.HasExited -or $process.WaitForExit(5000)) { break }
        }
    }
    foreach ($item in @($skuField, $pivot, $pivotTables, $targetSheet, $sourceSheet, $confirmationSheet, $book, $excel)) {
        Release-ComObject $item
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ('CmmrOleMessageFilter' -as [type]) { [CmmrOleMessageFilter]::Revoke() }
    if ($null -ne $process) {
        if (-not $process.HasExited -and -not $process.WaitForExit(30000)) {
            Write-Warning "Excel PID $excelPid remains after graceful Quit; not force-terminated."
        }
        $process.Dispose()
    }
}
