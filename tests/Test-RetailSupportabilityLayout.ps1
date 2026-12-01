$ErrorActionPreference = 'Stop'

class RetailLayoutTestRange {
    [string]$Address
    [object]$Value2
    [object]$Formula2
    [bool]$MergeCells = $false
    [string]$NumberFormat = ''

    RetailLayoutTestRange([string]$address) { $this.Address = $address }
    [void] ClearContents() { $this.Value2 = $null }
}

class RetailLayoutTestCells {
    [hashtable]$Items = @{}

    [RetailLayoutTestRange] Item([int]$row, [int]$column) {
        $key = "$row,$column"
        if (-not $this.Items.ContainsKey($key)) {
            $this.Items[$key] = [RetailLayoutTestRange]::new($key)
        }
        return $this.Items[$key]
    }
}

class RetailLayoutTestSheet {
    [string]$Name
    [int]$ProductColumn
    [hashtable]$Ranges = @{}
    [RetailLayoutTestCells]$Cells = [RetailLayoutTestCells]::new()
    [Collections.Generic.List[string]]$Writes =
        [Collections.Generic.List[string]]::new()

    [RetailLayoutTestRange] Range([string]$address) {
        if (-not $this.Ranges.ContainsKey($address)) {
            $range = [RetailLayoutTestRange]::new($address)
            $range.Value2 = [object[,]]::new(3, 105)
            $this.Ranges[$address] = $range
        }
        return $this.Ranges[$address]
    }
}

class RetailLayoutTestSheets {
    [hashtable]$Items = @{}

    [RetailLayoutTestSheet] Item([string]$name) {
        if (-not $this.Items.ContainsKey($name)) {
            throw "Unexpected worksheet access: $name"
        }
        return $this.Items[$name]
    }
}

class RetailLayoutTestWorkbook {
    [RetailLayoutTestSheets]$Worksheets = [RetailLayoutTestSheets]::new()
    [int]$SaveCount

    [void] Save() { $this.SaveCount++ }
}

$scriptPath = Join-Path $PSScriptRoot '..\scripts\Update-RetailSupportability.ps1'
$tokens = $null
$parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile(
    $scriptPath, [ref]$tokens, [ref]$parseErrors
)
if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
foreach ($definition in $ast.FindAll({
    param($node)
    $node -is [Management.Automation.Language.FunctionDefinitionAst]
}, $false)) {
    Invoke-Expression $definition.Extent.Text
}
$layoutAssignments = $ast.EndBlock.Statements | Where-Object {
    $_ -is [Management.Automation.Language.AssignmentStatementAst] -and
    $_.Left.VariablePath.UserPath -in @(
        'targetLayout', 'monthlyColumns', 'openOrderColumns'
    )
}
$configureLayout = [scriptblock]::Create(
    (($layoutAssignments | ForEach-Object { $_.Extent.Text }) -join "`n")
)
$refreshTry = $ast.EndBlock.Statements | Where-Object {
    $_ -is [Management.Automation.Language.TryStatementAst]
} | Select-Object -First 1
$firstReportStatement = $refreshTry.Body.Statements | Where-Object {
    $_.Extent.Text -match '^\$oorSheet\s*='
} | Select-Object -First 1
if ($layoutAssignments.Count -ne 3 -or $null -eq $firstReportStatement) {
    throw 'The Retail refresh test could not locate the report execution block.'
}
$refreshBody = [scriptblock]::Create(
    (($refreshTry.Body.Statements | Where-Object {
        $_.Extent.StartOffset -ge $firstReportStatement.Extent.StartOffset
    } | ForEach-Object { $_.Extent.Text }) -join "`n")
)

function New-TestExcelArray([int]$Rows, [int]$Columns) {
    return ,([Array]::CreateInstance(
        [object], [int[]]@($Rows, $Columns), [int[]]@(1, 1)
    ))
}

$soldToParty = '5395802'
function Test-RetailDsSource([int]$SkuColumn) {
    $dsValues = New-TestExcelArray 13 22
    $dsValues[8, $SkuColumn] = 'SKU'
    $dsValues[8, 17] = 5395802
    $dsValues[8, 18] = '5395800'
    $dsValues[8, 20] = '05395802'
    $dsValues[8, 21] = '5395802'
    $dsValues[8, 22] = '5395802'
    $dsValues[9, 16] = 100
    $dsValues[9, $SkuColumn] = 'SKU-A'
    $dsValues[9, 17] = 2
    $dsValues[9, 18] = 100
    $dsValues[9, 20] = 3
    $dsValues[9, 21] = 200
    $dsValues[9, 22] = 300
    $dsValues[10, $SkuColumn] = ' sku-a '
    $dsValues[10, 17] = 4
    $dsValues[11, $SkuColumn] = 'SKU-B'
    $dsValues[11, 18] = 500
    $dsValues[12, $SkuColumn] = 'Grand Total'
    $dsValues[12, 17] = 999
    $dsValues[13, 17] = 999
    $dsTotals = Get-OpenOrderTotal -Values $dsValues -LastRow 13
    if ($dsTotals.Count -ne 2 -or
        (Get-MapValue -Map $dsTotals -Key 'SKU-A') -ne 9 -or
        (Get-MapValue -Map $dsTotals -Key 'SKU-B') -ne 0 -or
        (Get-MapValue -Map $dsTotals -Key 'SKU-MISSING') -ne 0) {
        throw 'Retail DS open orders must sum only SoldTo 5395802 in N:T by SKU, excluding totals and blank SKUs.'
    }
    $dsValues[8, 17] = $null
    $dsValues[8, 20] = $null
    $warnings = @()
    $dsTotals = Get-OpenOrderTotal -Values $dsValues -LastRow 13 `
        -WarningVariable warnings -WarningAction SilentlyContinue
    $missingQuantity = Get-MapValue -Map $dsTotals -Key 'SKU-A'
    if ($dsTotals.Count -ne 0 -or $missingQuantity -isnot [double] -or
        $missingQuantity -ne 0 -or
        $warnings.Count -ne 1 -or
        [string]$warnings[0] -notlike '*5395802*numeric zero*') {
        throw 'Missing SoldTo in N:T must warn and produce numeric zero, ignoring U:V.'
    }
    $dsValues[8, $SkuColumn] = $null
    try {
        Get-OpenOrderTotal -Values $dsValues -LastRow 13
        throw 'A missing SKU header was silently accepted.'
    }
    catch {
        if ($_.Exception.Message -notlike 'HK OOR pivot N:T is missing*SKU*') {
            throw
        }
    }
}
Test-RetailDsSource -SkuColumn 15
Test-RetailDsSource -SkuColumn 16

function Get-LastDataRow($Worksheet, [int]$Column) {
    if ($Worksheet.Name -eq 'Destination') {
        if ($Column -ne $Worksheet.ProductColumn) {
            throw "Product matching used the wrong column: $Column"
        }
        return 5
    }
    if ($Worksheet.Name -eq 'Retail INV') { return 4 }
    return 2
}

function New-TestStockSheet {
    $sheet = [RetailLayoutTestSheet]::new()
    $sheet.Name = 'Retail INV'
    $sheet.Cells.Item(1, 1).Value2 = 'Material'
    $values = New-TestExcelArray 4 10
    $values[1, 1] = 'Material'
    $values[2, 1] = 'sku-a'
    $values[2, 10] = 31
    $values[3, 1] = 'SKU-A'
    $values[3, 10] = 99
    $values[4, 1] = 'SKU-OTHER'
    $values[4, 10] = 17
    $sheet.Range('A1:J4').Value2 = $values
    return $sheet
}

function Get-OpenOrderTotal($Values, $LastRow) {
    return @{'SKU-A' = 5}
}

function Get-WeeklyOpenOrders($Values, $LastRow, $RunDate) {
    return [pscustomobject]@{
        Current = @{'SKU-A' = 7}
        Future = @([pscustomobject]@{
            Friday = [datetime]'2026-11-06'
            Values = @{'SKU-A' = 11}
        })
    }
}

function Get-MonthlyActuals($Values, $LastRow) {
    return [pscustomobject]@{
        Months = @('Oct', 'Nov')
        Maps = @{Oct = @{'SKU-A' = 17}; Nov = @{'SKU-A' = 19}}
    }
}

function Get-WeeklyActuals($Values, $LastRow, $RunDate) {
    return [pscustomobject]@{
        Values = @{'SKU-A' = 23}
        StartDate = [datetime]'2026-10-19'
        EndDate = [datetime]'2026-10-25'
    }
}

function Get-RowVisibilityRuns($Worksheet, $StartRow, $EndRow) {
    return [pscustomobject]@{StartRow = $StartRow; EndRow = $EndRow}
}

function Set-RangeValues($Worksheet, $Range, $Values, $RowRuns, $Context) {
    $output = New-TestExcelArray $Values.GetLength(0) $Values.GetLength(1)
    for ($r = 0; $r -lt $Values.GetLength(0); $r++) {
        for ($c = 0; $c -lt $Values.GetLength(1); $c++) {
            $output[($r + 1), ($c + 1)] = $Values[$r, $c]
        }
    }
    $Range.Value2 = $output
    $Worksheet.Writes.Add($Range.Address)
}

function Test-RetailLayout(
    [bool]$Unified,
    [bool]$InvalidHeader = $false,
    [bool]$DsOnly = $false
) {
    $DsOpenOrdersOnly = $DsOnly
    $sameWorkbook = $Unified
    $DestinationSheetName = if ($Unified) {
        'Retail supportability'
    }
    else { 'Supportability' }
    $targetStartRow = 4
    $AsOfDate = [datetime]'2026-10-29'
    $excel = [pscustomobject]@{Calculation = -4135}
    $sourceWorkbook = [RetailLayoutTestWorkbook]::new()
    $destinationWorkbook = if ($Unified) { $sourceWorkbook }
        else { [RetailLayoutTestWorkbook]::new() }
    $destination = [RetailLayoutTestSheet]::new()
    $destination.Name = 'Destination'
    $destination.ProductColumn = if ($Unified) { 14 } else { 16 }
    $productColumn = if ($Unified) { 'N' } else { 'P' }
    $productHeader = $destination.Cells.Item(3, $destination.ProductColumn)
    $productHeader.Value2 = if ($InvalidHeader) { 'Wrong layout' }
        else { 'Product ID' }
    $products = New-TestExcelArray 2 1
    $products[1, 1] = 'SKU-A'
    $products[2, 1] = 'SKU-MISSING'
    $destination.Range("${productColumn}4:${productColumn}5").Value2 = $products
    $destination.Cells.Item(1, 2).Value2 = '=SUBTOTAL(9,B6:B1048576)'
    $currentHeaderColumn = if ($Unified) { 30 } else { 46 }
    $futureHeaderColumn = $currentHeaderColumn + 1
    $destination.Cells.Item(3, $currentHeaderColumn).Value2 = 'Keep current header'
    for ($i = 0; $i -lt 7; $i++) {
        $destination.Cells.Item(3, $futureHeaderColumn + $i).Value2 = 'Old date'
    }
    $destination.Range('BN96:BP98').Value2 = 'Keep existing formulas'
    $destination.Range('CF4:CO5').Value2 = 'Keep former inventory cells'
    $destination.Range('AL4:AL5').Value2 = 'Keep AL formulas'
    $destination.Range('AL4:AL5').NumberFormat = '0.00'
    $destinationWorkbook.Worksheets.Items[$DestinationSheetName] = $destination
    $sourceSheets = if ($DsOnly) { @('HK OOR Pivot') }
        else { @('HK OOR Pivot', 'DDR pivot') }
    foreach ($name in $sourceSheets) {
        $sourceWorkbook.Worksheets.Items[$name] = [RetailLayoutTestSheet]::new()
    }
    $destination.Cells.Item(3, 54).Value2 = 'Keep BB header'
    $destination.Cells.Item(4, 54).Formula2 = '=KEEP_LEGACY_BB()'
    $destination.Cells.Item(4, 54).Value2 = 31
    $destination.Cells.Item(5, 54).Value2 = 0
    $destination.Cells.Item(4, 54).NumberFormat = '#'
    $destination.Cells.Item(5, 54).NumberFormat = '#'
    if ($Unified -and -not $DsOnly) {
        $sourceWorkbook.Worksheets.Items['Retail INV'] = New-TestStockSheet
    }
    . $configureLayout
    if ($InvalidHeader) {
        try {
            . $refreshBody
            throw 'An invalid destination layout was accepted.'
        }
        catch {
            if ($_.Exception.Message -notlike '*expected Product ID in N3*') {
                throw
            }
        }
        if ($destination.Writes.Count -or $destinationWorkbook.SaveCount) {
            throw 'The invalid layout was modified or saved.'
        }
        return
    }
    . $refreshBody
    $dsAddress = if ($Unified) { 'AC4:AC5' } else { 'AS4:AS5' }
    $expectedDsFormat = if ($Unified) { '#,##0;-#,##0;;@' } else { '' }
    if ($destination.Range($dsAddress).NumberFormat -ne $expectedDsFormat -or
        $destination.Range('AL4:AL5').Value2 -ne 'Keep AL formulas' -or
        $destination.Range('AL4:AL5').NumberFormat -ne '0.00') {
        throw 'AC zeros must display blank in the unified report without changing AL or legacy formats.'
    }
    if ($DsOnly) {
        $dsAddress = if ($Unified) { 'AC4:AC5' } else { 'AS4:AS5' }
        $values = $destination.Range($dsAddress).Value2
        if (($destination.Writes -join ',') -ne $dsAddress -or
            $values[1, 1] -ne 5 -or $values[2, 1] -ne 0) {
            throw 'DS-only refresh must write only the matched DS order column.'
        }
        if ($destinationWorkbook.SaveCount -ne 1 -or
            $excel.Calculation -ne -4105 -or
            $destination.Cells.Item(4, 54).Formula2 -ne '=KEEP_LEGACY_BB()' -or
            $destination.Cells.Item(1, 2).Value2 -ne '=SUBTOTAL(9,B6:B1048576)' -or
            $destination.Cells.Item(3, $futureHeaderColumn).Value2 -ne 'Old date') {
            throw 'DS-only refresh changed unrelated cells or did not save once with Automatic calculation.'
        }
        return
    }
    $monthlyAddress = if ($Unified) { 'P4:R5' } else { 'U4:W5' }
    $orderAddress = if ($Unified) { 'AC4:AK5' } else { 'AS4:BA5' }
    $actualAddress = if ($Unified) { 'BA4:BA5' } else { 'BT4:BT5' }
    $expectedWrites = @($monthlyAddress, $orderAddress, $actualAddress)
    if (($destination.Writes -join ',') -ne ($expectedWrites -join ',')) {
        throw "Unexpected destination writes: $($destination.Writes -join ',')"
    }
    $monthlyValues = $destination.Range($monthlyAddress).Value2
    $orderValues = $destination.Range($orderAddress).Value2
    $actualValues = $destination.Range($actualAddress).Value2
    if ($monthlyValues[1, 1] -ne 17 -or $monthlyValues[1, 2] -ne 19 -or
        $monthlyValues[1, 3] -ne 0 -or $orderValues[1, 1] -ne 5 -or
        $orderValues[1, 2] -ne 7 -or $orderValues[1, 3] -ne 11 -or
        $actualValues[1, 1] -ne 23) {
        throw 'Matched product values were not written to the correct fields.'
    }
    foreach ($address in @($monthlyAddress, $orderAddress, $actualAddress)) {
        $written = $destination.Range($address).Value2
        for ($c = 1; $c -le $written.GetLength(1); $c++) {
            if ($written[2, $c] -ne 0) { throw 'Unmatched product did not receive zero.' }
        }
    }
    for ($i = 0; $i -lt 7; $i++) {
        $header = $destination.Cells.Item(3, $futureHeaderColumn + $i)
        if ($i -eq 0) {
            if ($header.Value2 -ne ([datetime]'2026-11-06').ToOADate() -or
                $header.NumberFormat -ne 'mm/dd') {
                throw 'The future weekly header was not moved with its data.'
            }
        }
        elseif ($null -ne $header.Value2) { throw 'An unused future header was not cleared.' }
    }
    if ($destination.Cells.Item(1, 2).Value2 -ne '=SUBTOTAL(9,B6:B1048576)' -or
        $destination.Cells.Item(3, $currentHeaderColumn).Value2 -ne 'Keep current header' -or
        $destination.Range('BN96:BP98').Value2 -ne 'Keep existing formulas' -or
        $destination.Range('CF4:CO5').Value2 -ne 'Keep former inventory cells') {
        throw 'An unrelated formula or protected header was changed.'
    }
    if ($destinationWorkbook.SaveCount -ne 1 -or $excel.Calculation -ne -4105) {
        throw 'The destination was not saved once with Automatic calculation.'
    }
    if ($destination.Cells.Item(3, 54).Value2 -ne 'Keep BB header') {
        throw 'The BB header changed.'
    }
    if ($Unified) {
        foreach ($row in 4..5) {
            $expected = '=XLOOKUP(N{0},INDIRECT("''Retail INV''!A:A"),INDIRECT("''Retail INV''!J:J"),0)' -f $row
            if ($destination.Cells.Item($row, 54).Formula2 -cne $expected -or
                $destination.Cells.Item($row, 54).NumberFormat -ne '#') {
                throw 'The compact BB lookup formula or formatting is incorrect.'
            }
        }
        if ($stockLookups.Count -ne 2 -or $stockLookups[0].Expected -ne 31 -or
            $stockLookups[1].Expected -ne 0) {
            throw 'The BB lookup must use the first case-insensitive match or zero.'
        }
    }
    elseif ($destination.Cells.Item(4, 54).Formula2 -ne '=KEEP_LEGACY_BB()') {
        throw 'The separate legacy report BB formula changed.'
    }
}

Test-RetailLayout -Unified $true
Test-RetailLayout -Unified $false
Test-RetailLayout -Unified $true -InvalidHeader $true
Test-RetailLayout -Unified $true -DsOnly $true
Test-RetailLayout -Unified $false -DsOnly $true

$target = [RetailLayoutTestSheet]::new()
$source = New-TestStockSheet
$products = New-TestExcelArray 3 1
$products[1, 1] = 'SKU-A'
$products[3, 1] = 'SKU-MISSING'
$target.Cells.Item(4, 54).Value2 = 31
$target.Cells.Item(5, 54).Formula2 = '=KEEP_BLANK_PRODUCT_ROW()'
$target.Cells.Item(6, 54).Value2 = 0
$checks = @(Set-RetailStockLookup -Worksheet $target `
    -SourceWorksheet $source -ProductValues $products -StartRow 4)
Assert-RetailStockLookup -Worksheet $target -Checks $checks
if ($checks.Count -ne 2 -or $checks[1].Row -ne 6 -or
    $target.Cells.Item(5, 54).Formula2 -ne '=KEEP_BLANK_PRODUCT_ROW()') {
    throw 'Blank product rows must be preserved without shifting the lookup rows.'
}
foreach ($change in @('Formula2', 'Value2', 'NumberFormat')) {
    $cell = $target.Cells.Item(4, 54)
    $original = $cell.$change
    $cell.$change = if ($change -eq 'Value2') { 99 } else { 'Incorrect' }
    try {
        Assert-RetailStockLookup -Worksheet $target -Checks $checks
        throw "BB validation accepted an incorrect $change."
    }
    catch {
        if ($_.Exception.Message -notlike '*Retail BB4*') { throw }
    }
    finally { $cell.$change = $original }
}
$source.Cells.Item(1, 1).Value2 = 'Wrong header'
try {
    Set-RetailStockLookup -Worksheet $target -SourceWorksheet $source `
        -ProductValues $products -StartRow 4
    throw 'An invalid inventory header was accepted.'
}
catch {
    if ($_.Exception.Message -notlike '*expected Material in A1*') { throw }
}
Write-Output 'Retail layout regression tests passed.'
