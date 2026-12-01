$ErrorActionPreference = 'Stop'

class CmmrLayoutTestSheet {
    [hashtable]$Ranges = @{}

    [object] Range([string]$address) {
        if (-not $this.Ranges.ContainsKey($address)) {
            $this.Ranges[$address] = [pscustomobject]@{
                Address = $address
                Value2 = $null
                NumberFormat = '#,##0'
            }
        }
        return $this.Ranges[$address]
    }
}

$scriptPath = Join-Path $PSScriptRoot '..\scripts\Update-CmmrSupportability.ps1'
$tokens = $null
$parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile(
    $scriptPath, [ref]$tokens, [ref]$parseErrors
)
if ($parseErrors.Count) { throw ($parseErrors | Out-String) }

$layoutAssignments = @($ast.EndBlock.Statements | Where-Object {
    $_ -is [Management.Automation.Language.AssignmentStatementAst] -and
    $_.Left.VariablePath.UserPath -in @(
        'monthlyColumns', 'openOrderColumns', 'stockWeeklyColumns'
    )
})
$refreshTry = $ast.EndBlock.Statements | Where-Object {
    $_ -is [Management.Automation.Language.TryStatementAst]
} | Select-Object -First 1
$rangeStatements = @($refreshTry.Body.Statements | Where-Object {
    $_ -is [Management.Automation.Language.IfStatementAst] -and
    $_.Extent.Text -match '\$(monthlyTarget|openOrderTarget|stockWeeklyTarget)'
})
if ($layoutAssignments.Count -ne 3 -or $rangeStatements.Count -ne 10) {
    throw 'Could not locate the CMMR layout, write, and validation blocks.'
}
$configureLayout = [scriptblock]::Create(
    (($layoutAssignments | ForEach-Object { $_.Extent.Text }) -join "`n")
)
$writeAndValidate = [scriptblock]::Create(
    (($rangeStatements | ForEach-Object { $_.Extent.Text }) -join "`n")
)

function Set-RangeValues($Worksheet, $Range, $Values, $RowRuns) {
    $Range.Value2 = $Values
    $writes.Add($Range.Address)
}

function Assert-ArrayValues($Actual, $Expected, $RangeName) {
    if (-not [object]::ReferenceEquals($Actual, $Expected)) {
        throw "Unexpected payload for $RangeName"
    }
    $validated.Add($RangeName)
}

foreach ($mode in @('Full', 'MonthlyOnly', 'OpenOrdersOnly', 'InventoryOnly', 'WeeklyOnly', 'UOnly')) {
$UOnly = $mode -eq 'UOnly'
$MonthlyOnly = $mode -eq 'MonthlyOnly'
$OpenOrdersOnly = $mode -eq 'OpenOrdersOnly' -or $UOnly
$InventoryOnly = $mode -eq 'InventoryOnly'
$WeeklyOnly = $mode -eq 'WeeklyOnly'
foreach ($unified in @($true, $false)) {
        if ($UOnly -and -not $unified) { continue }
        $sameWorkbook = $unified
        $DestinationSheetName = if ($unified) {
            'CMMR Supportability'
        } else { 'Supportability' }
        $targetStartRow = 4
        $targetLastRow = 5
        $targetSheet = [CmmrLayoutTestSheet]::new()
        $writes = [Collections.Generic.List[string]]::new()
        $validated = [Collections.Generic.List[string]]::new()
        $rowRuns = @()
        $monthlyOutput = [object[,]]::new(2, 3)
        $openOrderOutput = [object[,]]::new(2, $(if ($UOnly) { 1 } else { 4 }))
        $stockWeeklyOutput = [object[,]]::new(
            2, $(if ($InventoryOnly -or $WeeklyOnly) { 1 } else { 2 })
        )
        $monthlyOutput[0, 0] = 10
        $monthlyOutput[0, 1] = 11
        $monthlyOutput[0, 2] = 12
        $openOrderOutput[0, 0] = 100
        if (-not $UOnly) {
            $openOrderOutput[0, 1] = 200
            $openOrderOutput[0, 2] = 300
            $openOrderOutput[0, 3] = 400
        }
        $stockWeeklyOutput[0, 0] = 500
        if (-not $InventoryOnly -and -not $WeeklyOnly) {
            $stockWeeklyOutput[0, 1] = 600
        }

        . $configureLayout
        . $writeAndValidate

        $expectedAddresses = if ($unified) {
            @('N4:P5', 'R4:U5', 'AK4:AL5')
        } else { @('O4:Q5', 'S4:V5', 'AM4:AN5') }
        $expectedLabels = if ($unified) {
            @('N:P', 'R:U', 'AK:AL')
        } else { @('O:Q', 'S:V', 'AM:AN') }
        if ($UOnly) {
            $expectedAddresses = @('U4:U5')
            $expectedLabels = @('U:U')
        } elseif ($MonthlyOnly) {
            $expectedAddresses = @($expectedAddresses[0])
            $expectedLabels = @($expectedLabels[0])
        } elseif ($OpenOrdersOnly) {
            $expectedAddresses = @($expectedAddresses[1])
            $expectedLabels = @($expectedLabels[1])
        } elseif ($InventoryOnly) {
            $expectedAddresses = if ($unified) { @('AK4:AK5') } else { @('AM4:AM5') }
            $expectedLabels = if ($unified) { @('AK:AK') } else { @('AM:AM') }
        } elseif ($WeeklyOnly) {
            $expectedAddresses = if ($unified) { @('AL4:AL5') } else { @('AN4:AN5') }
            $expectedLabels = if ($unified) { @('AL:AL') } else { @('AN:AN') }
        }
        if (($writes -join ',') -ne ($expectedAddresses -join ',')) {
            throw "Incorrect destination writes: $($writes -join ',')"
        }
        $expectedValidation = $expectedLabels | ForEach-Object {
            "$DestinationSheetName $_"
        }
        if ($UOnly) { $expectedValidation = @($expectedValidation) * 2 }
        if (($validated -join ',') -ne ($expectedValidation -join ',')) {
            throw "Incorrect validation labels: $($validated -join ',')"
        }
        if ($targetSheet.Ranges.Count -ne $expectedAddresses.Count) {
            throw 'Unexpected destination range access.'
        }
        $expectedMonthlyFormat = if ($unified) {
            '#,##0;-#,##0;;@'
        } else { '#,##0' }
        if (-not $OpenOrdersOnly -and -not $InventoryOnly -and -not $WeeklyOnly -and
            $monthlyTarget.NumberFormat -ne $expectedMonthlyFormat) {
            throw 'Monthly zero-display formatting changed the wrong destination.'
    }
    }
}

foreach ($definition in $ast.FindAll({
    param($node)
    $node -is [Management.Automation.Language.FunctionDefinitionAst] -and
    $node.Name -in @(
        'Get-NormalizedKey', 'Get-NormalizedSoldTo', 'ConvertTo-Number',
        'Add-ToMap', 'Get-DisplayedMonth', 'Get-MonthlyActuals', 'Get-MapValue',
        'Get-PivotBlockTotals'
    )
}, $false)) {
    Invoke-Expression $definition.Extent.Text
}
$uMapping = $ast.Find({
    param($node)
    $node -is [Management.Automation.Language.IfStatementAst] -and
    $node.Extent.Text -match '^if \(\$UOnly\)' -and
    $node.Extent.Text -match '\$openOrderOutput\[\$outputRow, 0\]'
}, $false)
if ($null -eq $uMapping) { throw 'Could not locate U-only output mapping.' }
$mapOpenOrderOutput = [scriptblock]::Create($uMapping.Extent.Text)
$oorValues = [Array]::CreateInstance([object], [int[]]@(12, 22), [int[]]@(1, 1))
$oorValues[8, 6] = '0005395800'
$oorValues[8, 9] = '0001001089'
$oorValues[8, 10] = 'Grand Total'
$oorValues[9, 3] = 'sku-a'; $oorValues[9, 9] = 2
$oorValues[10, 3] = 'SKU-A'; $oorValues[10, 9] = 3
$oorValues[11, 3] = 'SKU-B'; $oorValues[11, 6] = 99
$oorValues[12, 3] = 'Grand Total'; $oorValues[12, 9] = 9999
$columnV = Get-PivotBlockTotals -Values $oorValues -LastRow 12 `
    -SkuColumn 3 -SoldToHeaderRow 8 -FirstValueColumn 4 -LastValueColumn 10 `
    -IncludedSoldTo @('1001089')
$UOnly = $true
$outputRow = 0
foreach ($productId in @('SKU-A', 'SKU-B', 'MISSING-SKU')) {
    $openOrderOutput = [object[,]]::new(1, 1)
    . $mapOpenOrderOutput
    $expected = if ($productId -eq 'SKU-A') { 5 } else { 0 }
    if ($openOrderOutput[0, 0] -isnot [double] -or
        $openOrderOutput[0, 0] -ne $expected) {
        throw "Incorrect U-only quantity for $productId."
    }
}
foreach ($otherMode in @('MonthlyOnly', 'OpenOrdersOnly', 'InventoryOnly', 'WeeklyOnly')) {
    $arguments = @{ SourceWorkbookPath = 'unused.xlsx'; UOnly = $true }
    $arguments[$otherMode] = $true
    $caught = $false
    try { & $scriptPath @arguments }
    catch {
        if ($_.Exception.Message -ne 'UOnly cannot be combined with another Only mode.') { throw }
        $caught = $true
    }
    if (-not $caught) { throw "UOnly accepted conflicting mode $otherMode." }
}
$monthlyLoop = $ast.FindAll({
    param($node)
    $node -is [Management.Automation.Language.ForStatementAst] -and
    $node.Extent.Text -match '^for \(\$monthIndex ='
}, $false) | Select-Object -First 1
if ($null -eq $monthlyLoop) { throw 'Could not locate monthly output mapping.' }
$mapMonthlyOutput = [scriptblock]::Create($monthlyLoop.Extent.Text)
$soldToParties = @('5395800', '5395801', '5395799')
foreach ($monthCount in @(1, 2, 3)) {
    $values = [Array]::CreateInstance(
        [object], [int[]]@(12, 29), [int[]]@(1, 1)
    )
    $values[7, 3] = '<7/2/2026'
    $values[8, 3] = '5395800'
    $values[9, 3] = 9999
    $values[9, 2] = 'sku-a'
    $values[10, 2] = 'SKU-A'
    $values[11, 2] = 'SKU-B'
    $values[12, 2] = 'Grand Total'
    for ($m = 0; $m -lt $monthCount; $m++) {
        $startColumn = 4 + $m * 5
        $values[7, $startColumn] = @('Oct', 'Nov', 'Dec')[$m]
        for ($s = 0; $s -lt 5; $s++) {
            $column = $startColumn + $s
            $values[8, $column] = @(
                '05395800', '5395801', '5395799', '5395802', 'Total'
            )[$s]
            $values[9, $column] = ($m + 1) * ($s + 1)
            $values[10, $column] = 10
            $values[11, $column] = 20
            $values[12, $column] = 9999
        }
    }
    $values[7, (4 + $monthCount * 5)] = 'Grand Total'
    $monthly = Get-MonthlyActuals -Values $values -LastRow 12
    if ($monthly.MonthOrder.Count -ne $monthCount) {
        throw 'Monthly aggregation included a non-month pivot item.'
    }
    foreach ($productId in @('SKU-A', 'SKU-B', 'MISSING-SKU')) {
        $outputRow = 0
        $monthlyOutput = [object[,]]::new(1, 3)
        . $mapMonthlyOutput
        for ($m = 0; $m -lt 3; $m++) {
            $expected = if ($m -ge $monthCount -or $productId -eq 'MISSING-SKU') {
                0
            } elseif ($productId -eq 'SKU-A') {
                6 * ($m + 1) + 30
            } else { 60 }
            if ($monthlyOutput[0, $m] -isnot [double] -or
                $monthlyOutput[0, $m] -ne $expected) {
                throw "Incorrect monthly quantity for $productId, month $m."
            }
        }
    }
}

$retryDefinition = $ast.FindAll({
    param($node)
    $node -is [Management.Automation.Language.FunctionDefinitionAst] -and
    $node.Name -eq 'Invoke-ExcelComRetry'
}, $false) | Select-Object -First 1
if ($null -eq $retryDefinition) { throw 'Could not locate COM retry helper.' }
Invoke-Expression $retryDefinition.Extent.Text

foreach ($wrapped in @($false, $true)) {
    $state = @{ Attempts = 0 }
    $result = Invoke-ExcelComRetry -Context 'restore Automatic calculation' -Operation {
        $state.Attempts++
        if ($state.Attempts -eq 1) {
            $busy = [Runtime.InteropServices.COMException]::new(
                'Excel is busy', -2146777998
            )
            if ($wrapped) {
                throw [Management.Automation.SetValueInvocationException]::new(
                    'Exception setting Calculation', $busy
                )
            }
            throw $busy
        }
        return 'ready'
    }
    if ($state.Attempts -ne 2 -or $result -ne 'ready') {
        throw 'Transient Excel busy error was not retried successfully.'
    }
}

foreach ($failure in @(
    [Runtime.InteropServices.COMException]::new('Access denied', -2147024891),
    [InvalidOperationException]::new('Invalid operation')
)) {
    $state = @{ Attempts = 0 }
    $caught = $false
    try {
        Invoke-ExcelComRetry -Context 'non-transient failure' -Operation {
            $state.Attempts++
            throw $failure
        }
    }
    catch {
        $caught = $true
        if ($_.Exception.Message -notlike "*$($failure.Message)*") { throw }
    }
    if (-not $caught -or $state.Attempts -ne 1) {
        throw 'Non-transient error was swallowed or retried.'
    }
}

$state = @{ Attempts = 0 }
$caught = $false
try {
    Invoke-ExcelComRetry -Context 'busy timeout' -TimeoutSeconds 1 -Operation {
        $state.Attempts++
        throw [Runtime.InteropServices.COMException]::new('Excel is busy', -2146777998)
    }
}
catch {
    $caught = $true
    if ($_.Exception.Message -notlike "*busy timeout*0x800AC472*") { throw }
}
if (-not $caught -or $state.Attempts -gt 4) {
    throw 'Persistent Excel busy error did not stop at the retry deadline.'
}

foreach ($name in @('Release-ComObject', 'Get-LastDataRow')) {
    $definition = $ast.Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and
        $node.Name -eq $name
    }, $false)
    . ([scriptblock]::Create($definition.Extent.Text))
}
foreach ($case in @(
    @{ Start = 3; Values = @('VISIBLE', '', 'FILTERED-OUT', ''); Expected = 5 },
    @{ Start = 1; Values = @('VISIBLE', '=IF(TRUE,"","")', ''); Expected = 2 },
    @{ Start = 7; Values = @(0); Expected = 7 },
    @{ Start = 7; Values = @(''); Expected = 1 },
    @{ Start = 3; Values = @('', '', ''); Expected = 1 }
)) {
    $formulas = if ($case.Values.Count -eq 1) {
        $case.Values[0]
    } else {
        $array = [Array]::CreateInstance(
            [object], [int[]]@($case.Values.Count, 1), [int[]]@(1, 1)
        )
        for ($i = 0; $i -lt $case.Values.Count; $i++) {
            $array[($i + 1), 1] = $case.Values[$i]
        }
        ,$array
    }
    $cells = [pscustomobject]@{}
    $cells | Add-Member ScriptMethod Item {
        param($Row, $Column)
        $cell = [pscustomobject]@{ Row = $Row; Column = $Column }
        $cell | Add-Member ScriptMethod End { param($Direction) [pscustomobject]@{ Row = 3 } }
        return $cell
    }
    $sheet = [pscustomobject]@{
        UsedRange = [pscustomobject]@{
            Row = $case.Start
            Rows = [pscustomobject]@{ Count = $case.Values.Count }
        }
        Cells = $cells
        Formulas = $formulas
    }
    $sheet | Add-Member ScriptMethod Range {
        param($First, $Last)
        if ($First.Column -ne 12 -or $Last.Column -ne 12) {
            throw 'Last-row detection read outside the requested column.'
        }
        return [pscustomobject]@{ Formula = $this.Formulas }
    }
    $actual = Get-LastDataRow -Worksheet $sheet -Column 12
    if ($actual -ne $case.Expected) {
        throw "Filtered/blank/formula last-row detection: expected $($case.Expected), found $actual."
    }
}

Write-Host 'CMMR layout, aggregation, filtered last-row, and bounded COM retry tests passed.'
