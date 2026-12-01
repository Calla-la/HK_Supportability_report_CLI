[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$WorkbookPath,
    [datetime]$AsOfDate = (Get-Date),
    [switch]$DsOnly,
    [switch]$WeeklyOnly
)

$ErrorActionPreference = 'Stop'
if ($DsOnly -and $WeeklyOnly) { throw 'Choose either -DsOnly or -WeeklyOnly, not both.' }

# Reuse the established COM and hidden-row write helpers without running a refresh.
$helperPath = Join-Path $PSScriptRoot 'Update-CmmrSupportability.ps1'
$tokens = $null
$parseErrors = $null
$helperAst = [System.Management.Automation.Language.Parser]::ParseFile(
    $helperPath, [ref]$tokens, [ref]$parseErrors
)
if ($parseErrors.Count) { throw ($parseErrors.Message -join '; ') }
foreach ($name in @(
    'Release-ComObject', 'Register-CmmrExcelComFilter',
    'Invoke-ExcelComRetry', 'Get-NormalizedKey', 'ConvertTo-Number', 'Add-ToMap',
    'Get-LastDataRow', 'Get-RowVisibilityRuns', 'Get-ColumnVisibilityRuns',
    'Set-RangeValues'
)) {
    $definition = $helperAst.Find({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
        $node.Name -eq $name
    }, $true)
    if ($null -eq $definition) { throw "Required helper not found: $name" }
    . ([scriptblock]::Create($definition.Extent.Text))
}

function Get-CmmrHkWeekly {
    param(
        [object[,]]$Confirmation,
        [datetime]$Monday,
        [string]$RangeName = 'CMMR pvt!A:BE',
        [switch]$AllowMissingHk,
        [string]$ZeroTarget = 'W:Z'
    )

    if ($Confirmation.GetLength(0) -lt 6 -or
        $Confirmation[3, 1] -ne 'Sum of Total Confirmed Qty' -or
        $Confirmation[3, 2] -ne 'Date to release' -or
        $Confirmation[3, 3] -ne 'ShipTo Ctry' -or
        $Confirmation[5, 1] -ne 'SKU') {
        throw "Unexpected $RangeName headers in rows 3:5."
    }
    $map = @{}
    $hasHk = $false
    $releaseDate = $null
    for ($column = 2; $column -le $Confirmation.GetLength(1); $column++) {
        $rawDate = $Confirmation[4, $column]
        if ($null -ne $rawDate) {
            $releaseDate = if ($rawDate -is [double]) {
                [datetime]::FromOADate($rawDate).Date
            } else { $null }
        }
        if ((Get-NormalizedKey $Confirmation[5, $column]) -ne 'HK') { continue }
        $hasHk = $true
        if ($null -eq $releaseDate) {
            Write-Warning "Ignoring $RangeName HK relative column $column with no dated release."
            continue
        }
        $week = [int][math]::Floor(($releaseDate - $Monday).TotalDays / 7)
        for ($row = 6; $row -le $Confirmation.GetLength(0); $row++) {
            $key = Get-NormalizedKey $Confirmation[$row, 1]
            if (-not $key -or $key -eq 'GRAND TOTAL') { continue }
            $qty = ConvertTo-Number $Confirmation[$row, $column] "$RangeName row $row relative column $column"
            if ($qty -eq 0) { continue }
            if (-not $map.ContainsKey($key)) { $map[$key] = @{} }
            if (-not $map[$key].ContainsKey($week)) { $map[$key][$week] = [double]0 }
            $map[$key][$week] += $qty
        }
    }
    if (-not $hasHk) {
        if (-not $AllowMissingHk) {
            throw "$RangeName has no visible HK columns. No data was written."
        }
        Write-Warning "$RangeName has no visible HK columns; $ZeroTarget for matching-T products will contain numeric zero using the existing cell formats."
    }
    return $map
}

function Get-IbPoPlan {
    param(
        [object[,]]$Source,
        [object[,]]$Target,
        [datetime]$Date,
        [object[,]]$Confirmation,
        [object[,]]$DsConfirmation,
        [object[,]]$Inventory
    )

    $monday = $Date.Date.AddDays(-(([int]$Date.DayOfWeek + 6) % 7))
    $hk = @{
        SG = Get-CmmrHkWeekly $Confirmation $monday -AllowMissingHk
        DS = Get-CmmrHkWeekly $DsConfirmation $monday 'CMMR pvt!BH:CZ' -AllowMissingHk -ZeroTarget 'AC:AF'
    }
    if ($Inventory.GetLength(1) -lt 9) { throw 'CMMR INV must include columns A:I.' }
    $stock = @{}
    for ($row = 2; $row -le $Inventory.GetLength(0); $row++) {
        $key = Get-NormalizedKey $Inventory[$row, 1]
        if (-not $key -or $key -eq 'GRAND TOTAL') { continue }
        $qty = ConvertTo-Number $Inventory[$row, 9] "CMMR INV row $row column I"
        Add-ToMap $stock $key $qty
    }
    $maps = @{ SG = @{}; DS = @{} }
    $plant = ''
    for ($column = 2; $column -le $Source.GetLength(1); $column++) {
        if ($null -ne $Source[5, $column]) {
            $plant = Get-NormalizedKey $Source[5, $column]
        }
        if ($plant -notin @('4815', '5861', '5864')) { continue }
        $rawDate = $Source[6, $column]
        if ($null -eq $rawDate -or $rawDate -isnot [double]) { continue }
        $deliveryDate = [datetime]::FromOADate($rawDate).Date
        $group = if ($plant -eq '4815') { 'SG' } else { 'DS' }
        if ($group -eq 'SG' -and $column -gt 92) { continue }
        if ($group -eq 'SG') { $deliveryDate = $deliveryDate.AddDays(7) }
        $bucket = [int][math]::Floor(($deliveryDate - $monday).TotalDays / 7)
        for ($row = 7; $row -le $Source.GetLength(0); $row++) {
            $key = Get-NormalizedKey $Source[$row, 1]
            if (-not $key -or $key -eq 'GRAND TOTAL') { continue }
            $qty = ConvertTo-Number $Source[$row, $column] "IB PO pvt row $row column $column"
            if ($qty -eq 0) { continue }
            if (-not $maps[$group].ContainsKey($key)) { $maps[$group][$key] = @{} }
            if (-not $maps[$group][$key].ContainsKey($bucket)) {
                $maps[$group][$key][$bucket] = [double]0
            }
            $maps[$group][$key][$bucket] += $qty
        }
    }

    $rows = $Target.GetLength(0)
    $eligible = @{}
    $productGroups = @{}
    $usedWeeks = @{ SG = @{}; DS = @{} }
    for ($row = 1; $row -le $rows; $row++) {
        $key = Get-NormalizedKey $Target[$row, 12]
        if (-not $key) { continue }
        $t = ConvertTo-Number $Target[$row, 20] "T$($row + 3)"
        $group = if ($t -eq 0) { 'SG' } else { 'DS' }
        $productGroups[$row] = $group
        $buckets = @{}
        if ($maps[$group].ContainsKey($key)) { $buckets = $maps[$group][$key] }
        if (-not $hk[$group].ContainsKey($key)) { continue }
        $matched = @{}
        if ($group -eq 'SG') {
            $available = [double]0
            foreach ($week in $buckets.Keys) {
                if ($week -le 0) { $available += $buckets[$week] }
            }
            if ($stock.ContainsKey($key)) { $available += $stock[$key] }
            $required = [double]0
            foreach ($week in $hk.SG[$key].Keys) {
                if ($week -le 0) { $required += $hk.SG[$key][$week] }
            }
            if ($required -ne 0 -and $available -ge $required) {
                $matched[0] = $required
            }
        }
        foreach ($week in $hk[$group][$key].Keys) {
            if ($group -eq 'SG' -and $week -le 0) { continue }
            $hkQty = $hk[$group][$key][$week]
            if (-not $buckets.ContainsKey($week) -or
                $buckets[$week] -lt $hkQty -or $hkQty -eq 0) { continue }
            # DS compares individual weeks before rolling overdue releases into AC.
            $outputWeek = [math]::Max(0, $week)
            if (-not $matched.ContainsKey($outputWeek)) {
                $matched[$outputWeek] = [double]0
            }
            $matched[$outputWeek] += $hkQty
        }
        $buckets = $matched
        if ($buckets.Count -eq 0) { continue }
        $eligible[$row] = @{ Group = $group; Buckets = $buckets }
        foreach ($week in $buckets.Keys) {
            if ($week -gt 0 -and $buckets[$week] -ne 0) {
                $usedWeeks[$group][$week] = $true
            }
        }
    }

    $sgWeeks = @($usedWeeks.SG.Keys | Sort-Object | Select-Object -First 3)
    $dsWeeks = @($usedWeeks.DS.Keys | Sort-Object | Select-Object -First 3)
    $sg = New-Object 'object[,]' $rows, 4
    $ds = New-Object 'object[,]' $rows, 4
    foreach ($row in $productGroups.Keys) {
        if ($productGroups[$row] -eq 'SG') { $output = $sg } else { $output = $ds }
        for ($column = 0; $column -lt 4; $column++) {
            $output[($row - 1), $column] = [double]0
        }
    }
    $sgHeaders = New-Object 'object[,]' 1, 3
    $dsHeaders = New-Object 'object[,]' 1, 3
    for ($i = 0; $i -lt 3; $i++) {
        if ($i -lt $sgWeeks.Count) {
            $sgHeaders[0, $i] = $monday.AddDays(4 + 7 * $sgWeeks[$i]).ToOADate()
        }
        if ($i -lt $dsWeeks.Count) {
            $dsHeaders[0, $i] = $monday.AddDays(4 + 7 * $dsWeeks[$i]).ToOADate()
        }
    }
    foreach ($row in $eligible.Keys) {
        $entry = $eligible[$row]
        if ($entry.Group -eq 'SG') { $output = $sg } else { $output = $ds }
        $buckets = $entry.Buckets
        if ($buckets.ContainsKey(0) -and $buckets[0] -ne 0) {
            $output[($row - 1), 0] = $buckets[0]
        }
        for ($i = 0; $i -lt 3; $i++) {
            if ($entry.Group -eq 'SG') { $weeks = $sgWeeks } else { $weeks = $dsWeeks }
            if ($i -ge $weeks.Count) { continue }
            $week = $weeks[$i]
            if ($buckets.ContainsKey($week) -and $buckets[$week] -ne 0) {
                $output[($row - 1), ($i + 1)] = $buckets[$week]
            }
        }
    }
    return @{ SG = $sg; DS = $ds; SGHeaders = $sgHeaders; DSHeaders = $dsHeaders }
}

function Get-IbPoDsPlan {
    param([object[,]]$Source, [object[,]]$Target, [datetime]$Date)

    if ($Source.GetLength(1) -ne 52 -or $Source[5, 1] -ne 'Material' -or
        $Target.GetLength(1) -lt 20) {
        throw 'Expected IB PO pvt!CA:DZ with Material in CA5 and target columns A:T.'
    }
    $friday = $Date.Date.AddDays(4 - (([int]$Date.DayOfWeek + 6) % 7))
    $headers = New-Object 'object[,]' 1, 6
    for ($i = 0; $i -lt 6; $i++) { $headers[0, $i] = [double]0 }
    $columns = @{}
    $plant = ''
    for ($column = 2; $column -le 52; $column++) {
        if ($null -ne $Source[4, $column]) {
            $plant = Get-NormalizedKey $Source[4, $column]
        }
        if ($plant -notin @('5861', '5864')) { continue }
        $rawDate = $Source[5, $column]
        $bucket = $null
        if ($rawDate -is [double]) {
            $deliveryDate = [datetime]::FromOADate($rawDate).Date
            $bucket = [int][math]::Max(0, [math]::Ceiling(
                ($deliveryDate - $friday).TotalDays / 7
            ))
            if ($bucket -lt 6) {
                $headers[0, $bucket] = $friday.AddDays(7 * $bucket).ToOADate()
            }
        }
        elseif ($null -ne $rawDate -and
            (Get-NormalizedKey $rawDate) -notin @('', '(BLANK)')) {
            throw "Unexpected delivery date in IB PO pvt row 5 relative column $column."
        }
        $columns[$column] = $bucket
    }
    if ($columns.Count -eq 0) { throw 'IB PO pvt!CA:DZ has no Plant 5861/5864 columns.' }
    $products = @{}
    for ($row = 6; $row -le $Source.GetLength(0); $row++) {
        $key = Get-NormalizedKey $Source[$row, 1]
        if (-not $key -or $key -eq 'GRAND TOTAL') { continue }
        if (-not $products.ContainsKey($key)) {
            $products[$key] = @{ Total = [double]0; Weeks = [double[]]::new(6) }
        }
        foreach ($column in $columns.Keys) {
            $qty = ConvertTo-Number $Source[$row, $column] `
                "IB PO pvt!CA:DZ row $row relative column $column"
            $products[$key].Total += $qty
            $bucket = $columns[$column]
            if ($null -ne $bucket -and $bucket -lt 6) {
                $products[$key].Weeks[$bucket] += $qty
            }
            elseif ($null -eq $bucket -and $qty -ne 0) {
                Write-Warning "IB PO pvt SKU $key has $qty without a delivery date; included only in its plant total."
            }
        }
    }
    $values = New-Object 'object[,]' $Target.GetLength(0), 6
    $eligible = 0
    for ($row = 1; $row -le $Target.GetLength(0); $row++) {
        $key = Get-NormalizedKey $Target[$row, 12]
        $t = ConvertTo-Number $Target[$row, 20] "CMMR Supportability!T$($row + 3)"
        $include = $key -and $t -ne 0 -and $products.ContainsKey($key) -and
            $products[$key].Total -ge $t
        if ($include) { $eligible++ }
        for ($i = 0; $i -lt 6; $i++) {
            $values[($row - 1), $i] = if ($include) {
                [double]$products[$key].Weeks[$i]
            } else { [double]0 }
        }
    }
    return @{ Values = $values; Headers = $headers; Eligible = $eligible }
}

function Get-IbPoWeeklyPlan {
    param([object[,]]$Source, [object[,]]$Target, [datetime]$Date)

    if ($Source.GetLength(1) -ne 78 -or $Target.GetLength(1) -lt 22) {
        throw 'Expected CMMR pvt!A:BZ and target columns A:V.'
    }
    $monday = $Date.Date.AddDays(-(([int]$Date.DayOfWeek + 6) % 7))
    $hk = Get-CmmrHkWeekly -Confirmation $Source -Monday $monday `
        -RangeName 'CMMR pvt!A:BZ' -AllowMissingHk -ZeroTarget 'W:AB'
    $usedWeeks = @{}
    foreach ($key in $hk.Keys) {
        foreach ($week in $hk[$key].Keys) {
            if ($week -ge 0 -and $hk[$key][$week] -ne 0) { $usedWeeks[$week] = $true }
        }
    }
    $weeks = @($usedWeeks.Keys | Sort-Object | Select-Object -First 6)
    $headers = New-Object 'object[,]' 1, 6
    for ($i = 0; $i -lt $weeks.Count; $i++) {
        $headers[0, $i] = $monday.AddDays(4 + 7 * $weeks[$i]).ToOADate()
    }
    $values = New-Object 'object[,]' $Target.GetLength(0), 6
    $eligible = 0
    for ($row = 1; $row -le $Target.GetLength(0); $row++) {
        $key = Get-NormalizedKey $Target[$row, 12]
        $t = ConvertTo-Number $Target[$row, 20] "CMMR Supportability!T$($row + 3)"
        $v = ConvertTo-Number $Target[$row, 22] "CMMR Supportability!V$($row + 3)"
        $include = $key -and ($t -eq 0 -or $v -gt $t)
        if ($include) { $eligible++ }
        for ($i = 0; $i -lt $weeks.Count; $i++) {
            $qty = [double]0
            if ($include -and $hk.ContainsKey($key) -and $hk[$key].ContainsKey($weeks[$i])) {
                $qty = [double]$hk[$key][$weeks[$i]]
            }
            $values[($row - 1), $i] = $qty
        }
    }
    return @{ Values = $values; Headers = $headers; Eligible = $eligible; WeekCount = $weeks.Count }
}

function Assert-IbPoValues {
    param([object[,]]$Actual, [object[,]]$Expected, [string]$Address)
    for ($row = 0; $row -lt $Expected.GetLength(0); $row++) {
        for ($column = 0; $column -lt $Expected.GetLength(1); $column++) {
            $a = $Actual[($row + 1), ($column + 1)]
            $e = $Expected[$row, $column]
            if (($null -eq $e -and $null -ne $a) -or
                ($null -ne $e -and ($null -eq $a -or [double]$a -ne [double]$e))) {
                throw "Validation failed: $Address offset row $row column $column."
            }
        }
    }
}

function Get-IbPoZeroBlankFormat {
    param([string]$Format)
    if ($Format -match '\[[<>=]') {
        throw "Cannot preserve conditional number format while hiding zero: $Format"
    }
    $sections = [Collections.Generic.List[string]]::new()
    $start = 0
    $quoted = $false
    for ($i = 0; $i -lt $Format.Length; $i++) {
        if ($Format[$i] -eq '\') { $i++; continue }
        if ($Format[$i] -eq '"') { $quoted = -not $quoted }
        if ($Format[$i] -eq ';' -and -not $quoted) {
            $sections.Add($Format.Substring($start, $i - $start))
            $start = $i + 1
        }
    }
    $sections.Add($Format.Substring($start))
    if ($quoted -or $sections.Count -gt 4) { throw "Invalid number format: $Format" }
    if ($sections.Count -eq 2 -and $sections[1] -eq '@') {
        $sections[1] = '-' + $sections[0]
    }
    if ($sections.Count -eq 1) { $sections.Add('-' + $sections[0]) }
    if ($sections.Count -eq 2) { $sections.Add('') } else { $sections[2] = '' }
    if ($sections.Count -eq 3) { $sections.Add('@') }
    return $sections -join ';'
}

function Assert-IbPoBlankZeros {
    param([object]$Worksheet, [object[]]$Writes, [int]$StartColumn = 29)
    foreach ($write in $Writes) {
        for ($row = 0; $row -lt $write.Values.GetLength(0); $row++) {
            for ($column = 0; $column -lt 6; $column++) {
                if ($write.Values[$row, $column] -ne 0) { continue }
                $cell = $Worksheet.Cells.Item(($write.Start + $row), ($StartColumn + $column))
                try {
                    if (-not [string]::IsNullOrEmpty([string]$cell.Text)) {
                        throw "Numeric zero is not blank: CMMR Supportability row $($write.Start + $row) column $($StartColumn + $column)."
                    }
                }
                finally { Release-ComObject $cell }
            }
        }
    }
}

function Get-IbPoCellFormats {
    param([xml]$Xml, [int]$RowCount, [int]$ColumnCount)

    $uri = 'urn:schemas-microsoft-com:office:spreadsheet'
    $ns = [Xml.XmlNamespaceManager]::new($Xml.NameTable)
    $ns.AddNamespace('s', $uri)
    $nodes = @{}
    $resolved = @{}
    $resolving = [Collections.Generic.HashSet[string]]::new()
    foreach ($style in $Xml.SelectNodes('//s:Style', $ns)) {
        $nodes[$style.GetAttribute('ID', $uri)] = $style
    }

    function Resolve-IbPoXmlStyle {
        param([string]$Id)
        if ($resolved.ContainsKey($Id)) { return $resolved[$Id] }
        if (-not $nodes.ContainsKey($Id) -or -not $resolving.Add($Id)) {
            throw "Invalid or cyclic SpreadsheetML style: $Id"
        }
        $node = $nodes[$Id]
        $parent = $node.GetAttribute('Parent', $uri)
        if (-not $parent -and $Id -ne 'Default') { $parent = 'Default' }
        $properties = @{}
        if ($parent) { $properties = (Resolve-IbPoXmlStyle $parent).Clone() }
        foreach ($element in $node.ChildNodes) {
            if ($element -isnot [Xml.XmlElement]) { continue }
            $parts = @($element)
            if ($element.LocalName -eq 'Borders') { $parts = @($element.ChildNodes) }
            foreach ($part in $parts) {
                if ($part -isnot [Xml.XmlElement]) { continue }
                $prefix = $part.LocalName
                if ($prefix -eq 'Border') {
                    $prefix += ':' + $part.GetAttribute('Position', $uri)
                }
                foreach ($attribute in $part.Attributes) {
                    if ($attribute.NamespaceURI -eq 'http://www.w3.org/2000/xmlns/') { continue }
                    $key = "$prefix|$($attribute.NamespaceURI)|$($attribute.LocalName)"
                    $properties[$key] = $attribute.Value
                }
            }
        }
        [void]$resolving.Remove($Id)
        $resolved[$Id] = $properties
        return $properties
    }

    $styles = @{}
    foreach ($id in $nodes.Keys) {
        $properties = (Resolve-IbPoXmlStyle $id).Clone()
        $formatKey = "NumberFormat|$uri|Format"
        $numberFormat = 'General'
        if ($properties.ContainsKey($formatKey)) {
            $numberFormat = $properties[$formatKey]
            $properties.Remove($formatKey)
        }
        $ordered = [ordered]@{}
        foreach ($key in @($properties.Keys | Sort-Object)) { $ordered[$key] = $properties[$key] }
        $styles[$id] = @{
            Other = ConvertTo-Json -InputObject $ordered -Compress
            NumberFormat = $numberFormat
        }
    }
    $columnStyles = @{}
    $columnIndex = 0
    foreach ($column in $Xml.SelectNodes('//s:Table/s:Column', $ns)) {
        $index = $column.GetAttribute('Index', $uri)
        if ($index) { $columnIndex = [int]$index } else { $columnIndex++ }
        $span = [int]('0' + $column.GetAttribute('Span', $uri))
        $styleId = $column.GetAttribute('StyleID', $uri)
        if ($styleId) {
            for ($offset = 0; $offset -le $span; $offset++) {
                $columnStyles[($columnIndex + $offset)] = $styleId
            }
        }
        $columnIndex += $span
    }
    $format = @{}
    for ($row = 1; $row -le $RowCount; $row++) {
        for ($column = 1; $column -le $ColumnCount; $column++) {
            $styleId = 'Default'
            if ($columnStyles.ContainsKey($column)) { $styleId = $columnStyles[$column] }
            $format["$row,$column"] = $styles[$styleId]
        }
    }
    $rowIndex = 0
    foreach ($row in $Xml.SelectNodes('//s:Table/s:Row', $ns)) {
        $index = $row.GetAttribute('Index', $uri)
        if ($index) { $rowIndex = [int]$index } else { $rowIndex++ }
        $rowStyle = $row.GetAttribute('StyleID', $uri)
        if ($rowStyle) {
            for ($column = 1; $column -le $ColumnCount; $column++) {
                $format["$rowIndex,$column"] = $styles[$rowStyle]
            }
        }
        $columnIndex = 0
        foreach ($cell in $row.SelectNodes('s:Cell', $ns)) {
            $index = $cell.GetAttribute('Index', $uri)
            if ($index) { $columnIndex = [int]$index } else { $columnIndex++ }
            $styleId = $cell.GetAttribute('StyleID', $uri)
            if ($styleId) { $format["$rowIndex,$columnIndex"] = $styles[$styleId] }
            $columnIndex += [int]('0' + $cell.GetAttribute('MergeAcross', $uri))
        }
    }
    return $format
}

function Get-IbPoProtection {
    param([object]$Workbook)
    $snapshot = @{}
    foreach ($sheet in $Workbook.Worksheets) {
        $range = $null
        try {
            $range = $sheet.UsedRange
            $snapshot[$sheet.Name] = @{
                Formula = $range.Formula
                Row = [int]$range.Row
                Column = [int]$range.Column
                Address = [string]$range.Address()
            }
            if ($sheet.Name -eq 'CMMR Supportability') {
                $xml = [xml]$range.Value(11)
                $snapshot[$sheet.Name].Format = Get-IbPoCellFormats $xml `
                    $snapshot[$sheet.Name].Formula.GetLength(0) `
                    $snapshot[$sheet.Name].Formula.GetLength(1)
            }
        }
        finally {
            Release-ComObject $range
            Release-ComObject $sheet
        }
    }
    return $snapshot
}

function Assert-IbPoProtection {
    param(
        [hashtable]$Before,
        [hashtable]$After,
        [switch]$DsOnly,
        [switch]$WeeklyOnly,
        [hashtable]$NumberFormats = @{}
    )
    if ($Before.Count -ne $After.Count) { throw 'Worksheet count changed.' }
    foreach ($name in $Before.Keys) {
        if (-not $After.ContainsKey($name)) { throw "Worksheet missing: $name" }
        $a = $Before[$name]
        $b = $After[$name]
        if ($a.Address -ne $b.Address) { throw "Used range changed: $name" }
        $values = $a.Formula
        for ($r = 1; $r -le $values.GetLength(0); $r++) {
            for ($c = 1; $c -le $values.GetLength(1); $c++) {
                $row = $a.Row + $r - 1
                $col = $a.Column + $c - 1
                $allowed = $false
                if ($name -eq 'CMMR Supportability') {
                    $allowed = if ($DsOnly) {
                        $row -ge 3 -and $col -ge 29 -and $col -le 34
                    } elseif ($WeeklyOnly) {
                        $row -ge 3 -and $col -ge 23 -and $col -le 28
                    } else {
                        ($row -ge 4 -and $col -in @(23,24,25,26,29,30,31,32)) -or
                        ($row -eq 3 -and $col -in @(24,25,26,30,31,32))
                    }
                }
                if (-not $allowed -and -not [object]::Equals(
                    ($values[$r,$c]), ($b.Formula[$r,$c]))) {
                    throw "Protected content changed: $name row $row column $col"
                }
            }
        }
        if ($name -eq 'CMMR Supportability') {
            if ($a.Format.Count -ne $b.Format.Count) { throw 'Cell formatting count changed.' }
            foreach ($key in $a.Format.Keys) {
                $oldStyle = $a.Format[$key]
                $newStyle = $b.Format[$key]
                if ($null -eq $newStyle -or $oldStyle.Other -ne $newStyle.Other) {
                    throw "Cell formatting changed: $name $key"
                }
                if ($oldStyle.NumberFormat -ne $newStyle.NumberFormat) {
                    $position = $key.Split(',')
                    $row = $a.Row + [int]$position[0] - 1
                    $col = $a.Column + [int]$position[1] - 1
                    $formatAllowed = ($DsOnly -and $row -eq 3 -and $col -ge 29 -and $col -le 34) -or
                        ($WeeklyOnly -and $row -ge 4 -and $col -ge 23 -and $col -le 28)
                    if (-not ($formatAllowed -and $NumberFormats.ContainsKey("$row,$col") -and
                        $newStyle.NumberFormat -eq $NumberFormats["$row,$col"])) {
                        throw "Cell number format changed: $name $key"
                    }
                }
            }
        }
    }
}

$path = (Resolve-Path -LiteralPath $WorkbookPath).Path
$excel = $null
$book = $null
$sourceSheet = $null
$confirmationSheet = $null
$inventorySheet = $null
$targetSheet = $null
$process = $null
$saved = $false
$autoSaveWasOn = $false
try {
    Register-CmmrExcelComFilter
    if (-not ('IbPoExcelProcess' -as [type])) {
        Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class IbPoExcelProcess {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
}
'@
    }
    $excel = New-Object -ComObject Excel.Application
    $excelPid = [uint32]0
    [void][IbPoExcelProcess]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    $process = [Diagnostics.Process]::GetProcessById($excelPid)
    [void]$process.Handle
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $excel.ScreenUpdating = $false
    $book = $excel.Workbooks.Open($path, 0, $false)
    if ($book.ReadOnly) { throw "Workbook is read-only: $path" }
    if ($book.Date1904) { throw '1904 date-system workbooks are not supported.' }
    $autoSaveWasOn = [bool]$book.AutoSaveOn
    if ($autoSaveWasOn) {
        $book.AutoSaveOn = $false
        Write-Output 'OneDrive AutoSave disabled during workbook changes.'
    }
    $protection = Get-IbPoProtection $book
    $targetSheet = $book.Worksheets.Item('CMMR Supportability')
    $last = Get-LastDataRow $targetSheet 12
    if ($last -lt 4) { throw 'Required target product data is missing.' }
    $range = $targetSheet.Range("A4:V$last")
    $target = $range.Value2
    Release-ComObject $range
    $numberFormats = @{}
    if ($DsOnly) {
        $sourceSheet = $book.Worksheets.Item('IB PO pvt')
        $sourceLast = Get-LastDataRow $sourceSheet 79
        if ($sourceLast -lt 6) { throw 'Required IB PO pvt!CA:DZ product data is missing.' }
        $range = $sourceSheet.Range("CA1:DZ$sourceLast")
        try { $source = $range.Value2 }
        finally { Release-ComObject $range }
        if ($targetSheet.Range('L3').Value2 -ne 'Product ID') {
            throw 'Expected Product ID in CMMR Supportability!L3.'
        }
        $plan = Get-IbPoDsPlan $source $target $AsOfDate
        $writes = @(
            @{ Address = "AC4:AH$last"; Values = $plan.Values; Start = 4; End = $last },
            @{ Address = 'AC3:AH3'; Values = $plan.Headers; Start = 3; End = 3 }
        )
    }
    elseif ($WeeklyOnly) {
        $confirmationSheet = $book.Worksheets.Item('CMMR pvt')
        $confirmationLast = Get-LastDataRow $confirmationSheet 1
        if ($confirmationLast -lt 6) { throw 'Required CMMR pvt!A:BZ product data is missing.' }
        $range = $confirmationSheet.Range("A1:BZ$confirmationLast")
        try { $confirmation = $range.Value2 }
        finally { Release-ComObject $range }
        $plan = Get-IbPoWeeklyPlan $confirmation $target $AsOfDate
        $writes = @(
            @{ Address = "W4:AB$last"; Values = $plan.Values; Start = 4; End = $last },
            @{ Address = 'W3:AB3'; Values = $plan.Headers; Start = 3; End = 3 }
        )
    }
    else {
        $sourceSheet = $book.Worksheets.Item('IB PO pvt')
        $confirmationSheet = $book.Worksheets.Item('CMMR pvt')
        $inventorySheet = $book.Worksheets.Item('CMMR INV')
        $sourceLast = Get-LastDataRow $sourceSheet 1
        if ($sourceLast -lt 7) { throw 'Required source product data is missing.' }
        $range = $sourceSheet.Range("A1:CZ$sourceLast")
        $source = $range.Value2
        Release-ComObject $range
        if ($source[6, 1] -ne 'Material' -or
            $source[4, 1] -ne 'Sum of Still to be delivered (qty)' -or
            $source[4, 2] -ne 'Plant' -or $source[4, 3] -ne 'Delivery Date') {
            throw 'Unexpected IB PO pvt headers in A4:C6.'
        }
        $confirmationLast = [math]::Max(
            (Get-LastDataRow $confirmationSheet 1),
            (Get-LastDataRow $confirmationSheet 60)
        )
        $range = $confirmationSheet.Range("A1:BE$confirmationLast")
        try { $confirmation = $range.Value2 }
        finally { Release-ComObject $range }
        $range = $confirmationSheet.Range("BH1:CZ$confirmationLast")
        try { $dsConfirmation = $range.Value2 }
        finally { Release-ComObject $range }
        $inventoryLast = Get-LastDataRow $inventorySheet 1
        $range = $inventorySheet.Range("A1:I$inventoryLast")
        try { $inventory = $range.Value2 }
        finally { Release-ComObject $range }
        $plan = Get-IbPoPlan $source $target $AsOfDate $confirmation $dsConfirmation $inventory
        $writes = @(
            @{ Address = "W4:Z$last"; Values = $plan.SG; Start = 4; End = $last },
            @{ Address = "AC4:AF$last"; Values = $plan.DS; Start = 4; End = $last },
            @{ Address = 'X3:Z3'; Values = $plan.SGHeaders; Start = 3; End = 3 },
            @{ Address = 'AD3:AF3'; Values = $plan.DSHeaders; Start = 3; End = 3 }
        )
    }
    foreach ($write in $writes) {
        $range = $targetSheet.Range($write.Address)
        try {
            $runs = @(Get-RowVisibilityRuns $targetSheet $write.Start $write.End)
            Set-RangeValues $targetSheet $range $write.Values $runs
            Assert-IbPoValues $range.Value2 $write.Values $write.Address
        }
        finally { Release-ComObject $range }
    }
    if ($DsOnly) {
        for ($i = 0; $i -lt 6; $i++) {
            if ($plan.Headers[0, $i] -ne 0) { continue }
            $cell = $targetSheet.Cells.Item(3, (29 + $i))
            try {
                if (-not [string]::IsNullOrEmpty([string]$cell.Text)) {
                    $format = Get-IbPoZeroBlankFormat ([string]$cell.NumberFormat)
                    $cell.NumberFormat = $format
                    if ($cell.NumberFormat -ne $format) {
                        throw "Excel did not retain the requested zero-blank header format."
                    }
                    $serialized = Get-IbPoCellFormats ([xml]$cell.Value(11)) 1 1
                    $numberFormats["3,$(29 + $i)"] = $serialized['1,1'].NumberFormat
                }
            }
            finally { Release-ComObject $cell }
        }
        Assert-IbPoBlankZeros $targetSheet $writes
    }
    elseif ($WeeklyOnly) {
        for ($row = 0; $row -lt $plan.Values.GetLength(0); $row++) {
            for ($column = 0; $column -lt $plan.WeekCount; $column++) {
                if ($plan.Values[$row, $column] -ne 0) { continue }
                $cell = $targetSheet.Cells.Item(($row + 4), ($column + 23))
                try {
                    if (-not [string]::IsNullOrEmpty([string]$cell.Text)) {
                        $format = Get-IbPoZeroBlankFormat ([string]$cell.NumberFormat)
                        $cell.NumberFormat = $format
                        if ($cell.NumberFormat -ne $format) {
                            throw 'Excel did not retain the requested zero-blank quantity format.'
                        }
                        $serialized = Get-IbPoCellFormats ([xml]$cell.Value(11)) 1 1
                        $numberFormats["$($row + 4),$($column + 23)"] = $serialized['1,1'].NumberFormat
                    }
                }
                finally { Release-ComObject $cell }
            }
        }
        Assert-IbPoBlankZeros $targetSheet $writes -StartColumn 23
    }
    Invoke-ExcelComRetry -Context 'restore Automatic calculation' -Operation {
        $excel.Calculation = -4105
    }
    Assert-IbPoProtection $protection (Get-IbPoProtection $book) `
        -DsOnly:$DsOnly -WeeklyOnly:$WeeklyOnly -NumberFormats $numberFormats
    $book.Save()
    $saved = $true
    if ($excel.Calculation -ne -4105) { throw 'Calculation must be Automatic.' }
    if ($autoSaveWasOn) { $book.AutoSaveOn = $true }
    Release-ComObject $targetSheet
    $targetSheet = $null
    Release-ComObject $sourceSheet
    $sourceSheet = $null
    Release-ComObject $confirmationSheet
    $confirmationSheet = $null
    Release-ComObject $inventorySheet
    $inventorySheet = $null
    $book.Close($false)
    Release-ComObject $book
    $book = $excel.Workbooks.Open($path, 0, $true)
    $targetSheet = $book.Worksheets.Item('CMMR Supportability')
    foreach ($write in $writes) {
        $range = $targetSheet.Range($write.Address)
        try { Assert-IbPoValues $range.Value2 $write.Values $write.Address }
        finally { Release-ComObject $range }
    }
    if ($DsOnly) {
        Assert-IbPoBlankZeros $targetSheet $writes
    }
    elseif ($WeeklyOnly) {
        Assert-IbPoBlankZeros $targetSheet $writes -StartColumn 23
    }
    Assert-IbPoProtection $protection (Get-IbPoProtection $book) `
        -DsOnly:$DsOnly -WeeklyOnly:$WeeklyOnly -NumberFormats $numberFormats
    if ($excel.Calculation -ne -4105) { throw 'Persisted calculation must be Automatic.' }
    if ($DsOnly) {
        Write-Output "DS-only AC:AH: $($plan.Eligible) eligible product rows; headers $($plan.Headers -join ', ')."
    }
    elseif ($WeeklyOnly) {
        Write-Output "Weekly-only W:AB: $($plan.Eligible) eligible product rows; $($plan.WeekCount) populated weeks; headers $($plan.Headers -join ', ')."
    }
    Write-Output "refresh HK IB PO saved and validated: $path"
}
catch {
    Write-Error -ErrorAction Continue ("refresh HK IB PO failed; saved=$saved. " +
        $_.Exception.Message + "`n" + $_.ScriptStackTrace)
    throw
}
finally {
    if ($null -ne $book) {
        try { $book.Close($false) }
        catch { Write-Warning "Workbook close failed: $($_.Exception.Message)" }
    }
    if ($null -ne $excel) {
        for ($attempt = 1; $attempt -le 2; $attempt++) {
            try { $excel.Quit() }
            catch { Write-Warning "Excel Quit attempt ${attempt}: $($_.Exception.Message)" }
            if ($null -eq $process -or $process.HasExited -or $process.WaitForExit(5000)) { break }
        }
    }
    foreach ($item in @($targetSheet, $sourceSheet, $confirmationSheet, $inventorySheet, $book, $excel)) {
        Release-ComObject $item
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [CmmrOleMessageFilter]::Revoke()
    if ($null -ne $process) {
        if (-not $process.HasExited -and -not $process.WaitForExit(5000)) {
            Write-Warning "Excel PID $excelPid remains after graceful Quit; not force-terminated."
        }
        $process.Dispose()
    }
}
