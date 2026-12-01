$ErrorActionPreference = 'Stop'
$tokens = $null
$errors = $null
$path = Join-Path $PSScriptRoot '..\scripts\Refresh-HkIbPo.ps1'
$ast = [Management.Automation.Language.Parser]::ParseFile(
    $path, [ref]$tokens, [ref]$errors
)
if ($errors.Count) { throw ($errors.Message -join '; ') }
$helperPath = Join-Path $PSScriptRoot '..\scripts\Update-CmmrSupportability.ps1'
$helpers = [Management.Automation.Language.Parser]::ParseFile(
    $helperPath, [ref]$tokens, [ref]$errors
)
foreach ($name in @(
    'Get-NormalizedKey', 'ConvertTo-Number', 'Add-ToMap', 'Get-CmmrHkWeekly',
    'Get-IbPoPlan', 'Get-IbPoDsPlan', 'Get-IbPoWeeklyPlan', 'Get-IbPoZeroBlankFormat',
    'Get-IbPoCellFormats', 'Assert-IbPoProtection'
)) {
    $tree = if ($name -in @('Get-NormalizedKey', 'ConvertTo-Number', 'Add-ToMap')) { $helpers } else { $ast }
    $node = $tree.Find({
        param($n)
        $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name
    }, $true)
    . ([scriptblock]::Create($node.Extent.Text))
}
function Assert-Equal($Actual, $Expected, $Context) {
    if ($Actual -ne $Expected -or ($null -eq $Actual) -ne ($null -eq $Expected)) {
        throw "${Context}: expected '$Expected', found '$Actual'."
    }
}
$s = [Array]::CreateInstance([object], [int[]]@(11, 104), [int[]]@(1, 1))
$t = [Array]::CreateInstance([object], [int[]]@(6, 22), [int[]]@(1, 1))
$dates = @('2026-11-20','2026-11-29','2026-12-01','2026-12-20','2026-12-21',
    '2026-11-29','2026-12-11','2026-12-25','2027-01-08','2026-12-11')
$s[5,2] = 4815.0
$s[5,7] = 5861.0
$s[5,11] = 5864.0
for ($i=0; $i -lt $dates.Count; $i++) {
    $s[6,($i+2)] = ([datetime]$dates[$i]).ToOADate()
}
$s[7,1]='SKU-SG'; $s[8,1]='SKU-DS'; $s[9,1]='EXACT'; $s[10,1]='Grand Total'
$s[7,2]=2.0; $s[7,3]=3.0; $s[7,4]=4.0; $s[7,5]=5.0; $s[7,6]=1000.0
$s[8,7]=2.0; $s[8,8]=3.0; $s[8,9]=4.0; $s[8,10]=5.0; $s[8,11]=7.0
$s[9,2]=10.0; $s[10,2]=9999.0
$s[11,1]='EP2-50024'; $s[11,8]=1.0
$s[5,12]=5861.0; $s[6,12]=([datetime]'2026-11-20').ToOADate(); $s[8,12]=3.0
$s[5,100]=5864.0; $s[6,100]=([datetime]'2026-12-11').ToOADate(); $s[11,100]=1.0
$t[1,12]='sku-sg'; $t[1,20]=0.0; $t[1,22]=1000.0
$t[2,12]='SKU-DS'; $t[2,20]=21.0; $t[2,22]=1000.0
$t[3,12]='EXACT'; $t[3,20]=0.0; $t[3,22]=10.0
$t[4,12]='MISSING'; $t[4,20]=1.0; $t[4,22]=0.0
$t[5,12]='SKU-DS'; $t[5,20]=22.0; $t[5,22]=0.0
$t[6,12]='EP2-50024'; $t[6,20]=1.0; $t[6,22]=1.0
$h = [Array]::CreateInstance([object], [int[]]@(8, 10), [int[]]@(1, 1))
$h[3,1]='Sum of Total Confirmed Qty'; $h[3,2]='Date to release'; $h[3,3]='ShipTo Ctry'
$h[5,1]='SKU'
$releaseDates = @('2026-11-20','2026-11-25','2026-11-27','2026-12-04',
    '2026-12-11','2026-12-25','2027-01-01','2027-02-05','2027-02-12')
for ($i=0; $i -lt $releaseDates.Count; $i++) {
    $h[4,($i+2)] = ([datetime]$releaseDates[$i]).ToOADate()
    $h[5,($i+2)] = 'HK'
}
$h[6,1]='SKU-SG'; $h[7,1]='EXACT'; $h[8,1]='Grand Total'
$h[6,3]=1.0; $h[6,4]=1.0; $h[6,5]=2.0; $h[6,6]=5.0
$h[6,7]=4.0; $h[6,8]=10.0; $h[6,9]=1.0
$h[7,2]=2.0; $h[7,4]=9.0
$h[5,10]='TW'; $h[6,10]=9999.0; $h[8,3]=9999.0
$d = [Array]::CreateInstance([object], [int[]]@(8, 7), [int[]]@(1, 1))
$d[3,1]='Sum of Total Confirmed Qty'; $d[3,2]='Date to release'; $d[3,3]='ShipTo Ctry'
$d[5,1]='SKU'
$dsDates = @('2026-11-20','2026-11-27','2026-12-11','2026-12-25','2027-01-08','2027-01-15')
for ($i=0; $i -lt $dsDates.Count; $i++) {
    $d[4,($i+2)] = ([datetime]$dsDates[$i]).ToOADate()
    $d[5,($i+2)] = 'HK'
}
$d[6,1]='SKU-DS'; $d[7,1]='EP2-50024'; $d[8,1]='Grand Total'
$d[6,2]=3.0; $d[6,3]=2.0; $d[6,4]=6.0; $d[6,5]=5.0; $d[6,6]=4.0
$d[7,4]=2.0; $d[8,4]=9999.0; $d[5,7]='SG'; $d[6,7]=9999.0
$inventory = [Array]::CreateInstance([object], [int[]]@(5, 10), [int[]]@(1, 1))
$inventory[1,1]='Material'; $inventory[1,9]='Stock I'; $inventory[1,10]='Not stock I'
$inventory[2,1]='SKU-SG'; $inventory[2,9]=0.5; $inventory[2,10]=1000.0
$inventory[3,1]='sku-sg'; $inventory[3,9]=0.5; $inventory[3,10]=1000.0
$inventory[4,1]='EXACT'; $inventory[4,9]=1.0; $inventory[4,10]=0.0
$inventory[5,1]='INV-ONLY'; $inventory[5,9]=11.0
$p = Get-IbPoPlan $s $t ([datetime]'2026-11-26') $h $d $inventory
Assert-Equal $p.SG[0,0] 2.0 'Delivery date plus seven days, equality, and weekly HK aggregation'
Assert-Equal $p.SG[0,1] 2.0 'Write HK quantity, not larger IB quantity'
Assert-Equal $p.SG[0,2] 4.0 'Skip insufficient and empty future weeks'
Assert-Equal $p.SG[0,3] 10.0 'Take third populated Friday beyond three calendar weeks'
Assert-Equal $p.SGHeaders[0,0] ([datetime]'2026-12-04').ToOADate() 'First SG Friday'
Assert-Equal $p.SGHeaders[0,1] ([datetime]'2026-12-25').ToOADate() 'Skip empty SG Fridays'
Assert-Equal $p.SGHeaders[0,2] ([datetime]'2027-01-01').ToOADate() 'Third populated SG Friday'
Assert-Equal $p.DS[1,0] 5.0 'DS uses unshifted overdue and current-week Sunday delivery dates'
Assert-Equal $p.DS[1,1] 6.0 'DS combines both plants and writes smaller HK quantity'
Assert-Equal $p.DS[1,2] 4.0 'DS skips insufficient week and takes next populated Friday'
Assert-Equal $p.DS[1,3] 0.0 'Unused DS slot remains numeric zero'
Assert-Equal $p.DSHeaders[0,0] ([datetime]'2026-12-11').ToOADate() 'DS uses original delivery week without adding seven days'
Assert-Equal $p.DSHeaders[0,1] ([datetime]'2027-01-08').ToOADate() 'DS compact Friday'
Assert-Equal $p.DSHeaders[0,2] $null 'Unused DS date remains blank'
Assert-Equal $p.SG[2,0] 11.0 'Combine current and overdue IB, add column I inventory once, and compare with combined HK'
Assert-Equal $p.DS[4,0] 5.0 'Nonzero T selects DS but is no longer its quantity threshold'
Assert-Equal $p.DS[4,1] 6.0 'DS compares against HK, not T'
Assert-Equal $p.DS[5,1] 2.0 'DS includes IB source columns after CN and equality'
Assert-Equal $p.DS[3,0] 0.0 'Missing DS product writes numeric zero'
Assert-Equal $p.DS[5,2] 0.0 'Insufficient or absent weekly IB writes numeric zero'
Assert-Equal $p.DS[0,0] $null 'SG row does not write DS'
Assert-Equal $p.SG[1,0] $null 'DS row does not write SG'
$withoutHk = $h.Clone()
for ($column=2; $column -le 10; $column++) { $withoutHk[5,$column]='TW' }
$noSgHkPlan = Get-IbPoPlan $s $t ([datetime]'2026-11-26') $withoutHk $d $inventory
foreach ($row in @(0,2)) {
    for ($column=0; $column -lt 4; $column++) {
        Assert-Equal $noSgHkPlan.SG[$row,$column] 0.0 'Missing SG HK writes numeric zero'
    }
}
Assert-Equal $noSgHkPlan.SGHeaders[0,0] $null 'Missing SG HK leaves future dates blank'
Assert-Equal $noSgHkPlan.DS[1,0] $p.DS[1,0] 'Missing SG HK preserves DS results'
$withoutDsHk = $d.Clone()
for ($column=2; $column -le 7; $column++) { $withoutDsHk[5,$column]='SG' }
$noDsHkPlan = Get-IbPoPlan $s $t ([datetime]'2026-11-26') $h $withoutDsHk $inventory
foreach ($row in @(1,3,4,5)) {
    for ($column=0; $column -lt 4; $column++) {
        Assert-Equal $noDsHkPlan.DS[$row,$column] 0.0 'Missing HK writes numeric zero, not SG confirmations'
    }
}
for ($column=0; $column -lt 3; $column++) {
    Assert-Equal $noDsHkPlan.DSHeaders[0,$column] $null 'Missing HK leaves future dates blank'
}
Assert-Equal $noDsHkPlan.SG[0,0] $p.SG[0,0] 'Missing DS HK does not change SG results'
Assert-Equal $noDsHkPlan.SG[0,3] $p.SG[0,3] 'Missing DS HK preserves future SG results'
$insufficient = $d.Clone()
$insufficient[6,4] = 11.0
$insufficient[7,4] = 3.0
$shortPlan = Get-IbPoPlan $s $t ([datetime]'2026-11-26') $h $insufficient $inventory
Assert-Equal $shortPlan.DS[1,1] 4.0 'Insufficient first future week is skipped globally'
Assert-Equal $shortPlan.DS[1,3] 0.0 'Unused DS slot remains numeric zero'
Assert-Equal $shortPlan.DSHeaders[0,2] $null 'Unused DS date remains blank'
$noStock = $inventory.Clone()
$noStock[4,9]=0.0
$noStockPlan = Get-IbPoPlan $s $t ([datetime]'2026-11-26') $h $d $noStock
Assert-Equal $noStockPlan.SG[2,0] 0.0 'Insufficient combined current and overdue supply writes zero, not partial HK quantity'
$inventoryOnlyTarget = $t.Clone()
$inventoryOnlyTarget[3,12]='INV-ONLY'
$inventoryOnlyHk = $h.Clone()
$inventoryOnlyHk[7,1]='INV-ONLY'
$inventoryOnlyHk[7,5]=1.0
$inventoryOnlyPlan = Get-IbPoPlan $s $inventoryOnlyTarget ([datetime]'2026-11-26') $inventoryOnlyHk $d $inventory
Assert-Equal $inventoryOnlyPlan.SG[2,0] 11.0 'Inventory alone can cover current and overdue HK without any IB row'
Assert-Equal $inventoryOnlyPlan.SG[2,1] 0.0 'Do not reuse inventory for future weeks'
$pooledInventory = $inventory.Clone()
$pooledInventory[2,9]=0.0; $pooledInventory[3,9]=0.0; $pooledInventory[4,9]=0.0
$pooledInventory[2,1]='EXACT'; $pooledInventory[2,9]=0.5
$pooledInventory[3,1]='exact'; $pooledInventory[3,9]=0.5
$pooledPlan = Get-IbPoPlan $s $t ([datetime]'2026-11-26') $h $d $pooledInventory
Assert-Equal $pooledPlan.SG[2,0] 11.0 'Sum inventory I across duplicate normalized SKU keys'
$beforeXml = [xml]@'
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles><Style ss:ID="Default" ss:Name="Normal">
 <Font ss:Color="#000000" ss:Size="11"/><NumberFormat ss:Format="#"/>
 </Style></Styles>
 <Worksheet><Table><Row ss:Index="4"><Cell ss:Index="23">
 <Data ss:Type="Number">0</Data></Cell></Row></Table></Worksheet>
</Workbook>
'@
$afterXml = [xml]@'
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles><Style ss:ID="Default" ss:Name="Normal">
 <Font ss:Color="#000000" ss:Size="11"/><NumberFormat ss:Format="#"/>
 </Style><Style ss:ID="copy" ss:Parent="Default">
 <NumberFormat ss:Format="#"/></Style></Styles>
 <Worksheet><Table><Row ss:Index="4"><Cell ss:Index="23" ss:StyleID="copy">
 <Data ss:Type="Number">0</Data></Cell></Row></Table></Worksheet>
</Workbook>
'@
$beforeFormats = Get-IbPoCellFormats $beforeXml 4 32
$afterFormats = Get-IbPoCellFormats $afterXml 4 32
Assert-Equal $afterFormats.Count $beforeFormats.Count 'Explicit equivalent style must not change effective cell format count'
Assert-Equal $afterFormats['4,23'].Other $beforeFormats['4,23'].Other 'Inherited font remains unchanged'
$emptyValues = [Array]::CreateInstance([object], [int[]]@(4,32), [int[]]@(1,1))
$beforeState = @{
    'CMMR Supportability' = @{
        Formula=$emptyValues; Row=1; Column=1; Address='$A$1:$AF$4'; Format=$beforeFormats
    }
}
$afterState = @{
    'CMMR Supportability' = @{
        Formula=$emptyValues; Row=1; Column=1; Address='$A$1:$AF$4'; Format=$afterFormats
    }
}
Assert-IbPoProtection $beforeState $afterState
$changedFontXml = [xml]($afterXml.OuterXml.Replace(
    '<Style ss:ID="copy" ss:Parent="Default">',
    '<Style ss:ID="copy" ss:Parent="Default"><Font ss:Color="#FF0000"/>'
))
$afterState['CMMR Supportability'].Format = Get-IbPoCellFormats $changedFontXml 4 32
$fontRejected = $false
try { Assert-IbPoProtection $beforeState $afterState }
catch {
    if ($_.Exception.Message -notlike '*Cell formatting changed*') { throw }
    $fontRejected = $true
}
Assert-Equal $fontRejected $true 'Do not permit font-color changes'
$changedFormatXml = [xml]$afterXml.OuterXml
$ns = [Xml.XmlNamespaceManager]::new($changedFormatXml.NameTable)
$ns.AddNamespace('s', 'urn:schemas-microsoft-com:office:spreadsheet')
$numberFormat = $changedFormatXml.SelectSingleNode("//s:Style[@s:ID='copy']/s:NumberFormat", $ns)
[void]$numberFormat.SetAttribute('Format', $ns.LookupNamespace('s'), '#;-#;;@')
$afterState['CMMR Supportability'].Format = Get-IbPoCellFormats $changedFormatXml 4 32
$dataFormatRejected = $false
try { Assert-IbPoProtection $beforeState $afterState }
catch {
    if ($_.Exception.Message -notlike '*Cell number format changed*') { throw }
    $dataFormatRejected = $true
}
Assert-Equal $dataFormatRejected $true 'Do not change W4 number format even to hide numeric zero'
$headerXml = [xml]($changedFormatXml.OuterXml.Replace('ss:Index="4"', 'ss:Index="3"'))
$afterState['CMMR Supportability'].Format = Get-IbPoCellFormats $headerXml 4 32
$headerFormatRejected = $false
try { Assert-IbPoProtection $beforeState $afterState }
catch {
    if ($_.Exception.Message -notlike '*Cell number format changed*') { throw }
    $headerFormatRejected = $true
}
Assert-Equal $headerFormatRejected $true 'Do not change W3 number format'
$dsSource = [Array]::CreateInstance([object], [int[]]@(11,52), [int[]]@(1,1))
$dsSource[5,1] = 'Material'
$dsSource[4,2] = 5861.0
$dsSource[4,7] = 5864.0
$dsSource[4,9] = '5864 Total'
$dsSource[4,10] = 4815.0
$dsSource[4,11] = 'Grand Total'
$dsDates = @{
    2='2026-11-20'; 3='2026-12-04'; 4='2026-12-05'; 5='2026-12-18'
    6='2027-03-01'; 7='2026-12-04'; 8='2026-12-11'; 10='2026-12-04'
}
foreach ($column in $dsDates.Keys) {
    $dsSource[5,$column] = ([datetime]$dsDates[$column]).ToOADate()
}
$dsSource[6,1] = 'SKU-A'
foreach ($column in 2..8) { $dsSource[6,$column] = [double]($column - 1) }
$dsSource[6,6] = 100.0
$dsSource[6,8] = 6.0
$dsSource[6,7] = 5.0
$dsSource[6,9] = 9999.0
$dsSource[6,10] = 9999.0
$dsSource[6,11] = 99999.0
$dsSource[7,1] = 'EXACT'; $dsSource[7,3] = 5.0
$dsSource[9,1] = 'OTHER-PLANT'; $dsSource[9,10] = 9999.0
$dsSource[10,1] = 'sku-a'; $dsSource[10,7] = 7.0
$dsSource[11,1] = 'Grand Total'; $dsSource[11,3] = 99999.0
$dsTarget = [Array]::CreateInstance([object], [int[]]@(8,22), [int[]]@(1,1))
foreach ($row in 1..4) { $dsTarget[$row,12] = 'sku-a' }
$dsTarget[1,20] = 120.0
$dsTarget[2,20] = 128.0
$dsTarget[3,20] = 129.0
$dsTarget[4,20] = 0.0
$dsTarget[5,12] = 'MISSING'; $dsTarget[5,20] = 1.0
$dsTarget[6,12] = 'OTHER-PLANT'; $dsTarget[6,20] = 1.0
$dsTarget[7,12] = 'EXACT'; $dsTarget[7,20] = 5.0
$dsTarget[8,12] = 'EXACT'; $dsTarget[8,20] = -1.0
$dsPlan = Get-IbPoDsPlan $dsSource $dsTarget ([datetime]'2026-11-30')
Assert-Equal $dsPlan.Eligible 4 'Inclusive per-SKU plant total threshold, including all dates'
Assert-Equal $dsPlan.Values[0,0] 15.0 'Combine both plants and duplicate SKU rows, including overdue, without shifting dates'
Assert-Equal $dsPlan.Values[0,1] 9.0 'Saturday falls after current Friday, and both plants sum into next bucket'
Assert-Equal $dsPlan.Values[0,2] 4.0 'Third fixed week'
foreach ($row in @(2,3,4,5)) {
    foreach ($column in 0..5) {
        Assert-Equal $dsPlan.Values[$row,$column] 0.0 'Insufficient total, T zero, missing SKU, and other plants write zero'
        if ($dsPlan.Values[$row,$column] -isnot [double]) {
            throw 'Ineligible DS output must be numeric double zero, not blank text.'
        }
    }
}
foreach ($column in 0..5) {
    Assert-Equal $dsPlan.Values[1,$column] $dsPlan.Values[0,$column] 'Equality writes the same weekly source quantities as a lower T'
}
Assert-Equal $dsPlan.Values[6,0] 5.0 'Plant total equal to positive T is eligible'
Assert-Equal $dsPlan.Values[7,0] 5.0 'Nonzero T, rather than positive T, controls eligibility'
foreach ($column in 0..2) {
    Assert-Equal $dsPlan.Headers[0,$column] `
        ([datetime]'2026-12-04').AddDays(7 * $column).ToOADate() 'Header uses source dates grouped by Friday'
}
foreach ($column in 3..5) {
    Assert-Equal $dsPlan.Headers[0,$column] 0.0 'Missing source week header is numeric zero'
    Assert-Equal $dsPlan.Values[0,$column] 0.0 'Missing quantities are numeric zero'
}
$gappedSource = $dsSource.Clone()
$gappedSource[5,5] = ([datetime]'2027-01-08').ToOADate()
$gappedPlan = Get-IbPoDsPlan $gappedSource $dsTarget ([datetime]'2026-12-06')
Assert-Equal $gappedPlan.Headers[0,0] $dsPlan.Headers[0,0] 'Sunday retains the same natural-week Friday'
Assert-Equal $gappedPlan.Headers[0,2] 0.0 'Do not compact across a missing week'
Assert-Equal $gappedPlan.Headers[0,5] ([datetime]'2027-01-08').ToOADate() 'Sixth consecutive week crosses year boundary'
Assert-Equal $gappedPlan.Values[0,5] 4.0 'Write sixth week quantity to AH'
$invalidSource = $dsSource.Clone()
$invalidSource[6,3] = 'not a quantity'
$invalidRejected = $false
try { $null = Get-IbPoDsPlan $invalidSource $dsTarget ([datetime]'2026-11-30') }
catch { $invalidRejected = $true }
Assert-Equal $invalidRejected $true 'Invalid source quantity must fail explicitly'
Assert-Equal (Get-IbPoZeroBlankFormat '[$-409]d-mmm;@') `
    '[$-409]d-mmm;-[$-409]d-mmm;;@' 'Hide missing header zero while preserving positive dates and text'
Assert-Equal (Get-IbPoZeroBlankFormat '0" a;b";-0;;"text"') `
    '0" a;b";-0;;"text"' 'Preserve quoted semicolons and existing text format'

$dsBeforeValues = [Array]::CreateInstance([object], [int[]]@(4,35), [int[]]@(1,1))
$dsAfterValues = $dsBeforeValues.Clone()
$dsAfterValues[3,29] = 0.0
$dsAfterValues[4,34] = 12.0
$dsBeforeState = @{
    'CMMR Supportability' = @{
        Formula=$dsBeforeValues; Row=1; Column=1; Address='$A$1:$AI$4'
        Format=(Get-IbPoCellFormats $beforeXml 4 35)
    }
}
$dsAfterState = @{
    'CMMR Supportability' = @{
        Formula=$dsAfterValues; Row=1; Column=1; Address='$A$1:$AI$4'
        Format=(Get-IbPoCellFormats $beforeXml 4 35)
    }
}
Assert-IbPoProtection $dsBeforeState $dsAfterState -DsOnly
$dsAfterValues[4,23] = 1.0
$protectedRejected = $false
try { Assert-IbPoProtection $dsBeforeState $dsAfterState -DsOnly }
catch {
    if ($_.Exception.Message -notlike '*Protected content changed*') { throw }
    $protectedRejected = $true
}
Assert-Equal $protectedRejected $true 'DS-only must protect W and all columns outside AC:AH'
$dsAfterValues[4,23] = $null
$dsAfterState['CMMR Supportability'].Format['3,29'] = @{
    Other=$dsBeforeState['CMMR Supportability'].Format['3,29'].Other
    NumberFormat='#;-#;;@'
}
Assert-IbPoProtection $dsBeforeState $dsAfterState -DsOnly -NumberFormats @{'3,29'='#;-#;;@'}
$unapprovedRejected = $false
try { Assert-IbPoProtection $dsBeforeState $dsAfterState -DsOnly }
catch {
    if ($_.Exception.Message -notlike '*Cell number format changed*') { throw }
    $unapprovedRejected = $true
}
Assert-Equal $unapprovedRejected $true 'Header format exceptions must be explicitly recorded'

$weeklySource = [Array]::CreateInstance([object], [int[]]@(9,78), [int[]]@(1,1))
$weeklySource[3,1] = 'Sum of Total Confirmed Qty'
$weeklySource[3,2] = 'Date to release'
$weeklySource[3,3] = 'ShipTo Ctry'
$weeklySource[5,1] = 'SKU'
$releaseDates = @{
    2='2026-12-04'; 3='2026-12-18'; 4='2026-12-11'; 5='2026-11-27'
    6='2026-12-25'; 7='2027-01-01'; 8='2027-01-08'; 9='2027-01-15'
    10='2027-01-22'; 11='2026-12-04'; 78='2027-01-01'
}
foreach ($column in $releaseDates.Keys) {
    $weeklySource[4,$column] = ([datetime]$releaseDates[$column]).ToOADate()
    $weeklySource[5,$column] = 'HK'
}
$weeklySource[5,6] = 'SG'
$weeklySource[6,1] = 'SKU-A'
foreach ($column in 2..11) { $weeklySource[6,$column] = [double]($column - 1) }
$weeklySource[6,5] = 999.0
$weeklySource[6,6] = 999.0
$weeklySource[6,7] = 4.0
$weeklySource[6,8] = 5.0
$weeklySource[6,9] = 6.0
$weeklySource[6,10] = 7.0
$weeklySource[6,11] = 8.0
$weeklySource[6,78] = 10.0
$weeklySource[7,1] = 'sku-a'; $weeklySource[7,2] = 2.0
$weeklySource[8,1] = 'SKU-B'; $weeklySource[8,2] = 20.0
$weeklySource[9,1] = 'Grand Total'; $weeklySource[9,2] = 99999.0
$weeklyTarget = [Array]::CreateInstance([object], [int[]]@(5,22), [int[]]@(1,1))
foreach ($row in 1..4) { $weeklyTarget[$row,12] = 'sku-a' }
$weeklyTarget[1,20] = 0.0
$weeklyTarget[2,12] = 'SKU-B'; $weeklyTarget[2,20] = 5.0; $weeklyTarget[2,22] = 6.0
$weeklyTarget[3,20] = 5.0; $weeklyTarget[3,22] = 5.0
$weeklyTarget[4,20] = 5.0; $weeklyTarget[4,22] = 4.0
$weeklyTarget[5,12] = 'MISSING'; $weeklyTarget[5,20] = 0.0
$weeklyPlan = Get-IbPoWeeklyPlan $weeklySource $weeklyTarget ([datetime]'2026-11-30')
Assert-Equal $weeklyPlan.Eligible 3 'W:AB uses T zero or strictly greater V, including missing-source target SKU'
Assert-Equal $weeklyPlan.WeekCount 6 'Take at most six weeks with nonzero HK quantities'
$expectedDates = @('2026-12-04','2026-12-11','2026-12-18','2027-01-01','2027-01-08','2027-01-15')
foreach ($column in 0..5) {
    Assert-Equal $weeklyPlan.Headers[0,$column] `
        ([datetime]$expectedDates[$column]).ToOADate() 'Sort unsorted releases, exclude history and non-HK weeks, and compact gaps'
    foreach ($row in @(2,3,4)) {
        Assert-Equal $weeklyPlan.Values[$row,$column] 0.0 'V equal to or below nonzero T and missing source quantities produce numeric zero'
    }
}
Assert-Equal $weeklyPlan.Values[0,0] 11.0 'T zero uses unshifted HK quantities and sums duplicate normalized SKUs'
Assert-Equal $weeklyPlan.Values[0,1] 3.0 'Write the second chronological release rather than source column order'
Assert-Equal $weeklyPlan.Values[0,3] 14.0 'Include HK data through source column BZ'
Assert-Equal $weeklyPlan.Values[1,0] 20.0 'V greater than nonzero T qualifies without IB PO or inventory comparisons'
$oneWeekSource = $weeklySource.Clone()
foreach ($row in 6..8) {
    foreach ($column in @(3,4,7,8,9,10,78)) { $oneWeekSource[$row,$column] = 0.0 }
}
$oneWeekPlan = Get-IbPoWeeklyPlan $oneWeekSource $weeklyTarget ([datetime]'2026-11-30')
Assert-Equal $oneWeekPlan.WeekCount 1 'Date headers with only zero HK quantities do not consume output weeks'
foreach ($column in 1..5) {
    Assert-Equal $oneWeekPlan.Headers[0,$column] $null 'Unused header cells are cleared, not zero-filled'
    foreach ($row in 0..4) {
        Assert-Equal $oneWeekPlan.Values[$row,$column] $null 'Unused data columns are cleared for every SKU, including ineligible rows'
    }
}

$weeklyAfterValues = $dsBeforeValues.Clone()
$weeklyAfterValues[3,23] = ([datetime]'2026-12-04').ToOADate()
$weeklyAfterValues[4,28] = 12.0
$weeklyAfterState = @{
    'CMMR Supportability' = @{
        Formula=$weeklyAfterValues; Row=1; Column=1; Address='$A$1:$AI$4'
        Format=(Get-IbPoCellFormats $beforeXml 4 35)
    }
}
Assert-IbPoProtection $dsBeforeState $weeklyAfterState -WeeklyOnly
foreach ($position in @(@(4,29), @(1,23))) {
    $weeklyAfterValues[$position[0],$position[1]] = 1.0
    $protectedRejected = $false
    try { Assert-IbPoProtection $dsBeforeState $weeklyAfterState -WeeklyOnly }
    catch {
        if ($_.Exception.Message -notlike '*Protected content changed*') { throw }
        $protectedRejected = $true
    }
    Assert-Equal $protectedRejected $true 'Weekly-only protects AC:AH and row 1'
    $weeklyAfterValues[$position[0],$position[1]] = $null
}
$weeklyAfterState['CMMR Supportability'].Format['4,23'] = @{
    Other=$dsBeforeState['CMMR Supportability'].Format['4,23'].Other
    NumberFormat='#;-#;;@'
}
Assert-IbPoProtection $dsBeforeState $weeklyAfterState -WeeklyOnly -NumberFormats @{'4,23'='#;-#;;@'}
$unapprovedRejected = $false
try { Assert-IbPoProtection $dsBeforeState $weeklyAfterState -WeeklyOnly }
catch {
    if ($_.Exception.Message -notlike '*Cell number format changed*') { throw }
    $unapprovedRejected = $true
}
Assert-Equal $unapprovedRejected $true 'Weekly data zero-format exceptions must be explicitly recorded'
Write-Output 'HK IB PO focused tests passed.'
