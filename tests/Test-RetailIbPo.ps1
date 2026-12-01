$ErrorActionPreference = 'Stop'
$tokens = $null
$errors = $null
foreach ($file in @('Update-CmmrSupportability.ps1', 'Refresh-HkIbPo.ps1', 'Refresh-RetailIbPo.ps1')) {
    $ast = [Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $PSScriptRoot "..\scripts\$file"), [ref]$tokens, [ref]$errors
    )
    if ($errors.Count) { throw ($errors.Message -join '; ') }
    foreach ($name in @('Get-NormalizedKey', 'ConvertTo-Number', 'Get-CmmrHkWeekly',
        'Get-IbPoWeeklyPlan', 'Get-IbPoDsPlan', 'Get-RetailIbPoPlan', 'Assert-RetailIbPoProtection',
        'Release-ComObject', 'Invoke-RetailAllSkuRead')) {
        $node = $ast.Find({
            param($n)
            $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name
        }, $true)
        if ($null -ne $node) { . ([scriptblock]::Create($node.Extent.Text)) }
    }
}
function Assert-Equal($Actual, $Expected, $Context) {
    if (-not [object]::Equals($Actual, $Expected)) { throw "${Context}: expected '$Expected', got '$Actual'." }
}
$h = [Array]::CreateInstance([object], [int[]]@(7, 78), [int[]]@(1, 1))
$h[3,1] = 'Sum of Total Confirmed Qty'; $h[3,2] = 'Date to release'; $h[3,3] = 'ShipTo Ctry'
$h[5,1] = 'SKU'; $h[6,1] = 'sku-a'; $h[7,1] = 'Grand Total'
$dates = @('2027-01-15', '2026-12-04', '2026-12-18', '2026-12-25', '2027-01-01', '2027-01-08')
for ($i = 0; $i -lt 6; $i++) {
    $h[4,($i+2)] = ([datetime]$dates[$i]).ToOADate()
    $h[5,($i+2)] = 'HK'; $h[6,($i+2)] = [double]($i+1)
    $h[7,($i+2)] = 9999.0
}
$h[4,8] = ([datetime]'2026-12-11').ToOADate(); $h[5,8] = 'TW'; $h[6,8] = 9999.0
$s = [Array]::CreateInstance([object], [int[]]@(8,52), [int[]]@(1,1))
$s[5,1] = 'Material'; $s[4,2] = 5861.0; $s[4,3] = 5864.0
$s[4,5] = '5864 Total'
$s[5,2] = ([datetime]'2026-11-20').ToOADate()
$s[5,3] = ([datetime]'2026-12-11').ToOADate()
$s[5,4] = ([datetime]'2027-02-05').ToOADate()
$s[6,1] = 'SKU-A'; $s[6,2] = 2.0; $s[6,3] = 3.0; $s[6,4] = 10.0; $s[6,5] = 9999.0
$s[7,1] = 'sku-a'; $s[7,2] = 1.0
$s[8,1] = 'Grand Total'; $s[8,2] = 9999.0
$t = [Array]::CreateInstance([object], [int[]]@(5,38), [int[]]@(1,1))
for ($r=1; $r -le 4; $r++) { $t[$r,14]='SKU-A' }
$t[1,29]=0.0; $t[1,38]=0.0
$t[2,29]=16.0; $t[2,38]=17.0
$t[3,29]=16.0; $t[3,38]=16.0
$t[4,29]=17.0; $t[4,38]=0.0
$t[5,14]='MISSING'; $t[5,29]=1.0; $t[5,38]=2.0
$p = Get-RetailIbPoPlan $h $s $t ([datetime]'2026-12-01')
Assert-Equal $p.Values.GetLength(1) 10 'Exactly five weeks per block'
Assert-Equal $p.Headers[0,0] ([datetime]'2026-12-04').ToOADate() 'Sort source weeks'
Assert-Equal $p.Headers[0,1] ([datetime]'2026-12-18').ToOADate() 'Skip non-HK week'
Assert-Equal $p.Headers[0,4] ([datetime]'2027-01-08').ToOADate() 'Keep only earliest five'
Assert-Equal $p.Values[0,0] 2.0 'AC zero qualifies'
Assert-Equal $p.Values[1,0] 2.0 'AL greater than AC qualifies'
Assert-Equal $p.Values[2,0] 0.0 'AL equal to AC is not SG eligible'
Assert-Equal $p.Values[3,5] 0.0 'Insufficient combined plant total'
Assert-Equal $p.Values[1,5] 3.0 'Equality uses both duplicate SKU rows and overdue'
Assert-Equal $p.Values[1,6] 3.0 'Fixed next DS week'
Assert-Equal $p.Values[0,5] 0.0 'AC zero not DS eligible'
Assert-Equal $p.Values[4,0] 0.0 'Missing Retail SKU'
Assert-Equal $p.Headers[0,7] 0.0 'Do not compact empty DS week'
Assert-Equal $t[2,29] 16.0 'AC input unchanged'
Assert-Equal $t[2,38] 17.0 'AL input unchanged'
for ($c=3; $c -le 7; $c++) { $h[6,$c]=0.0 }
$short = Get-RetailIbPoPlan $h $s $t ([datetime]'2026-12-01')
Assert-Equal $short.WeekCount 1 'One nonzero source week'
Assert-Equal $short.Headers[0,1] $null 'Unused SG header cleared'
Assert-Equal $short.Values[0,1] $null 'Unused SG quantity cleared'
$beforeValues = [Array]::CreateInstance([object], [int[]]@(5,48), [int[]]@(1,1))
$afterValues = $beforeValues.Clone()
$before = @{ 'Retail supportability' = @{ Formula=$beforeValues; Row=1; Column=1; Address='A1:AV5' } }
$after = @{ 'Retail supportability' = @{ Formula=$afterValues; Row=1; Column=1; Address='A1:AV5' } }
$afterValues[4,39]=1.0
Assert-RetailIbPoProtection $before $after 5
foreach ($position in @(@(4,38), @(1,39), @(4,29))) {
    $afterValues[$position[0],$position[1]]=1.0
    $rejected=$false
    try { Assert-RetailIbPoProtection $before $after 5 }
    catch {
        if ($_.Exception.Message -notlike 'Protected content changed:*') { throw }
        $rejected=$true
    }
    Assert-Equal $rejected $true 'Protect AL, row 1 and AC'
    $afterValues[$position[0],$position[1]]=$null
}
$field = [pscustomobject]@{
    PivotFilters = [pscustomobject]@{ Count=0 }
    AllItemsVisible = $false
    Items = @(
        [pscustomobject]@{ Name='EP2-65146'; Visible=$false },
        [pscustomobject]@{ Name='EP2-65229'; Visible=$true },
        [pscustomobject]@{ Name='OTHER'; Visible=$false }
    )
}
$field | Add-Member ScriptMethod PivotItems { return ,$this.Items }
$field | Add-Member ScriptMethod ClearManualFilter {
    foreach ($item in $this.Items) { $item.Visible=$true }
    $this.AllItemsVisible=$true
}
$allSkuData = Invoke-RetailAllSkuRead $field {
    foreach ($item in $field.Items) {
        if (-not $item.Visible) { throw 'Source was read before expanding all SKUs.' }
    }
    return ,$h
}
Assert-Equal $allSkuData.GetLength(1) 78 'Preserve source matrix shape'
Assert-Equal $field.Items[0].Visible $false 'Restore hidden SKU'
Assert-Equal $field.Items[1].Visible $true 'Restore selected SKU'
Assert-Equal $field.Items[2].Visible $false 'Restore other hidden SKU'
$field.AllItemsVisible=$false
$failed=$false
try { Invoke-RetailAllSkuRead $field { throw 'Simulated source read failure' } }
catch {
    if ($_.Exception.Message -ne 'Simulated source read failure') { throw }
    $failed=$true
}
Assert-Equal $failed $true 'Surface source read errors'
Assert-Equal $field.Items[0].Visible $false 'Restore filter after failed read'
Assert-Equal $field.Items[1].Visible $true 'Keep original selection after failed read'
$field.PivotFilters.Count=1
$failed=$false
try { Invoke-RetailAllSkuRead $field { throw 'Must not read unsupported filters' } }
catch {
    if ($_.Exception.Message -notlike '*label/value filters*') { throw }
    $failed=$true
}
Assert-Equal $failed $true 'Reject unsupported label/value filters before reading'
Write-Output 'Retail inbound mapping, SKU filter restoration, eligibility, blanks and protection tests passed.'
