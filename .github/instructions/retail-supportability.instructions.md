# Retail Supportability Report Refresh

When the user says
"Run CMMR supportability report refresh and Retail supportability report refresh":

1. Use `scripts/Update-SupportabilityReports.ps1` as the authoritative
   combined implementation.
2. Run only:

   `powershell -ExecutionPolicy Bypass -File .\scripts\Update-SupportabilityReports.ps1 -SourceWorkbookPath "<source>"`

3. Do not create an alternative implementation.
4. Report success only when both refreshes and their validations succeed.
5. CMMR `X:AA` refresh functionality has been removed. Preserve those
   columns and their existing headers without updating them.
6. The user manually replaces `HK all OOR` and refreshes `HK OOR Pivot`
   before running the combined entry point. The combined entry point must not
   perform either operation.

The Retail implementation is `scripts/Update-RetailSupportability.ps1`.

## Workbooks

- The source and default destination are the same workbook:
  `1_HK CMMR+RT Order and Supply data CLI.xlsx`.
- CMMR destination worksheet: `CMMR Supportability`.
- Retail destination worksheet: `Retail supportability`.
- Both sheets were copied from the original reports; retain the originals
  unchanged and do not refresh them by default.
- Each implementation opens the unified workbook once read/write and saves,
  closes, and releases it without duplicating the COM workbook reference.
- Explicit legacy `-CmmrDestinationWorkbookPath` and
  `-RetailDestinationWorkbookPath` arguments remain supported. A separate
  destination workbook defaults to its original `Supportability` sheet.
- The individual Retail entry point accepts `-DestinationSheetName` for an
  explicitly selected worksheet; omitting `-DestinationWorkbookPath` uses
  the unified workbook and `Retail supportability`.
- The unified `Retail supportability` sheet uses the compact layout below
  after column deletions.
- An explicitly selected separate legacy destination retains its original
  layout: Product ID `P`, monthly actuals `U:W`, open orders `AS:BA`, future
  headers `AU3:BA3`, and weekly actuals `BT`.
- DC inventory refresh logic has been removed for all Retail destinations,
  including the legacy `CF`, `CH`, and `CJ` columns. Do not retain a legacy
  inventory branch or recreate the removed columns.
- Before any destination write, confirm that row 3 of the expected Product
  ID column contains `Product ID`; stop on a layout mismatch.

## Retail product matching

- Match source SKU or Material to destination `Retail supportability` Product ID in
  column `N`.
- Destination product data begins at row 4.
- Write numeric `0` for unmatched Product IDs.

## Retail Task 1 - DS Open Order

- Source: `HK OOR pivot!N:T` only; do not include columns `U:V`.
- Sum Open Order Qty for SoldTo Nbr `5395802` by SKU.
- Match SKU to destination Product ID in `N` and write values to `AC`
  beginning at row 4, including numeric zero for unmatched products.
- Locate the `SKU` and SoldTo `5395802` columns from row 8 within `N:T`;
  do not assume SKU is in `P`. The current PivotTable has SKU in `O`
  and SoldTo `5395802` quantities in `Q`.
- If SoldTo `5395802` is absent from `N8:T8`, warn and write numeric `0`
  to the DS-order destination for all product rows. Do not use `U:V`.
  A missing or duplicate SKU header remains an explicit error.
- This missing-customer/no-order zero-as-blank result is user-accepted normal
  behavior. Retain the diagnostic in logs, but omit it from routine user-facing
  progress and completion messages. Do not pause or retry solely for this case.
  Continue to verify the result and report genuine processing/validation errors.
- Format unified destination `AC` from row 4 onward as `#,##0;-#,##0;;@`
  so numeric zero displays as blank, in both full and DS-only refreshes.
- For an explicitly requested DS-order-only correction, run the individual
  Retail script with `-DsOpenOrdersOnly`. Read only the DS PivotTable and
  destination Product IDs; write and validate only `AC` from row 4 onward
  (`AS` for a separate legacy destination). Preserve formatting except for
  the unified `AC` zero-as-blank number format above, and
  skip monthly actuals, weekly orders/actuals, and BB inventory formulas.

## Retail Task 2 - Weekly Open Order

- Source: `HK OOR pivot!Y:AP`.
- Use Requested Del. Dte and Open Order Qty for SoldTo Nbr `5395802`.
- `AD` contains quantities dated on or before the refresh week's Friday,
  including overdue quantities. Do not change `AD3`.
- Group future quantities into calendar-week buckets ending Friday.
- Skip future buckets whose total quantity is zero.
- Write up to seven non-empty future buckets consecutively to `AE:AK`.
- Write each retained Friday to `AE3:AK3` with number format `mm/dd`.
- Clear unused `AE3:AK3` headers and write numeric zero to unused data cells.
- Preserve the existing number format in `AD:AK`.

## Retail Task 3 - Monthly Actual SI

- Source: `DDR pivot!A:AC`.
- Use displayed month order and Delivery Qty for Sold-to Party `5395802`.
- Write the first three months to destination columns `P:R`.
- Write numeric zero for missing months.

## Retail Task 4 - DC Available Stock (removed)

This task is no longer used. Do not aggregate or copy inventory values into
the former inventory columns for any destination. Inventory sheet generation
in `Update-CmmrRt.ps1` is unchanged. The new unified-workbook BB lookup below
is separate from this removed task.

## Retail Task 5 - Dynamic Weekly Actual SI

- Source: `DDR pivot!AI:CZ`.
- Sum Delivery Qty for Sold-to Party `5395802`.
- Write the result to destination column `BA`.
- Format `BA` as a zero-decimal number and display numeric zero as blank.
- Monday through Thursday: use the previous Monday through Sunday.
- Friday through Sunday: use the current Monday through Friday.

## Independent Retail inbound PO extension

On 2026-12-01 the user first requested documentation, then authorized
implementation and a trial on `test CLI.xlsx` only. The independent entry
point is `scripts\Refresh-RetailIbPo.ps1 -WorkbookPath "<authorized workbook>"`.
After accepting the corrected trial on 2026-12-01, the user requested adding
this verified command to `refresh surface inbound PO`. Future execution
requests for that shortcut run CMMR WeeklyOnly, CMMR DsOnly, then Retail
against the formal workbook as documented in `.github\copilot-instructions.md`.
Updating the shortcut itself does not authorize an immediate workbook run.
Do not change the existing CMMR inbound PO script or rules. Keep this shortcut
separate from `refresh HK all surface reports`.

- Map the CMMR `T` condition/input reference to Retail `AC` (DS Order).
  This is a rule-reference mapping, not permission to overwrite Retail AC.
- Map CMMR `W:AB` to Retail `AM:AQ` (SGDC IB, Release Date), reducing six
  weeks to five. Apply the corresponding five-week headers to `AM3:AQ3`.
- The user confirmed the Retail SGDC eligibility condition is `AL > AC`
  **or** `AC = 0`, corresponding to CMMR `V > T or T = 0`. AL is a
  read-only condition input, not a destination. Otherwise follow the
  confirmed CMMR weekly selection and zero/blank rules with five weeks.
- Map CMMR `AC:AH` to Retail `AR:AV` (DS IB, RSD), reducing six weeks to
  five. Apply the corresponding five-week headers to `AR3:AV3`.
- The user confirmed the source substitutions: keep `IB PO pvt!CA:DZ`
  unchanged, replace `CMMR pvt!A:BZ` with `RT pvt!A:BZ`, and map
  `CMMR INV` to `Retail INV`.
- For `AM:AQ`, use `RT pvt!A:BZ` HK confirmed quantities by Date to release,
  selecting the earliest five nonzero weeks from the current week onward.
  For `AR:AV`, keep the CMMR DS source and Plant 5861+5864 aggregation,
  replacing the T reference with Retail AC and using five fixed
  Friday-ending buckets: AC must be nonzero and the per-SKU plant total
  must be greater than or equal to AC.
- The inventory-sheet substitution is a source-name mapping only. The
  confirmed CMMR inbound modes do not compare or copy inventory; do not
  reintroduce the obsolete default branch's inventory comparisons or add
  an inventory update without a new explicit business rule.
- Retail Product ID is in `N3`, with product data beginning at row 4.
  Match Retail SKUs; do not directly copy CMMR product-row results.
- Preserve Retail `AL`, row 1, all existing formatting, and all cells
  outside the eventually authorized inbound header/data ranges.
- Read-only inspection confirmed `AL` is Total with formulas summing
  `AD:AK`, and `AW` sums inbound quantities in `AM:AV`. The confirmed Retail
  counterpart of CMMR `V` is `AL`. The source substitutions above are now
  confirmed. The test workbook's RT pvt layout was verified through Excel COM:
  metadata row 3, dates row 4, SKU/countries row 5, products from row 6.
- Reuse the accepted CMMR planners through read-only SKU/AC/AL input
  adaptation and retain only their first five output weeks. Do not execute
  the CMMR entry point. Include hidden/filtered product rows using the
  UsedRange-bounded Formula scan, not End or Find.
- Write only AM3:AV3 and AM:AV from row 4 through the last Retail product.
  Preserve formatting except the accepted missing-DS-date zero-blank header
  number format. Validate numeric zero displays blank, protected content and
  report formatting before saving and after reopening. Restore Automatic
  calculation before the single save; disable AutoSave during changes.
- On 2026-12-01 the user authorized temporarily removing the RT pvt manual
  SKU filter to read all SKUs, restoring the original selection, and rerunning
  AM:AV in the test workbook. Preserve Plant, date and all other filters.
  Perform this temporary expansion in a read-only Excel COM session, restore
  the SKU selection even on read failure, and close without saving. Reopen
  the original workbook for the protected destination write so expanded pivot
  styles/UsedRange never persist. Do not refresh the source or modify CMMR.
  Reject unsupported SKU label/value filters explicitly before any write.

## Standard refresh protection requirements

- For the unified workbook, only write destination columns `P:R`, `AC:AK`,
  `BA`, and the BB product-row formulas below from row 4 onward, plus headers
  `AE3:AK3`.
- Do not change row 1, `AD3`, or column `AL` (values, formulas, or formatting).
- Preserve all existing cell formatting and number formats, except set
  populated `AE3:AK3` headers to `mm/dd` and format `AC` and `BA` as zero-decimal
  number with numeric zero displayed as blank.
- Do not change any other values, formulas, conditional formatting, widths,
  heights, grouping, filters, sorting, outlines, freeze panes, PivotTables,
  charts, shapes, links, names, or workbook structure.
- Open a separate source workbook read-only, or open the unified source and
  destination once read/write. Save the destination once and validate every
  written value after saving.
- Restore Automatic calculation before saving and validate that it remains
  Automatic afterward.
- Retry graceful Excel Quit twice; report any remaining script-owned Excel
  PID after COM release without force-terminating it.
- Retry transient rejected Excel COM operations for at most 10 seconds, then
  report the exact operation that failed.

## Controlled recovery in the combined refresh

- Retry only Retail, at most once, when a batch cell write fails with
  `InvokeMethodOnNull`, no destination save has been attempted, and the
  script-owned Excel process has exited after the existing graceful cleanup.
- Do not retry other errors, save or validation failures, or an attempt whose
  Excel process remains running. Never force-terminate Excel.
- Do not rerun inventory or CMMR; their saved results remain unchanged.
- Include the destination workbook, worksheet, failed row/column range,
  save-attempt state, and call stack in failure diagnostics.
- If the one retry fails, stop and surface the error. The individual Retail
  script still performs one attempt and reports whether recovery is safe;
  the combined entry point owns the single retry.

## Retail BB - Live inventory lookup

- On every unified-workbook refresh, write XLOOKUP formulas in `BB` only for
  rows with a nonblank Product ID in `N`, beginning at row 4.
- Match `N` against the same workbook's `Retail INV!A:A` (Material), returning
  `Retail INV!J:J` (DTV Supply without open DO & Open Order).
- Use `=XLOOKUP(N4,INDIRECT("'Retail INV'!A:A"),INDIRECT("'Retail INV'!J:J"),0)`
  for row 4, with the corresponding row number for each product.
- Keep INDIRECT: the preceding inventory refresh deletes and recreates
  `Retail INV`; direct sheet references would become `#REF!`.
- Use the first match, case-insensitively; unmatched products return zero.
- Preserve BB formatting, blank-product rows, BB3, and row 1. Existing `#`
  number formats display numeric zero as blank.
- Validate the source Material header, each written formula and its result,
  and unchanged BB number formats before and after the single save.
- Do not add BB formulas to explicitly selected separate legacy reports.
