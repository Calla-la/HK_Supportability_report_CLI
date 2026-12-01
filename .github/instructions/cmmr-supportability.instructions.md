# CMMR Supportability Report Refresh

When the user says "Run CMMR supportability report refresh":

1. Use `scripts/Update-CmmrSupportability.ps1` as the authoritative
   implementation.
2. Run only:

   `powershell -ExecutionPolicy Bypass -File .\scripts\Update-CmmrSupportability.ps1 -SourceWorkbookPath "<source-path>"`

3. Do not create an alternative implementation.
4. Do not perform unnecessary previews, repeated reads, or intermediate checks.
5. Report whether processing and final validation succeeded.
6. If processing or validation fails, report the exact failure and do not
   report success.

The standard CMMR `X:AA` confirmation refresh has been removed. Neither the
standard individual nor the combined supportability refresh updates
`X:AA` or `X3:AA3`. Preserve that region during standard refreshes.
Only the separately authorized independent IB PO `-WeeklyOnly` mode below
may update `W:AB`; never invoke it as part of a standard report refresh.

## Workbooks

For an explicitly requested monthly-only refresh, run the authoritative
script with `-MonthlyOnly`. This mode reads only `DDR pivot!A:AC` and the
destination Product IDs, writes and validates only the monthly data range
(`N:P` in the unified workbook), and does not refresh open orders, inventory,
weekly actuals, or Retail.

- Source: `1_HK CMMR+RT Order and Supply data CLI.xlsx`
- Destination: the source workbook itself
- Destination worksheet: `CMMR Supportability`
- Price-list dependency: original `PL 0922` was copied as `CMMR PL` in the
  unified workbook. Related CMMR formulas reference `CMMR PL` locally; do not
  recopy or refresh the price list during report refreshes.
- The original `CMMR Supportability Report_CLI+++++.xlsx` is retained
  unchanged, not used as the default destination.
- The unified workbook uses monthly actuals `N:P`, open orders `R:U`,
  inventory `AK`, and weekly actuals `AL`. Do not write to `V` or `AM`
  and any columns to its right.
- Explicit separate legacy destinations retain monthly actuals `O:Q`,
  open orders `S:V`, inventory `AM`, and weekly actuals `AN`.
- For an explicitly requested legacy separate-workbook refresh,
  `-DestinationWorkbookPath "<destination-path>"` remains supported and
  defaults to worksheet `Supportability`. `-DestinationSheetName` can
  explicitly select a worksheet.
- When source and destination are the same file, open it once read/write.
  Never open a second read-only copy or close/release the same COM workbook
  twice. For separate files, keep the source read-only as before.

## Product matching

- Match source `SKU` or `Material` to destination `Product ID` in column `L`.
- Destination product data begins on row 4.
- Include filtered-out and hidden product rows. Determine the last data row
  from column contents within UsedRange without changing filters; Excel
  `End(xlUp)` and `Find` can skip trailing filtered rows.
- A source product that is absent from a required PivotTable contributes
  numeric `0`.

## Task 1 - Open orders

For an explicitly requested open-orders-only update, use
`-OpenOrdersOnly` with the authoritative CMMR script. This mode writes and
validates only `R:U` in the unified destination, preserving formatting and
skipping all other report updates and Retail.
Do not combine it with another `Only` mode.

For an explicitly requested U-column-only correction in the unified workbook,
use `-UOnly` instead. It uses the same SoldTo `1001089` aggregation and
updates only `U4:U<last-product-row>`, preserving all other columns, row 1,
formatting, and Retail. Do not combine it with another `Only` mode.

Write values to unified destination columns `R:U`:

- `R`: From `HK OOR Pivot!A:K`, sum values for SoldTo Nbr `5395800`
  and `5395801` by SKU.
- `S`: From `HK OOR Pivot!A:K`, sum values for SoldTo Nbr `5395799`
  by SKU.
- `T`: From `HK OOR Pivot!N:V`, sum values for SoldTo Nbr `5395800`,
  `5395799`, and `5395801` by SKU.
- `U`: From `HK OOR Pivot!A:K`, sum values for SoldTo Nbr `1001089`
  by SKU.

## Task 2 - Monthly Actual SI

- Use this same monthly logic for the full CMMR refresh, the combined
  supportability refresh (including `refresh HK all surface reports`), and
  `-MonthlyOnly`. It is not a one-off monthly-only correction.
- Source: `DDR pivot!A:AC`.
- Use the calendar months currently displayed by the PivotTable, in display
  order.
- For each SKU/Material and month, sum Delivery Qty for Sold-to Party
  `5395800`, `5395801`, and `5395799`, matching destination Product ID in `L`.
- Write the first three displayed months to unified destination columns
  `N`, `O`, and `P` (October, November, December for the current quarter).
- If fewer than three months are displayed, write numeric `0` for each
  missing month, including the second and third months when absent.
- In the unified destination, format `N:P` product data from row 4 onward
  as `#,##0;-#,##0;;@` so numeric zero displays as blank. Do not write empty
  strings instead of numeric zero or change row 1.

## Task 3 - DC Available Stock

- For an explicitly requested inventory-only update, use `-InventoryOnly`
  with the authoritative CMMR script. Read `CMMR INV` and destination Product
  IDs, write and validate only unified destination `AK` from row 4 onward,
  preserve formatting, and skip all other refresh tasks. Do not combine
  this switch with another `Only` mode.
- Match `CMMR INV` column `A` Material to destination column `L` Product ID.
- Copy the corresponding numeric value from `CMMR INV` column `J` to
  unified destination column `AK`.

## Task 4 - Dynamic Weekly Actual SI

- For an explicitly requested weekly-actual-only update, use `-WeeklyOnly`
  with the authoritative CMMR script. Write and validate only unified
  destination `AL` from row 4 onward, preserving formatting and skipping
  all other refresh tasks. Do not combine it with another `Only` mode.
- Source: `DDR pivot!AI:CZ`.
- Match Material to destination column `L` Product ID.
- Sum Delivery Qty for Sold-to Party `5395800`, `5395801`, and `5395799`.
- Write the result to unified destination column `AL`.
- Calendar weeks run Monday through Sunday.
- On Monday through Thursday, use the previous complete calendar week.
- On Friday, Saturday, or Sunday, use Monday through Thursday of the current
  calendar week.

## Independent IB PO DS refresh - confirmed AC:AH rules

This is separate from the standard CMMR and combined report refreshes. Use
`scripts\Refresh-HkIbPo.ps1 -WorkbookPath "<explicit-path>" -DsOnly`.
Do not omit `-DsOnly`: the default branch contains unfinished legacy logic
and does not implement these confirmed rules. Do not add this command to
`refresh HK all surface reports` without an explicit request.

- Match `IB PO pvt!CA:DZ` Material in `CA` to destination Product ID in `L`.
  Source plant headers are in row 4, delivery dates in row 5, and product
  data starts at row 6. Destination product data starts at row 4.
- Include only Plant `5861` and `5864`. Grand Total means the per-SKU sum
  of these two plants across all delivery dates, including dates outside
  the six output weeks. Do not double count pivot subtotal or total columns.
- Write weekly source quantities only when destination `T` is nonzero and
  the per-SKU Grand Total is **greater than or equal to T**. Equality
  qualifies. Otherwise, including T=0 or a missing SKU, write numeric zero
  displaying blank.
- Write six fixed consecutive Friday-ending buckets to `AC:AH`. `AC`
  includes every delivery date through the current natural week's Friday,
  including all overdue dates. `AD:AH` are the following five Friday-ending
  weeks; do not skip or compact empty weeks. Do not shift dates by seven
  days or compare quantities with `CMMR pvt` or inventory.
- Derive `AC3:AH3` from the dates in `CA5:DZ5`, grouped into those buckets.
  If a bucket has no source date, write numeric zero displaying blank.
  Missing weekly quantities also become numeric zero displaying blank.
- Write only `AC3:AH3` and `AC:AH` product data. Preserve `W:AB`, all other
  sheets and cells, and all row 1 formulas. Preserve existing formatting;
  only missing-date header cells may receive the number-format adjustment
  needed to hide numeric zero, retaining their positive-date display.
- Use Excel COM. Disable OneDrive AutoSave during changes, check protected
  content before saving, restore Automatic calculation before saving, and
  reopen read-only to validate persisted values and zero display. Restore
  the original enabled AutoSave state after the explicit save.

The user confirmed these results in `test CLI.xlsx` on 2026-11-30 and then
authorized the formal workbook through the separate `refresh surface inbound PO`
shortcut documented in `.github\copilot-instructions.md`. Do not use the
unfinished legacy branch without an explicit mode.

## Independent IB PO W:AB refresh

Use `scripts\Refresh-HkIbPo.ps1 -WorkbookPath "<explicit-path>" -WeeklyOnly`
only when the user requests this update. Do not combine `-WeeklyOnly` with
`-DsOnly` or add either mode to the standard combined refresh.

- A destination SKU qualifies when `T = 0` **or** `V > T`.
- Read only `CMMR pvt!A:BZ`. Match SKU to destination Product ID in `L`,
  include only `HK`, and aggregate confirmed quantities by `Date to release`.
- Starting with the current week, select the earliest six weeks with
  nonzero HK quantities in ascending date order. Use one shared set of
  weeks for `W:AB`; gaps without data are skipped, unlike the fixed
  consecutive `AC:AH` buckets.
- Write the corresponding SKU quantities to `W:AB` and the release-date
  headers to `W3:AB3`. When fewer than six weeks exist, clear old headers
  and data in the unused columns for every SKU, leaving them blank.
- For SKUs not satisfying `T = 0 or V > T`, write numeric zero displaying
  blank in the selected-week columns. A qualifying SKU absent from the
  source also contributes numeric zero.
- Do not use legacy inventory comparisons, IB PO supply gates, or seven-day
  date shifts. Preserve the confirmed `AC:AH` results and all cells outside
  the W:AB header/data ranges, including row 1 and every other worksheet.
- Preserve formatting, including fonts. Only selected-week data cells
  whose numeric zeros are visible may receive the number-format adjustment
  needed to display zero as blank; preserve their other format sections.
  Unused headers are cleared, not filled with zero.
- Use the same Excel COM, AutoSave, Automatic calculation, protected-content
  checks, and read-only persisted validation safeguards as the DS mode.

The user confirmed the W:AB test results on 2026-11-30 and authorized both
independent modes on the formal workbook under `refresh surface inbound PO`.
Run W:AB first, then AC:AH, stopping on any failure. This does not authorize
adding either mode to `refresh HK all surface reports`.

## Standard refresh protection requirements

- Do not change row 1.
- Only update unified destination cells in columns `N:P`, `R:U`,
  and `AK:AL`, beginning on row 4.
- Do not modify `X:AA`, including headers `X3:AA3`.
- Preserve `V` and `AM` and all columns to its right; do not clear their
  existing contents or delete columns.
- Do not modify destination columns `AB:AG`.
- Write values only and preserve existing formatting.
- The only formatting exception is the unified destination `N:P` number
  format required to display underlying numeric zero values as blank.
- Do not change any other formulas, values, cell formatting, number formats,
  conditional formatting, column widths, row heights, hidden/grouped state,
  filters, sorting, outlines, freeze panes, PivotTables, charts, shapes,
  links, names, or workbook structure.
- Open a separate source workbook read-only; open the unified source and
  destination workbook once read/write.
- Save the destination workbook once.
- Validate all written values after saving.
- Restore Automatic calculation before each workbook save and validate that
  it remains Automatic afterward.
- Retry graceful Excel Quit twice; report any remaining script-owned Excel
  PID after COM release without force-terminating it.
- Retry rejected Excel COM calls for at most 10 seconds per call.
