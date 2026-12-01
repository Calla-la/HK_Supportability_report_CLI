# Independent Surface inbound PO shortcut

When the user says `refresh surface inbound PO` (case-insensitive), run
the three confirmed commands below against the formal workbook, in order.
This shortcut is separate from `refresh HK all surface reports`; neither
shortcut invokes the other.

Requests only to document or rename this shortcut do not authorize a run.
The user explicitly authorized the CMMR formal workbook on 2026-11-30.
On 2026-12-01, after accepting the corrected Retail trial, the user added
the verified Retail command to this shortcut for future refresh requests.
That shortcut update is documentation-only; do not run it immediately.

1. Ensure Excel is closed using the same safe-close rules below. Preserve
   unsaved user work; never force-terminate Excel.
2. From this repository, run:

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Refresh-HkIbPo.ps1 `
     -WorkbookPath "C:\Users\v-capan\OneDrive - Microsoft\disk C\HK ACCN COM online\3_CLI\1_HK CMMR+RT Order and Supply data CLI.xlsx" `
     -WeeklyOnly
   ```

3. Only after that process exits successfully and its persisted validation
   succeeds, run:

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Refresh-HkIbPo.ps1 `
     -WorkbookPath "C:\Users\v-capan\OneDrive - Microsoft\disk C\HK ACCN COM online\3_CLI\1_HK CMMR+RT Order and Supply data CLI.xlsx" `
     -DsOnly
   ```

4. Only after the CMMR commands and their persisted validations succeed,
   and their Excel processes have exited gracefully, run the corrected Retail
   inbound command:

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Refresh-RetailIbPo.ps1 `
     -WorkbookPath "C:\Users\v-capan\OneDrive - Microsoft\disk C\HK ACCN COM online\3_CLI\1_HK CMMR+RT Order and Supply data CLI.xlsx"
   ```

Follow the confirmed CMMR W:AB and AC:AH rules in
`.github\instructions\cmmr-supportability.instructions.md` and Retail AM:AQ
and AR:AV rules in `.github\instructions\retail-supportability.instructions.md`.
Never omit or combine the CMMR mode switches; do not change the CMMR script.
The Retail command temporarily removes only the RT pvt manual SKU filter
in a read-only session, reads all SKUs, restores the original selection,
then closes without saving before reopening for the destination write.
Keep Plant, date and all other filters unchanged; reject unsupported SKU
label/value filters instead of producing partial-SKU results.
Update only each command's authorized header/data ranges. Preserve row 1,
Retail AC/AL, formatting except explicitly approved zero-blank formats, and
all other protected content. CMMR commands preserve Retail; the Retail
command preserves CMMR. Include hidden/filtered destination product rows.
Use the existing
COM, AutoSave, formatting, Automatic calculation, and graceful cleanup safeguards.
Do not refresh source pivots, inventory, open orders, or other reports.
Stop on failure and clearly report any already-saved partial result. Report
full success only after all three commands and their persisted validations
succeed. Never substitute a one-cell correction or a read of only the
currently filtered RT SKU for the complete Retail command.

# HK report refresh shortcut

When the user says `refresh HK all surface reports` (case-insensitive),
execute the complete workflow below. Do not ask the user to paste the
individual commands again.

Requests to document or rename this shortcut are documentation-only requests;
do not run the refresh unless the user requests execution.

## Execution order

1. Switch to the repository and inspect the Git working tree. Preserve all
   existing changes; do not automatically stash, reset, discard, commit, or
   overwrite them. If they prevent switching branches or pulling, stop and
   report the blocker.

   ```powershell
   cd "C:\Users\v-capan\HK_Supportability_report_CLI"
   git status --short
   git switch main
   git pull --ff-only origin main
   ```

   Check each command's result before continuing. If switching or pulling
   fails, stop; do not run the report scripts against an unsynchronized branch.
   Read the repository instructions again after pulling.

2. Ensure all Microsoft Excel windows are closed before automation starts.
   Close Excel gracefully when safe. If an open workbook has unsaved changes,
   stop and ask how to handle them; never discard them or force-terminate Excel.

3. Run the CMMR-RT inventory and system confirmation update first:

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\scripts\Update-CmmrRt.ps1 `
     -WorkbookPath "C:\Users\v-capan\OneDrive - Microsoft\disk C\HK ACCN COM online\3_CLI\1_HK CMMR+RT Order and Supply data CLI.xlsx"
   ```

4. Only after the preceding script and its final validation succeed, run
   the CMMR and Retail supportability refresh:

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\scripts\Update-SupportabilityReports.ps1 `
     -SourceWorkbookPath "C:\Users\v-capan\OneDrive - Microsoft\disk C\HK ACCN COM online\3_CLI\1_HK CMMR+RT Order and Supply data CLI.xlsx"
   ```

   This workbook is also the destination. Update `CMMR Supportability` and
   `Retail supportability` in place. The original separate report workbooks
   are retained as archives and must not be refreshed by this shortcut.
   `CMMR PL` is the copied `PL 0922` price-list dependency; CMMR report
   formulas use this local sheet. Do not refresh or recopy the price list as
   part of this shortcut.

## Workflow boundaries

- Use these existing scripts as the authoritative implementations. Do not
  introduce replacement logic, extra refresh scripts, or file-copy/overwrite
  workarounds without user approval.
- Follow the detailed rules in `.github\instructions\cmmr-rt.instructions.md`,
  `.github\instructions\cmmr-supportability.instructions.md`, and
  `.github\instructions\retail-supportability.instructions.md`.
- Retail uses the current compact layout: Product ID `N`, monthly actuals
  `P:R`, open orders `AC:AK`, future headers `AE3:AK3`, and weekly actual `BA`.
  The former inventory-copy logic is removed. Refresh BB product-row XLOOKUP
  formulas against `Retail INV!J:J`, using INDIRECT so the formulas survive
  inventory-sheet recreation; preserve BB formatting and row 1.
- Retail `AC` uses only `HK OOR pivot!N:T`: sum Open Order Qty for
  SoldTo Nbr `5395802` by SKU, matching destination Product ID in `N`
  from row 4. Locate SKU and SoldTo columns by their row 8 headers
  (currently `O` and `Q`), not fixed column positions.
  Do not include source columns `U:V`. If `5395802` is absent from `N8:T8`,
  warn and write numeric zero to Retail `AC`, displaying zero as blank.
  Preserve Retail `AL` values, formulas, and formatting.
- Standard CMMR `X:AA` refresh functionality has been removed. Preserve existing
  `CMMR Supportability!X:AA` data, headers, formulas, and formatting.
- The independent IB PO `-DsOnly` command has confirmed `AC:AH` rules in
  `.github\instructions\cmmr-supportability.instructions.md`: nonzero `T`
  and per-SKU Plant 5861+5864 total >= T, using six fixed Friday buckets.
  It is not part of this shortcut. Use only an explicitly authorized
  workbook; do not run the unfinished default IB PO branch or infer new
  `W:AB` rules from it.
- The independent IB PO `-WeeklyOnly` mode updates only `W:AB` using
  `CMMR pvt!A:BZ` HK quantities when `T=0 or V>T`, selecting the earliest
  six nonzero weeks from the current week onward. Follow the detailed
  instructions for empty columns and protected content. This mode is
  separate from `-DsOnly` and is not part of this shortcut.
- The user manually replaces `HK all OOR` and refreshes `HK OOR Pivot`
  before the combined supportability refresh. Do not automate those steps.
- Preserve existing report formatting and row 1 formulas, except for changes
  explicitly required by the detailed workflow instructions.
- Restore Automatic calculation before saving workbooks.
- Reuse the established Excel COM workflow. Open CMMR allregion OOR directly
  with Excel COM; do not try openpyxl first.
- Retry graceful Excel Quit as specified by the existing scripts. Report any
  remaining script-owned Excel PID without force-terminating it.
- The combined script may retry Retail once only for a null-method error
  during batch cell writes, before any save attempt, and after confirming
  the failed attempt's Excel process exited. Do not rerun inventory or CMMR.
  If Excel remains running, saving has started, or the retry fails, stop.
- Stop on other processing or validation failures and report the exact failed
  step, worksheet, range, and call stack when available.
  Report full success only after both scripts and their final
  validations succeed; clearly identify any already-saved partial results.
