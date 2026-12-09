# Monthly Report & All Trades Automation — README

**Workbook:** `Report and trade workbook vba(1).xlsm` (working automation workbook; keep as `.xlsm`)  
**Version:** 9 December 2026 — monthly report clone V3, TradeTape V3, All Trades V11  
**Platform:** Windows desktop Excel / Microsoft 365, company source folders available locally.

## 1. Quick monthly SOP

Use a completed calendar month only. For November 2026, enter `30/11/2026` in `Setting!A2` and check that A3 shows the same date.

1. Save a backup of the automation workbook. Confirm the source files are synced and accessible; check the Windows username (B5) and paths (A5:A7, A13).
2. Check that the A13 folder contains the previous monthly report and the existing `All trades Workbook.xlsx`, ending at the previous month. Close both target workbooks. Ensure nobody else is editing them.
3. Log in to [EEX Touchpoint TradeTape](https://www.eexgrouptouchpoint.com/tradingtools/tradetape) in the Windows default browser. Allow downloads to the Windows Downloads folder.
4. Click **Generate Monthly Report**. Confirm the month, complete all prompts and check the success message. This runs Refresh All Queries, Update Month-End Curves and Import EEX TradeTape, then clones the previous report.
5. Click **Update All Trades Workbook**. Confirm that the imported Convert data covers the entire reporting month. Wait for the success message, including the number of appended trades, MWh total, summary row and backup path.
6. Open the generated report and updated All Trades workbook to review results. Verify all automated figures and charts, and manually update the remaining market/TOCOM sections before distribution. Save the automation `.xlsm` as well.

**Normal monthly use: two buttons only — Generate Monthly Report, then Update All Trades Workbook.** Do not run the first three buttons again if the master generation has already succeeded for the selected month.

### Alternative: run each stage separately

If troubleshooting, or if the target report already exists, use this order:

1. Refresh All Queries.
2. Update Month-End Curves.
3. Import EEX TradeTape (or run `ImportEEXTradeTapeManual` with the full-month CSV).
4. Alt + F8 → `CloneMonthlyReportOnly` (only if steps 1–3 succeeded for the same month and the new report file does not exist).
5. Update All Trades Workbook.

Do not change the selected month during the process. Do not publish a report after a failed or cancelled stage.

## 2. First-time setup / reinstall missing buttons

The current saved workbook already contains all five buttons. Reinstall only when needed, not every month.

1. Open the trusted `.xlsm` in desktop Excel; enable macros according to company security policy.
2. Press **Alt + F11** → **Debug → Compile VBAProject**. Correct any compile errors before continuing.
3. Return to Excel and press **Alt + F8**. Set **Macros in** to **This Workbook**.
4. Run the following installation macros individually, in order:

| Order | Installation macro | Button created | Approximate anchor |
|---|---|---|---|
| 1 | `InstallJEPXRefreshButton` | Refresh All Queries | D2 |
| 2 | `InstallMonthEndCurveButton` | Update Month-End Curves | D5 |
| 3 | `InstallEEXTradeTapeButton` | Download & Import EEX | D10 |
| 4 | `InstallGenerateMonthlyReportButton` | Generate Monthly Report | D15 |
| 5 | `InstallAllTradesButton` | Update All Trades Workbook | D19 |

The saved third button currently reads **Import EEX TradeTape**; reinstalling it may show **Download & Import EEX**. Both call the same automatic import macro. The first installer also repairs JEPX formulas and installs the holiday calendar if absent. Save the workbook as `.xlsm`.

## 3. Settings reference

| Cell | Purpose | What to change |
|---|---|---|
| A2 | User override / reporting month-end | Enter the last day of the completed month |
| B2 | Default date (`TODAY()`) | Automatic; do not edit |
| A3 | Effective report date | Formula driven by A2/B2; do not overwrite |
| B5 | Windows username | Change on another user's PC |
| A5 | Japan Spot Market Trading Results v8 file | Update if source filename or location changes |
| A6 | Annual FIZZ Curve Master file | Update when a new annual master is used |
| A7 | MarketShare_Calc_Master V7.xlsm | Verify live source file |
| A13 | Monthly report and All Trades folder | Change to the correct shared folder or isolated test folder |
| A15 | Saved local test folder | Currently not read by either report-generation or All Trades VBA |
| H column | EEX peak holidays | Maintain calendar; see rollover notes |

Default A13 formula:

```excel
="C:\Users\"&$B$5&"\Vanir Global Markets Pte Ltd\Vanir Team - Energy\Data and Models\Report Models_Current\Reports\JW Morning Commentaries"
```

Both Module4 and Module5 read **A13**, not A15. For local testing, change A13 to the test folder and restore the production path afterwards. Do not change B5 unless the Windows username actually differs. The filenames below must match exactly (English three-letter month abbreviations):

```text
Report workbook Oct 2026.xlsx   <- template for November
Report workbook Nov 2026.xlsx   <- new output (must not already exist)
All trades Workbook.xlsx        <- updated in place, not cloned
_AllTrades_Backups\             <- automatically created backup folder
```

## 4. What each button does

| Button / action | Macro | Output |
|---|---|---|
| Refresh All Queries | `RefreshReportQueries` | Refreshes Power Queries, fixes JEPX daily/monthly prices, calls market share update for D/E |
| Update Month-End Curves | `UpdateMonthEndCurves` | Updates Tokyo, Kansai and Chubu curves, contract names, comparison dates and charts |
| Import EEX TradeTape | `ImportEEXTradeTape` | Downloads and converts completed Japan Power trades; updates EEX column C and category totals |
| Generate Monthly Report | `GenerateMonthlyReport` | Runs the preceding three macros, validates results, clones the previous month's report |
| Update All Trades Workbook | `UpdateAllTradesWorkbook` | Appends converted trade history, refreshes both pivots, extends summary and live charts, saves existing All Trades file |

### Refresh All Queries / JEPX

- Queries use A5:A7 and A3. Check Data → Queries & Connections if a source fails.
- JEPX daily averages and the monthly Base/Peak/Off-Peak summary are calculated for all nine regions. Peakload uses the configured EEX peak-day holiday exclusions; missing data must not be interpreted as zero.
- `Mkt Share` query retrieves the selected month's V7 totals: Vanir = I + AL; Bilateral = J + AM from `DATA (FUTS & OPTS)`. The values are written to columns D and E of `EEX Trading Volumes`; F/G are calculated. C is not changed by this refresh.

### Month-end curves

Source root (derived from B5):

```text
C:\Users\<username>\Vanir Global Markets Pte Ltd\Vanir Team - Energy\Data and Models\Report Models_Current\Vanir EEX JPN Curves
```

The macro searches `Vanir JPN Curve Archive YYYY`, including `MMYYYY` subfolders and daily files in the yearly folder. It picks the latest available date from the filename for each of the previous and current months, ignores `NEW FORMAT` files, and matches prices by contract. It uses the `CURVE` worksheet: B contract, C Tokyo, Y Kansai, N Chubu. The report keeps 36 monthly, 17 quarterly, 8 seasonal and 4 fiscal-year contracts (65 in total). Missing previous marks are not actual zero prices; review related price-change formulas before distribution.

### EEX TradeTape

- Opens the verified GET export URL in the default browser using the selected month's first and last calendar days, Owner = Exchange, AssetClasses = Japan Power. No stored passwords, Python or Playwright are needed.
- Detects a newly named `tradetape.csv` (including numbered browser copies) in Windows Downloads for up to 60 seconds. If detection fails, manually select the correct full-month CSV. Old filenames are deliberately ignored.
- Retains only `Complete` and `Japan Power` records, validates dates and trade IDs, and reuses `Convert` formulas instead of rewriting the multiplier logic.
- Input: `Convert!A:N`; converted output: P:AC; contract category: V; MWh: AB; multiplier lookup: AG:AJ.
- `Convert!AL2` records the imported month, AM2:AS2 the seven categories, AT2 the total. Column C of the selected monthly row in `EEX Trading Volumes` is updated. Other months are preserved.
- Reimporting the same month replaces the working Convert data and selected total; it does not append to the separate All Trades workbook.

## 5. Monthly report clone (Module4, V3)

For November, the macro opens `Report workbook Oct 2026.xlsx` read-only and saves a new `Report workbook Nov 2026.xlsx`. It refuses to overwrite an existing output. The previous report remains unchanged.

| Destination sheet | Refreshed content |
|---|---|
| TBL_KBL Curves | Contract labels, prices, dates and charts; curve changes in D:F, L:N and T:V use Accounting, 2 decimals, no currency symbol |
| JEPX | Tokyo, Kansai and Chubu half-hourly prices, date headers and relevant charts |
| JEPX D avg | Daily regional averages, monthly Base/Peak/Off-Peak summary and relevant charts |
| EEX Trading Volumes | Current month C:E; preserves or restores missing F/G formulas; related charts |

Existing formulas are preserved and checked against refreshed data. Incompatible JEPX date headers may be repaired after confirmation. Formula conflicts stop the build. Formatting is inherited from the template except the targeted corrections. Historical volume rows remain unchanged.

**Still manual:** Brent, TTF, storage, coal, freight, USDJPY, TOCOM and older summary formulas outside the automated ranges must be reviewed/updated. These are copied from the previous report, not automatically refreshed. Review missing previous curve marks that may be displayed as zero-price comparisons by preserved formulas.

If the refresh succeeded but cloning failed, fix the indicated issue and run `CloneMonthlyReportOnly`. This macro skips all downloads/queries and cannot by itself guarantee that every source was refreshed; use it only after checking the selected month's data. Back up or rename an existing output before rebuilding it.

## 6. All Trades workbook update (Module5, V11)

Reads the existing converted trades; no extra EEX download is required. Target: `Setting!A13\All trades Workbook.xlsx`. The target must be closed and writable. A timestamped backup is created under `_AllTrades_Backups` before the macro modifies trade/pivot data.

### Sheet1 — append history

- Validates `Convert!AL2`, the status, asset class, dates, MWh and category totals against the selected reporting month.
- Appends `Convert!S:AC` to Sheet1 D:N from the next available row. Generates Month, Year and Year_Month in A:C, even if the previous row contains values rather than formulas.
- If the selected month already exists and its trade count and category totals match, no duplicate rows are appended. If they differ, the macro stops for reconciliation. This comparison is not a full trade-by-trade identity check.
- Only consecutive months at the end of the history are supported; historical corrections and skipped months require separate reconciliation.

### Sheet2 — pivot table

- Refreshes `PivotTable1` using the existing local Sheet1 source (does not create/reassign the cache).
- Automatically ticks the selected Year_Month in Row Labels and enables Include New Items in Filter. This replaces the old manual step of ticking the new month.
- Checks the selected month's Grand Total and all seven contract categories against Convert.

### Sheet3 — pivot, summary and live charts

- Refreshes `PivotTable2`, includes the selected year/month and checks the visible monthly totals.
- Sets the helper month/year (normally R71/T71), with output R73:X73. Uses GETPIVOTDATA with a numeric Month/Year SUMIFS fallback over local Sheet1.
- Automatically appends the summary row: A/K dates, B:H Day/Week/Weekend/Month/Quarter/Season/Fiscal Year, I = SUM(B:H). Does not replace TOCOM values in J.
- Updates the two live charts (`Chart 1`: seven category series; `Chart 3`: EEX and TOCOM totals). Existing start rows are discovered from chart references; ending rows follow the summary. All nine series are verified. Historical snapshot charts are untouched.
- Keeps helper block Q71:X73 until growth requires relocation (including January rollover); moves it to AD71:AK73 if empty. After relocation, use AE71/AG71 for month/year and AE73:AK73 for the output. Keep both possible helper areas free of unrelated entries.

V11 checks the source covers the new history rows before appending, checks monthly totals, and saves only after validation. It does not require the cache record count to equal actual trade count because the cache may contain blank records. Do not bypass these checks to force a save.

## 7. Recovery macros and actual module names

Press Alt + F8 and run the relevant macro individually. The latest workbook contains the following six standard modules (actual Project Explorer names):

| Module | Responsibility | Key macros |
|---|---|---|
| `Module1` | JEPX and Power Query | `InstallJEPXRefreshButton`, `FixJEPXDailyAverage`, `RefreshReportQueries` |
| `Module2` | Curves V2 | `InstallMonthEndCurveButton`, `UpdateMonthEndCurves` |
| `Module3` | Market share V7 volumes | `UpdateEEXTradingVolumes`, `UpdateEEXTradingVolumesAfterRefresh` |
| `modEEXTradeTape` | EEX TradeTape V3 | `InstallEEXTradeTapeButton`, `ImportEEXTradeTape`, `ImportEEXTradeTapeManual` |
| `Module4` | Report clone V3 | `InstallGenerateMonthlyReportButton`, `GenerateMonthlyReport`, `CloneMonthlyReportOnly` |
| `Module5` | All Trades V11 | `InstallAllTradesButton`, `UpdateAllTradesWorkbook` |

Earlier guides may call Module4 `modMonthlyReport` and Module5 `modAllTrades`; the current saved workbook uses Module4 and Module5. Replace code only in the corresponding existing standard module; do not add duplicate public procedures.

**Important for future code replacements:** Module4 declares `Public ReportBuildStageOK As Boolean`. Module1 sets it True after successful refresh, Module2 after successful curve update, and modEEXTradeTape after successful import. All three hooks are present in the saved workbook. Preserve them when replacing modules, or Generate Monthly Report will stop. Module3's AfterRefresh macro is normally called automatically by Module1; use `UpdateEEXTradingVolumes` for standalone recovery.

## 8. Troubleshooting

| Problem / error stage | What to do |
|---|---|
| Button missing or macro not found | Verify correct `.xlsm`, company macro permissions, standard module; compile VBA and run the relevant installer. |
| Query source not found | Check B5, A5:A7, file names and synced folders. Refresh again after fixing. |
| JEPX results incorrect | Run `FixJEPXDailyAverage`, then `RefreshReportQueries`. Check missing inputs and holiday calendar. |
| Curve archive file not found | Check both months' archive folders, including prior year in January. Use full-format files, not NEW FORMAT. |
| EEX download not detected | Log in using default browser/profile; check Downloads location and download prompts. Export the complete month manually and run `ImportEEXTradeTapeManual`. |
| Missing Convert or conversion error | Verify Convert exists and formulas P:AC / multipliers AG:AJ are intact; check new product codes. Never substitute zero just to pass. |
| Wrong Convert month | Import the full selected month's trades again; confirm AL2 and AT2 before All Trades update. |
| Report output already exists | Rename/back up the existing output or use a separate test folder, then `CloneMonthlyReportOnly` if sources are fresh. |
| Report template date mismatch / formula conflict | Check the previous report is the correct month. Follow the targeted repair prompt if appropriate; verify the affected formula. Do not overwrite unrelated formulas. |
| Report generation success hook missing | Verify all three `ReportBuildStageOK = True` hooks in Module1, Module2 and modEEXTradeTape. |
| All Trades wrong target / file not found | Check the target path shown in the prompt; both modules read A13 (not A15). Close any open copy of the target. |
| Pivot source error / source too short | In the All Trades target, select Sheet2/Sheet3 pivots → PivotTable Analyze → Change Data Source. Both should point to the opened workbook's local `Sheet1!$A$1:$N$1048576`, not another SharePoint copy. Save/close, then retry. V11 does not rewrite caches. |
| New month not visible in Sheet2 | V11 automatically ticks Year_Month. If still missing, check Row Labels filter and verify source range/selected month; do not bypass validation. |
| Sheet3 pivot/helper mismatch | Check year/month filters and helper location, compare to Sheet2 totals. Make sure AD71:AK73 is available if helper relocation is needed. |
| Monthly chart error | Verify live chart names and series reference local Sheet3 dates A and data B:H or I:J. Do not rename or replace live charts without updating Module5. |
| Excel calculations not updating | Check Formulas → Calculation Options → Automatic; Ctrl + Alt + F9; recheck results before saving/distribution. |

If All Trades fails, record the **version, stage, error message, target path and backup path**. The macro normally closes the target without saving on validation failure. Verify the original is unchanged, and restore the backup if necessary (especially after save errors or cloud sync conflicts). Keep the existing valid Convert import and retry only the failed stage; there is no need to redownload for a pivot, helper or chart-only failure.

## 9. November 2026 reference test

The figures below are saved in the current automation workbook and are suitable for checking a repair. Use a separate test folder with a copy of the October report and October-only All Trades workbook, not production files.

| EEX Trading Volumes | Expected |
|---|---:|
| C64 — Total EEX MWh | 24,513,000 |
| D64 — Vanir MWh | 7,118,628 |
| E64 — Bilateral MWh | 1,193,784 |
| F64 — EEX excluding bilateral | 23,319,216 |
| G64 — Vanir market share | 30.53% |

| Category | Convert cell | Sheet3 summary | MWh |
|---|---|---|---:|
| Day | AM2 | B80 | 102,480 |
| Week | AN2 | C80 | 450,228 |
| Weekend | AO2 | D80 | 33,120 |
| Month | AP2 | E80 | 4,630,068 |
| Quarter | AQ2 | F80 | 2,773,776 |
| Season | AR2 | G80 | 83,448 |
| Fiscal Year | AS2 | H80 | 16,439,880 |
| Total | AT2 | I80 | 24,513,000 |

October-only All Trades test: 53,575 existing trade records, append 2,275 November trades, final 55,850 records (Sheet1 last row 55,851 including header). Monthly summary extends from row 79 to 80, selector month = 11, year = 2026. Both live charts extend to row 80. A repeat run with matching November totals should append zero rows. The original All Trades file should be backed up before each update.

## 10. Future rollover / maintenance

**Important before January 2027:** the All Trades V11 summary and chart ranges are dynamic, but the main automation and monthly report template still have a monthly EEX trading-volume section ending at row 65 (December 2026). Module3, modEEXTradeTape and Module4 search B6:B65. Extend the monthly section in both the automation workbook and the report template, update all three lookup ranges (without including quarterly/annual summary rows), and check formulas/chart ranges before January's report. Do not assume the entire workflow is already future-proof.

- Change A6 when the 2027 FIZZ source becomes available; check A5/A7 and query definitions when source versions change.
- Module1 has a 2026–2027 date guard as well as the H-column holiday calendar. Before 2028, update both the year guard and holiday calendar/formulas using verified EEX delivery holidays.
- For All Trades, keep the full local pivot source and helper destination clear. V11 discovers chart start/end rows but still depends on existing sheet names, pivot names, chart names and helper locations; check these if the workbook layout is redesigned.
- Verify any new TradeTape product code/multiplier against the contract specification; review export headers if EEX changes the CSV layout.
- Keep the original working `.xlsm` and periodic backups of all source/output workbooks. Export all six VBA modules via Alt + F11 → right-click module → Export File before changing code. Do not save the automation workbook as `.xlsx`.

## 11. Scope and verification

This guide was prepared from the latest uploaded `Report and trade workbook vba(1).xlsm`. Its six embedded VBA modules, five button assignments, configuration cells and saved November results were inspected. The user reported V11 working; live Excel queries, browser downloads, pivots, actual local file access and future-year execution were not independently rerun here. No workbook or VBA code was modified while preparing this README.
