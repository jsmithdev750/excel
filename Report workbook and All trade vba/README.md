# Generate Monthly Report — Setup and usage

**Host:** `Report and trade workbook vba.xlsm` (Windows desktop Excel 365)

## 1. Install the new module

Back up the working XLSM. Press Alt+F11, select the VBA project of the XLSM, and use File > Import File to import `Generate_Monthly_Report.bas`. Alternatively, create a new standard module and paste the entire `Generate_Monthly_Report.txt` file. Use one method only. The existing four modules must remain installed.

## 2. Add the three success hooks (required for the master button)

The existing procedures catch their own errors and return normally to their caller. The master button must know whether each stage really succeeded. Add only these lines in the existing modules. Do not replace the conversion logic or the existing refresh procedures.

### Module1 — RefreshReportQueries

Find the success branch at the bottom of `RefreshReportQueries` (not the installer). Add `ReportBuildStageOK = True` in its `Else` branch, immediately before the success message:

```vb
If failed Then
    MsgBox message, vbExclamation
Else
    ReportBuildStageOK = True
    MsgBox message, vbInformation
End If
```

Keep your existing call to `UpdateEEXTradingVolumesAfterRefresh` before recalculating report formulas. If it is absent, add it directly before `Application.StatusBar = "Recalculating report formulas..."`. Do not add a duplicate call.

### Module2 — UpdateMonthEndCurves

At the end of `UpdateMonthEndCurves`, find the line:

```vb
If failed Then MsgBox msg, vbExclamation Else MsgBox msg, vbInformation
```

Insert the following single line immediately above it:

```vb
If Not failed Then ReportBuildStageOK = True
```

### modEEXTradeTape — TTImportCore

In `TTImportCore`, find `complete = True` near the end of the successful import, immediately after `rpt.Calculate`. Insert one line after it:

```vb
rpt.Calculate
complete = True
ReportBuildStageOK = True
```

The public flag is declared in the new module; do not declare it again in the other modules. These additions let the master macro stop on failures or cancellation. They do not change standalone macro behaviour.

## 3. Generate the new button

1. In the VBA editor, Debug > Compile VBAProject. Fix any compile errors before proceeding.
2. Press Alt+F8 and run `InstallGenerateMonthlyReportButton`.
3. The new button appears near Setting!D15. The installer adds a label in A12 and a configurable folder path in A13, without replacing an existing nonblank A13.
4. Save the XLSM.

To regenerate just the new button, rerun `InstallGenerateMonthlyReportButton`. The other three installers remain unchanged.

## 4. Settings and filenames

- A2: last calendar day of the completed reporting month; A3 should resolve to the same date.
- B5: Windows username.
- A13: report folder. The default is `C:\Users\<username>\Vanir Global Markets Pte Ltd\Vanir Team - Energy\Data and Models\Report Models_Current\Reports\JW Morning Commentaries`. Replace the formula with a different folder path if required.
- Files must use the exact naming pattern `Report workbook MMM YYYY.xlsx` in A13, e.g. `Report workbook Oct 2026.xlsx` and `Report workbook Nov 2026.xlsx`. The module looks for the immediately previous calendar month, including December across a year boundary. It does not search arbitrary nested folders or choose among multiple variants.
- Close the previous report before running. The macro refuses to overwrite an existing output. For a test, use a separate folder containing a copy of the actual previous-month file, with no current-month file present. Do not simply rename the November sample to October: the previous report's A3 contract must be correct.

## 5. Monthly use

1. Set A2 and check A3, B5 and A13. Ensure query/curve sources are accessible and login to EEX in the default browser.
2. Click **Generate Monthly Report**. Confirm the selected month and source. Existing refresh/curve/import messages will still appear. Confirm that Power Queries completed without errors and confirm the full monthly TradeTape import.
3. The master calls `RefreshReportQueries`, `UpdateMonthEndCurves`, and `ImportEEXTradeTape` in order. It checks stage success and validates the source date headers, 48 half-hour prices for every day, nine daily-average series, monthly averages, and TradeTape/market-share totals.
4. The previous report opens read-only. The macro transfers only mapped values, recalculates, adjusts the relevant charts and saves a temporary copy which is moved to the new filename without overwrite. The original is closed without saving. The new report is saved in A13, not automatically opened or distributed.
5. Open the new workbook and review the results, including unchanged sheets, before distribution. Save your automation XLSM separately to retain the newly refreshed source data.

## 6. Exact transfer scope (based on the November sample)

| Target worksheet | Input ranges | Preserved |
|---|---|---|
| TBL_KBL Curves | B2:C2, J2:K2, R2:S2; A3:C69, I3:K69, Q3:S69 (skip rows 56 and 65) | Formula-based contract labels, price-change and +/- formulas, formatting and existing 24 curve charts |
| JEPX | B2:AF49, B54:AF101, B106:AF153 | Date-header formulas/spills, row labels and chart layout; unused days cleared from data blocks |
| JEPX D avg | B2:AF10, AG4, AH6:AJ14 | Date-header spill formula, area labels, formatting; unused days cleared |
| EEX Trading Volumes | C:E for the selected month matched by B6:B65 | Historical rows and formulas for excluding bilateral, share, Y/Y and other calculations |

Every mapped destination cell is checked for a formula, an array formula or a dynamic-array spill. Protected cells are skipped and checked against refreshed values after recalculation; a mismatch aborts the save. Source formulas are not copied into the final XLSX. No whole-sheet paste takes place. This is formula preservation, not correction of existing formulas.

Charts: the three regional JEPX trading-period charts are resized to the month length and retitled. The new code uses all 48 periods per day (the November sample's Tokyo chart omitted the third period). The nine-series JEPX daily-average chart uses the actual month length. The EEX monthly chart extends through the selected month's row. The curve charts use the existing linked inputs and retain their template ranges. Other charts and worksheet formulas are not rewritten.

## 7. Recovery

- Missing new button: run `InstallGenerateMonthlyReportButton`.
- If a stage fails: resolve the existing error, run its original button, then complete any remaining refresh stages. Run `CloneMonthlyReportOnly` after verifying all three steps completed successfully for the same month. This recovery macro validates current saved source values but cannot prove same-month data freshness; only use it after a successful refresh. It does not require the three hooks to be set to True.
- EEX auto-download fails: download the full monthly Japan Power export, run `ImportEEXTradeTapeManual`, verify the total, then use `CloneMonthlyReportOnly` after the other refresh steps succeed.
- Formula mismatch: inspect the named template cell. Correct the template deliberately if necessary; the VBA will not overwrite it.
- Existing output: move the previous generated file to a backup location if you intentionally want to generate it again; do not overwrite published reports.
- A report-generation failure can leave updated data in the automation workbook; the previous report file stays unchanged.

## 8. Validation and limits

November reference: EEX 24,513,000 MWh, Vanir 7,118,628 MWh, Bilateral 1,193,784 MWh. Tokyo Base/Peak/Off-Peak approximately 31.94 / 34.62 / 30.69.

The workbook has no automated sources for Brent, TTF, freight (`Sheet1`), Storage, Coal, USDJPY, or TOCOM in column J. These are carried forward, not refreshed. Existing external links are retained, not updated. Review all these sections manually. The older quarterly/annual formulas in the sample use fixed historical ranges; they are preserved and may need separate maintenance. Existing change formulas can treat missing prior prices as zero; they are preserved rather than silently changed. The current monthly volume ranges B6:B65 end in December 2026, so extend both existing automation and this module before generating January 2027.

Static cell/range and chart mapping checked against the supplied November XLSX and latest XLSM. Actual October template, company folder, live queries and Windows Excel VBA execution are not available here. Test on a copy before producing a live report. No changes were made to the original XLSM or XLSX files.
