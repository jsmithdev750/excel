# Monthly Report Workbook — User Guide

**Workbook:** `Report and trade workbook vba.xlsm`  
**Platform:** Windows desktop Excel (macro-enabled workbook)

## 1. First-time setup / regenerate buttons

Only required when setting up the workbook or when buttons are missing or broken.

1. Open the `.xlsm` workbook and allow macros in accordance with company security policy.
2. Press **Alt + F8**. Set **Macros in** to **This Workbook**.
3. Run the following macros individually, in order:

| Order | Macro | Purpose |
|---|---|---|
| 1 | `InstallJEPXRefreshButton` | Install Refresh All Queries button and fix JEPX formulas |
| 2 | `InstallMonthEndCurveButton` | Install Update Month-End Curves button |
| 3 | `InstallEEXTradeTapeButton` | Install Download & Import EEX button |

4. Return to the `Setting` worksheet and confirm all three buttons appear.
5. Save the workbook as `.xlsm`.

Do not run the installation macros every month unless a button needs repairing.

## 2. Monthly operating procedure

1. Make a backup of the report workbook.
2. In `Setting!A2`, enter the last calendar day of the completed reporting month (e.g. `30/11/2026`). Confirm `A3` shows the same date.
3. Check the Windows username in `B5` and confirm the source files in `A5:A7` are accessible and synced locally.
4. Log in to [EEX Touchpoint TradeTape](https://www.eexgrouptouchpoint.com/tradingtools/tradetape) using the Windows default browser and the browser profile used for downloads.
5. Click **Refresh All Queries**. Wait for completion and check for query errors.
6. Click **Update Month-End Curves**. Check the previous/current month labels and prices.
7. Click **Download & Import EEX**. Allow the CSV to download, then confirm the import of the full month's trades.
8. Verify the JEPX results, curves, EEX trading volumes and charts. Save the workbook before distributing the report.

Run each button separately and allow it to finish before starting the next. If a step fails, resolve it before publishing the report.

## 3. Settings reference

| Cell | Purpose | Maintenance |
|---|---|---|
| A2 | Report date override | Enter the completed month's last day |
| B2 | Today's date | Automatic |
| A3 | Effective report date | Formula; do not overwrite |
| B5 | Windows username | Update when moving to another user's PC |
| A5 | Japan Spot Market Trading Results v8 workbook path | Check source file/version |
| A6 | FIZZ Curve Master workbook path | Update when rolling to a new annual file |
| A7 | MarketShare_Calc_Master V7 workbook path | Check source file/version |
| H column | EEX peak holiday calendar | Maintain when required |

## 4. What the buttons do

| Button | Macro | Output |
|---|---|---|
| Refresh All Queries | `RefreshReportQueries` | Refreshes Power Queries and JEPX daily/monthly calculations; updates Vanir and Bilateral volumes (columns D and E) |
| Update Month-End Curves | `UpdateMonthEndCurves` | Reads the latest available full-format EOD curve for the reporting month and previous month; updates Tokyo, Kansai and Chubu curves and charts |
| Download & Import EEX | `ImportEEXTradeTape` | Opens the filtered EEX export URL in the default browser; imports the CSV and converts lots to MWh; updates column C and the contract breakdown |

### Month-end curve source

Root folder:

```text
C:\Users\<username>\Vanir Global Markets Pte Ltd\Vanir Team - Energy\Data and Models\Report Models_Current\Vanir EEX JPN Curves
```

The macro searches `Vanir JPN Curve Archive YYYY`, including the `MMYYYY` monthly subfolder and daily Excel files directly in the archive. It uses the latest available date in the filename for each month, excluding `NEW FORMAT` files. The report keeps 36 monthly, 17 quarterly, 8 seasonal and 4 fiscal-year contracts. Contracts without a comparable previous-month price should not be interpreted as zero-price movements.

### EEX TradeTape download and conversion

- The selected month comes from `Setting!A3`.
- The export URL uses the first and last calendar days, Owner = Exchange and AssetClasses = Japan Power.
- The browser must already be authenticated; VBA does not store EEX credentials.
- The macro looks for a new `tradetape.csv` (including browser-numbered copies) in Windows Downloads, for up to 60 seconds. Manual import is available if detection fails.
- It validates dates, filters Complete and Japan Power, and reuses the embedded `Convert` worksheet's existing formulas and multipliers.
- Only the selected month's total in `EEX Trading Volumes` column C is replaced. The external All Trades Workbook and its pivot tables are not updated.

## 5. Recovery macros (Alt + F8)

| Issue | Macro to run |
|---|---|
| Refresh button missing | `InstallJEPXRefreshButton` |
| Curve button missing | `InstallMonthEndCurveButton` |
| EEX import button missing | `InstallEEXTradeTapeButton` |
| JEPX formulas incorrect | `FixJEPXDailyAverage` |
| Queries need refreshing | `RefreshReportQueries` |
| Curves need updating | `UpdateMonthEndCurves` |
| Vanir/Bilateral volumes missing | `UpdateEEXTradingVolumes` |
| EEX download fails | `ImportEEXTradeTapeManual` (download the full monthly CSV first) |
| Retry EEX automatic download | `ImportEEXTradeTape` |

`UpdateEEXTradingVolumesAfterRefresh` is a supporting macro normally called by the refresh process.

## 6. VBA modules and troubleshooting

| Module | Responsibility |
|---|---|
| `Module1` | JEPX and Power Query refresh |
| `Module2` | Month-end curves |
| `Module3` | Vanir and Bilateral trading volumes |
| `modEEXTradeTape` | EEX download, validation and conversion |

**Macro missing / cannot run:** Confirm the workbook is `.xlsm`, macros are permitted, and the code is in a standard module in the correct workbook. Press Alt + F11, then Debug > Compile VBAProject. Repair any compile error before reinstalling the relevant button. Do not import duplicate modules.

**Power Query file not found:** Check `Setting!B5` and the paths in `A5:A7`. Ensure the company folders and files are locally available. Check Data > Queries & Connections for errors.

**Curve file not found:** Check both months' archive folders, including the previous year for January. Ensure full-format files are present.

**EEX CSV not detected:** Check login in the default browser and the Downloads location. If needed, manually export the entire month (Japan Power, Exchange), then run `ImportEEXTradeTapeManual` and select that CSV. Do not select an old or partial export.

**Subscript out of range:** Check worksheet names, particularly `Setting`, `Convert`, `Mkt Share`, `EEX Trading Volumes`, `TBL_KBL Curves` and `JEPX D avg`.

**Conversion error / missing multiplier:** Inspect `Convert!P:AC` and lookup table `AG:AJ`. Do not enter zero to suppress a conversion error. Confirm any new multiplier against the correct contract specification before updating the lookup table.

**Formulas not recalculating:** Check Formulas > Calculation Options > Automatic and press Ctrl + Alt + F9. Recheck the report afterwards.

## 7. November 2026 reference test

Saved values in the current workbook, for checking after a repair:

| Cell in EEX Trading Volumes | Description | Expected |
|---|---|---:|
| C64 | Total EEX MWh | 24,513,000 |
| D64 | Vanir MWh | 7,118,628 |
| E64 | Bilateral MWh | 1,193,784 |
| F64 | EEX excluding Bilateral (C - E) | 23,319,216 |
| G64 | Vanir market share (D / F) | 30.53% |

## 8. Maintenance and backup

- **January 2027:** Extend the monthly trading volumes table and the relevant VBA month lookup ranges beyond `B6:B65`. Check formulas and chart ranges as well.
- Update the FIZZ master path and other source paths when their file versions change.
- Maintain the EEX peak holiday calendar for future years (extend for 2028 onward).
- Maintain the converter lookup table when new delivery contracts appear.
- Before modifying VBA, save a separate backup of the working `.xlsm` and optionally export each VBA module (Alt + F11 > right-click module > Export File).
- Do not save the workbook as `.xlsx`, which removes its VBA project.

**Scope:** This guide documents the current monthly workflow. The workbook's saved button assignments and November reference figures have been checked; live Excel queries and browser downloads have not been rerun as part of preparing this guide.
