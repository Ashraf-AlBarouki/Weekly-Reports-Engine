# AMT Weekly Retail Intelligence Processor v10

## What changed in v10

This version keeps the v9 scalable backend approach and adds stronger protection against inflated totals:

- Master-Master no longer creates dashboard/summary sheets.
- Master-Master reads only `Master_RAW` from files in `02_Master_Weekly_Reports`.
- If duplicate weekly master files exist for the same week, such as `2026-W18.xlsx` and `2026-W18 (1).xlsx`, the newest one is used and the older duplicate is ignored with a warning in the processing log.
- Master-Master is re-aggregated again after all weekly files are appended.
- The output grain stays: `Year + Week + Retailer + Store + City + AMT_Code + Category`.

This means if Ecity sold 3 units of Pocket 3 Creator Combo in a store and has 5 units in stock in that same store/week, the final output is one row with `Sales_Qty = 3` and `Stock_Qty = 5`.

## Scalable data grain

To prevent the workbook from growing to millions of rows, weekly and Master-Master outputs are aggregated to this analytical grain:

`Year + Week + Retailer + Store + City + AMT_Code + Category`

Sales and stock for the same item/store/week are combined into the same row.

The app still keeps traceability fields such as source code, alias, source file, source sheet, and match type by compactly joining unique values.

## Folder structure

```text
Weekly Reports/
├── 00_Master_Code_Map/
│   ├── Code_Map.xlsx
│   ├── OutletKey.xlsx
│   └── DJI_Item_Master_Category.xlsx
├── 01_Weekly_Report_Folders/
│   ├── 2026-W01-Reports/
│   └── ...
├── 02_Master_Weekly_Reports/
│   ├── 2026-W01.xlsx
│   └── ...
├── 03_Master_Master/
│   └── Master_Master_All_Weeks.xlsx
└── .amt_app/
```

`.amt_app` is hidden and stores manifests, cache, and duplicate tracking so the visible folders stay clean.

## Normal workflow

1. Create all week folders for the year.
2. Team uploads weekly reports into the relevant week folder.
3. Scan the week folder.
4. Review and fix tags.
5. Validate.
6. Process the selected week.
7. Build Master-Master RAW.
8. Use the History & Forecast Signals tab to search items, stockout streaks, and retailer performance.

## Output files

Weekly output contains only:

- `Master_RAW`
- `Mapping_Issues`

Master-Master output contains only:

- `Master_RAW`

Optional history analysis can be exported separately as:

- `03_Master_Master/History_Insights.xlsx`

## Total validation note

When checking totals manually:

- `Retailer_Summary` / retailer-filtered totals should match raw retailer files.
- A pivot over `Master_RAW` without a `Retailer` filter will show the total for all retailers, not Noon only.
- For Noon Week17 + Week18, the raw uploaded files total 4,096 sales units: 235 from Week17 and 3,861 from Week18.

## History & Forecast Signals

The app reads `Master_Master_All_Weeks.xlsx` and can show:

- item history search by AMT code or description,
- stockout streaks by retailer and item,
- sales during stockout periods,
- retailer performance,
- average weekly sales,
- stock-to-sales ratio.

This is the bridge toward the future cloud dashboard and forecasting layer.
