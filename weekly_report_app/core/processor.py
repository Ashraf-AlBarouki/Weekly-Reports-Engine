from __future__ import annotations

from pathlib import Path
from typing import Callable, Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from .cache import cache_key, load_cached, save_cached
from .dates import iso_week_dates
from .io_utils import normalize_code
from .manifest import load_manifest, load_store_map, list_weeks
from .store_key import build_store_resolver
from .item_category import enrich_categories
from .mapping import MappingEngine
from .models import MASTER_RAW_COLUMNS, MAPPING_ISSUE_COLUMNS, ProcessResult
from .parsers import PARSER_REGISTRY, empty_frame
from .paths import ensure_base_dirs, source_files_dir, weekly_output_path, master_combined_dir, master_weekly_dir
from .warnings import warnings_for_week
from .validation import validate_week_manifest

ProgressFn = Callable[[str], None]


def _log(progress: ProgressFn | None, message: str) -> None:
    if progress:
        progress(message)


def _map_normalized(df: pd.DataFrame, mapper: MappingEngine) -> pd.DataFrame:
    if df.empty:
        return df
    out = df.copy()
    amt_codes: list[str] = []
    amt_descs: list[str] = []
    match_types: list[str] = []
    for row in out.to_dict("records"):
        code, desc, match = mapper.map_row(row)
        amt_codes.append(code)
        amt_descs.append(desc)
        match_types.append(match)
    out["AMT_Code"] = amt_codes
    out["AMT_Description"] = amt_descs
    out["Final_Match_Type"] = match_types
    return out


def _unique_join(values, max_items: int = 12) -> str:
    """Stable, compact string aggregation for traceability fields."""
    seen: list[str] = []
    for value in values:
        if value is None:
            continue
        text = str(value).strip()
        if not text or text.lower() in {"nan", "none", "null"}:
            continue
        if text not in seen:
            seen.append(text)
        if len(seen) >= max_items:
            break
    return " | ".join(seen)


def _aggregate_master_rows(master: pd.DataFrame) -> pd.DataFrame:
    """Aggregate to scalable weekly analytical grain.

    Grain:
        Year + Week + Retailer + Store + AMT_Code + Category

    This keeps branch/store visibility and past-history analysis while preventing
    the Master-Master from growing to transaction/store-column explosion size.
    Sales and stock for the same item/store/week land on the same row.
    """
    if master.empty:
        return pd.DataFrame(columns=MASTER_RAW_COLUMNS)

    df = master.copy()
    for col in MASTER_RAW_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df["Sales_Qty"] = pd.to_numeric(df["Sales_Qty"], errors="coerce").fillna(0)
    df["Stock_Qty"] = pd.to_numeric(df["Stock_Qty"], errors="coerce").fillna(0)

    group_cols = [
        "Year", "Week", "Week_Number", "Week_Start_Date", "Week_End_Date",
        "Retailer", "Store_Code", "Store_Name", "City",
        "AMT_Code", "AMT_Description", "Category", "Sub_Cat_1", "Sub_Cat_2", "Sub_Cat_3", "Sub_Cat_4",
    ]
    trace_cols = [
        "Report_Type", "Source_Code", "Source_AMT_Alias", "Source_PartNumber", "EAN",
        "Source_Model", "Source_File", "Source_Sheet", "Final_Match_Type",
    ]
    for col in group_cols + trace_cols:
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].fillna("").astype(str).str.strip()

    agg_spec = {"Sales_Qty": "sum", "Stock_Qty": "sum"}
    for col in trace_cols:
        agg_spec[col] = _unique_join
    # Source_Row_Number is no longer a true row id after aggregation, so store a count.
    df["Source_Row_Number"] = df.get("Source_Row_Number", "")
    agg_spec["Source_Row_Number"] = lambda s: int(len(s))

    out = df.groupby(group_cols, dropna=False, as_index=False).agg(agg_spec)
    out = out.rename(columns={"Source_Row_Number": "Source_Row_Count"})
    out["Source_Row_Number"] = out["Source_Row_Count"]
    out = out.drop(columns=["Source_Row_Count"], errors="ignore")
    out = out[(out["Sales_Qty"] != 0) | (out["Stock_Qty"] != 0)]
    return out[MASTER_RAW_COLUMNS].sort_values(
        ["Year", "Week_Number", "Retailer", "Store_Name", "AMT_Code"],
        kind="stable",
    )


def _prepare_output_frames(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    if df.empty:
        return pd.DataFrame(columns=MASTER_RAW_COLUMNS), pd.DataFrame(columns=MAPPING_ISSUE_COLUMNS)
    df = df.copy()
    for col in MASTER_RAW_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df["Sales_Qty"] = pd.to_numeric(df["Sales_Qty"], errors="coerce").fillna(0)
    df["Stock_Qty"] = pd.to_numeric(df["Stock_Qty"], errors="coerce").fillna(0)

    mapped = df[(df["AMT_Code"].astype(str).str.strip() != "") & ((df["Sales_Qty"] != 0) | (df["Stock_Qty"] != 0))]
    master = _aggregate_master_rows(mapped)

    issues = df[(df["AMT_Code"].astype(str).str.strip() == "") & ((df["Sales_Qty"] != 0) | (df["Stock_Qty"] != 0))]
    # Only include DJI-candidate rows in issues.
    if "Is_DJI_Candidate" in issues.columns:
        issues = issues[issues["Is_DJI_Candidate"].fillna(False)]
    for col in MAPPING_ISSUE_COLUMNS:
        if col not in issues.columns:
            issues[col] = ""
    issues = issues[MAPPING_ISSUE_COLUMNS].copy()
    return master, issues


def _write_table(ws, table_name: str) -> None:
    """Apply lightweight Excel filtering/formatting without creating Table XML parts.

    Some Excel installations repair workbooks when openpyxl tables are created on
    sheets with empty/long/duplicate-looking headers. AutoFilter gives the user the
    same practical filter dropdowns without risking table repair dialogs.
    """
    if ws.max_row < 1 or ws.max_column < 1:
        return
    end_col = get_column_letter(ws.max_column)
    ref = f"A1:{end_col}{ws.max_row}"
    ws.auto_filter.ref = ref
    ws.freeze_panes = "A2"
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2F3")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=thin)
    for col_cells in ws.columns:
        max_len = 10
        letter = col_cells[0].column_letter
        for cell in col_cells[:250]:
            max_len = max(max_len, min(len(str(cell.value or "")), 60))
        ws.column_dimensions[letter].width = min(max_len + 2, 55)



def _safe_group(df: pd.DataFrame, by: list[str], value_cols: list[str]) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=by + value_cols)
    temp = df.copy()
    for c in by:
        if c not in temp.columns:
            temp[c] = ""
    for c in value_cols:
        if c not in temp.columns:
            temp[c] = 0
        temp[c] = pd.to_numeric(temp[c], errors="coerce").fillna(0)
    return temp.groupby(by, dropna=False, as_index=False)[value_cols].sum().sort_values(value_cols[0], ascending=False, kind="stable")


def _add_summary_sheets(writer: pd.ExcelWriter, master: pd.DataFrame) -> None:
    df = master.copy()
    for c in MASTER_RAW_COLUMNS:
        if c not in df.columns:
            df[c] = ""
    for c in ["Sales_Qty", "Stock_Qty"]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    # Make empty store/city labels readable for management.
    df["City"] = df["City"].replace("", pd.NA).fillna("Unassigned")
    df["Store_Code"] = df["Store_Code"].replace("", pd.NA).fillna("Unassigned")
    df["Store_Name"] = df["Store_Name"].replace("", pd.NA).fillna("Unassigned")
    df["Category"] = df.get("Category", "").replace("", pd.NA).fillna("Uncategorized")
    df["Sub_Cat_1"] = df.get("Sub_Cat_1", "").replace("", pd.NA).fillna("Uncategorized")

    retailer = _safe_group(df, ["Retailer"], ["Sales_Qty", "Stock_Qty"])
    week = _safe_group(df, ["Year", "Week_Number", "Week"], ["Sales_Qty", "Stock_Qty"]).sort_values(["Year", "Week_Number"], kind="stable")
    city = _safe_group(df, ["City"], ["Sales_Qty", "Stock_Qty"])
    store = _safe_group(df, ["Retailer", "City", "Store_Code", "Store_Name"], ["Sales_Qty", "Stock_Qty"])
    sku = _safe_group(df, ["AMT_Code", "AMT_Description", "Category", "Sub_Cat_1"], ["Sales_Qty", "Stock_Qty"])
    sku["Stock_to_Sales_Ratio"] = sku.apply(lambda r: round(float(r["Stock_Qty"]) / float(r["Sales_Qty"]), 2) if float(r["Sales_Qty"] or 0) else None, axis=1)
    cat = _safe_group(df, ["Category", "Sub_Cat_1"], ["Sales_Qty", "Stock_Qty"])
    stock_risk = sku.copy()
    stock_risk["Risk_Flag"] = stock_risk.apply(
        lambda r: "High stock / no sales" if float(r["Stock_Qty"] or 0) > 0 and float(r["Sales_Qty"] or 0) == 0
        else ("Stockout risk" if float(r["Stock_Qty"] or 0) <= 0 and float(r["Sales_Qty"] or 0) > 0 else ""),
        axis=1,
    )
    stock_risk = stock_risk[stock_risk["Risk_Flag"] != ""].sort_values(["Risk_Flag", "Stock_Qty"], ascending=[True, False], kind="stable")

    # Dashboard source sheets
    retailer.to_excel(writer, sheet_name="Retailer_Summary", index=False)
    week.to_excel(writer, sheet_name="Weekly_Trend", index=False)
    city.to_excel(writer, sheet_name="City_Summary", index=False)
    store.head(20000).to_excel(writer, sheet_name="Store_Summary", index=False)
    sku.head(20000).to_excel(writer, sheet_name="SKU_Summary", index=False)
    cat.to_excel(writer, sheet_name="Category_Summary", index=False)
    stock_risk.head(2000).to_excel(writer, sheet_name="Stock_Risk", index=False)

    kpis = pd.DataFrame([
        ["Total Sales Qty", int(df["Sales_Qty"].sum())],
        ["Total Stock Qty", int(df["Stock_Qty"].sum())],
        ["Weeks Covered", int(df[["Year", "Week_Number"]].drop_duplicates().shape[0])],
        ["Retailers", int(df["Retailer"].replace("", pd.NA).dropna().nunique())],
        ["Cities", int(df["City"].replace("Unassigned", pd.NA).dropna().nunique())],
        ["Stores", int(df[["Retailer", "Store_Code", "Store_Name"]].drop_duplicates().shape[0])],
        ["Unique AMT SKUs", int(df["AMT_Code"].replace("", pd.NA).dropna().nunique())],
    ], columns=["Metric", "Value"])

    # A deliberately structured dashboard sheet. Charts are added in _style_master_workbook.
    dash = pd.DataFrame()
    dash.to_excel(writer, sheet_name="Management_Dashboard", index=False)
    kpis.to_excel(writer, sheet_name="Management_Dashboard", index=False, startrow=3, startcol=1)
    retailer.head(12).to_excel(writer, sheet_name="Management_Dashboard", index=False, startrow=3, startcol=5)
    week.to_excel(writer, sheet_name="Management_Dashboard", index=False, startrow=3, startcol=10)
    city.head(12).to_excel(writer, sheet_name="Management_Dashboard", index=False, startrow=19, startcol=1)
    sku.head(15).to_excel(writer, sheet_name="Management_Dashboard", index=False, startrow=19, startcol=5)
    cat.head(15).to_excel(writer, sheet_name="Management_Dashboard", index=False, startrow=19, startcol=12)


def _style_master_workbook(path: Path) -> None:
    wb = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    section_fill = PatternFill("solid", fgColor="D9EAF7")
    card_fill = PatternFill("solid", fgColor="EAF3F8")
    thin = Side(style="thin", color="D9E2F3")

    for ws in wb.worksheets:
        if ws.max_row >= 1:
            # Apply filters without Excel table XML parts.
            ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = Border(bottom=thin)
            ws.freeze_panes = "A2"
            for col_cells in ws.columns:
                letter = col_cells[0].column_letter
                max_len = 10
                for cell in col_cells[:250]:
                    max_len = max(max_len, min(len(str(cell.value or "")), 60))
                ws.column_dimensions[letter].width = min(max_len + 2, 55)

    if "Management_Dashboard" in wb.sheetnames:
        ws = wb["Management_Dashboard"]
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A4"
        # Title and quick instructions
        ws["B1"] = "AMT DJI Retail Performance Dashboard"
        ws["B1"].font = Font(bold=True, size=18, color="1F4E79")
        ws["B2"] = "Use the summary tabs or Master_RAW filters to drill by year, week, retailer, city, store, category, and SKU."
        ws["B2"].font = Font(italic=True, color="666666")
        section_cells = {
            "B3": "Management KPIs",
            "F3": "Retailer Sales & Stock",
            "K3": "Weekly Trend",
            "B19": "City Sales & Stock",
            "F19": "Top SKUs by Sales",
            "M19": "Category Performance",
        }
        for cell, val in section_cells.items():
            ws[cell] = val
            ws[cell].font = Font(bold=True, color="1F4E79")
            ws[cell].fill = section_fill
        # KPI card styling
        for row in range(5, 12):
            for col in range(2, 4):
                ws.cell(row, col).fill = card_fill
                ws.cell(row, col).border = Border(bottom=thin)
                if col == 2:
                    ws.cell(row, col).font = Font(bold=True, color="1F4E79")
        # Add navigation hyperlinks as 'buttons'
        navs = [("B14", "Master_RAW", "Go to Master_RAW"), ("D14", "Retailer_Summary", "Retailers"), ("F14", "Store_Summary", "Stores"), ("H14", "SKU_Summary", "SKUs"), ("J14", "Category_Summary", "Categories")]
        for cell, target, label in navs:
            ws[cell] = label
            ws[cell].hyperlink = f"#'{target}'!A1"
            ws[cell].style = "Hyperlink"
            ws[cell].fill = PatternFill("solid", fgColor="DDEBF7")
            ws[cell].alignment = Alignment(horizontal="center")
        # Charts with corrected ranges.
        try:
            # Retailer table starts F4, headers row 4, data row 5.
            r_rows = 4 + min(12, max(0, wb["Retailer_Summary"].max_row - 1))
            if r_rows >= 5:
                chart = BarChart()
                chart.title = "Sales by Retailer"
                chart.y_axis.title = "Qty"
                chart.x_axis.title = "Retailer"
                data = Reference(ws, min_col=7, min_row=4, max_row=r_rows)  # Sales_Qty
                cats = Reference(ws, min_col=6, min_row=5, max_row=r_rows)
                chart.add_data(data, titles_from_data=True)
                chart.set_categories(cats)
                chart.height = 7
                chart.width = 13
                ws.add_chart(chart, "F7")
            # Weekly table starts K4.
            w_rows = 4 + min(20, max(0, wb["Weekly_Trend"].max_row - 1))
            if w_rows >= 5:
                lchart = LineChart()
                lchart.title = "Weekly Sales Trend"
                lchart.y_axis.title = "Sales Qty"
                data = Reference(ws, min_col=14, min_row=4, max_row=w_rows)  # Sales_Qty
                cats = Reference(ws, min_col=13, min_row=5, max_row=w_rows)  # Week
                lchart.add_data(data, titles_from_data=True)
                lchart.set_categories(cats)
                lchart.height = 7
                lchart.width = 13
                ws.add_chart(lchart, "K7")
            # City chart from B20 table.
            c_rows = 20 + min(12, max(0, wb["City_Summary"].max_row - 1))
            if c_rows >= 21:
                cchart = BarChart()
                cchart.title = "Sales by City"
                cchart.y_axis.title = "Sales Qty"
                data = Reference(ws, min_col=3, min_row=20, max_row=c_rows)
                cats = Reference(ws, min_col=2, min_row=21, max_row=c_rows)
                cchart.add_data(data, titles_from_data=True)
                cchart.set_categories(cats)
                cchart.height = 7
                cchart.width = 12
                ws.add_chart(cchart, "B25")
        except Exception:
            pass
        # Reasonable widths
        for col in range(1, 18):
            ws.column_dimensions[get_column_letter(col)].width = 16
        ws.column_dimensions["G"].width = 18
        ws.column_dimensions["F"].width = 22
        ws.column_dimensions["M"].width = 22
    wb.save(path)


def write_week_output(path: Path, master: pd.DataFrame, issues: pd.DataFrame) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            master.to_excel(writer, sheet_name="Master_RAW", index=False)
            issues.to_excel(writer, sheet_name="Mapping_Issues", index=False)
    except PermissionError as exc:
        raise PermissionError(f"Please close {path.name} and try again.") from exc
    wb = load_workbook(path)
    if "Master_RAW" in wb.sheetnames:
        _write_table(wb["Master_RAW"], "tblMasterRAW")
    if "Mapping_Issues" in wb.sheetnames:
        _write_table(wb["Mapping_Issues"], "tblMappingIssues")
    wb.save(path)


def process_week(master_folder: Path, week_id: str, progress: ProgressFn | None = None, use_cache: bool = True, validate: bool = True) -> ProcessResult:
    ensure_base_dirs(master_folder)
    if validate:
        validation = validate_week_manifest(master_folder, week_id)
        if validation.get("errors"):
            raise ValueError("Fix tagging errors before processing:\n- " + "\n- ".join(validation["errors"]))
    manifest = load_manifest(master_folder, week_id)
    mapper = MappingEngine(master_folder)
    store_map = build_store_resolver(master_folder, load_store_map(master_folder))
    frames: list[pd.DataFrame] = []
    parser_errors: list[str] = []
    for mf in manifest.files:
        if not mf.enabled:
            continue
        if not mf.retailer or not mf.report_type:
            parser_errors.append(f"{mf.file_name}: missing retailer/report type tag")
            continue
        source_path = source_files_dir(master_folder, week_id) / mf.file_name
        if not source_path.exists():
            parser_errors.append(f"{mf.file_name}: file missing from source_files")
            continue
        parser = PARSER_REGISTRY.get((mf.retailer, mf.report_type))
        if parser is None:
            parser_errors.append(f"{mf.file_name}: no parser for {mf.retailer} {mf.report_type}")
            continue
        try:
            key = cache_key(source_path, mf.retailer, mf.report_type)
            cached = load_cached(master_folder, key) if use_cache else None
            if cached is not None:
                _log(progress, f"Using cache: {mf.file_name}")
                df = cached
            else:
                _log(progress, f"Parsing: {mf.file_name} ({mf.retailer} {mf.report_type})")
                df = parser(source_path, manifest, mf, store_map)
                save_cached(master_folder, key, df)
            frames.append(df)
        except Exception as exc:
            parser_errors.append(f"{mf.file_name}: {exc}")
    normalized = pd.concat(frames, ignore_index=True) if frames else empty_frame()
    _log(progress, f"Mapping {len(normalized):,} normalized rows")
    mapped = _map_normalized(normalized, mapper)
    mapped = enrich_categories(mapped, master_folder)
    master, issues = _prepare_output_frames(mapped)
    output = weekly_output_path(master_folder, week_id)
    _log(progress, f"Writing {output}")
    write_week_output(output, master, issues)
    warns = warnings_for_week(master_folder, week_id, len(issues), parser_errors)
    return ProcessResult(week_id=week_id, output_path=output, master_rows=len(master), mapping_issue_rows=len(issues), parser_errors=parser_errors, warnings=warns)


def process_all_weeks(master_folder: Path, progress: ProgressFn | None = None) -> list[ProcessResult]:
    results: list[ProcessResult] = []
    for week_id in list_weeks(master_folder):
        _log(progress, f"Processing {week_id}")
        results.append(process_week(master_folder, week_id, progress=progress))
    return results


def _canonical_week_id(value: object) -> str:
    """Return a normalized YYYY-W## id from a week string or file name.

    Examples:
        2026-W18.xlsx -> 2026-W18
        2026-W18-Reports -> 2026-W18
        Week18 -> Week18
    """
    import re
    text = str(value or "").strip()
    m = re.search(r"(20\d{2})\s*[-_ ]?W(?:eek)?\s*0?(\d{1,2})", text, flags=re.IGNORECASE)
    if m:
        return f"{m.group(1)}-W{int(m.group(2)):02d}"
    m = re.search(r"W(?:eek)?\s*0?(\d{1,2})", text, flags=re.IGNORECASE)
    if m:
        return f"Week{int(m.group(1)):02d}"
    return text


def _discover_weekly_master_files(src_dir: Path, progress: ProgressFn | None = None) -> list[Path]:
    """Find weekly output workbooks and keep only one file per week.

    This prevents accidental double-counting when users keep copies like
    2026-W18.xlsx, 2026-W18 (1).xlsx, or 2026-W18-backup.xlsx in the
    02_Master_Weekly_Reports folder. The newest file is used and older
    duplicates are ignored with a progress warning.
    """
    from collections import defaultdict
    grouped: dict[str, list[Path]] = defaultdict(list)
    for p in sorted(src_dir.glob("*.xlsx")):
        if p.name.startswith("~$") or p.name.lower().startswith("master_master"):
            continue
        week_id = _canonical_week_id(p.stem)
        grouped[week_id].append(p)
    selected: list[Path] = []
    for week_id, files in grouped.items():
        files_sorted = sorted(files, key=lambda x: x.stat().st_mtime, reverse=True)
        selected.append(files_sorted[0])
        if len(files_sorted) > 1:
            ignored = ", ".join(x.name for x in files_sorted[1:])
            _log(progress, f"Duplicate weekly masters for {week_id}: using {files_sorted[0].name}; ignored {ignored}")
    return sorted(selected, key=lambda p: (_canonical_week_id(p.stem), p.name))


def build_master_all_weeks(master_folder: Path, progress: ProgressFn | None = None) -> Path:
    """Append all generated weekly master workbooks into one clean backend master.

    Reads from 02_Master_Weekly_Reports/*.xlsx only. It does not touch raw team
    upload folders. It also protects against duplicate weekly output files, then
    re-aggregates all weeks to the weekly retailer/store/item grain.
    """
    rows: list[pd.DataFrame] = []
    src_dir = master_weekly_dir(master_folder)
    src_dir.mkdir(parents=True, exist_ok=True)
    for p in _discover_weekly_master_files(src_dir, progress):
        try:
            _log(progress, f"Reading weekly master: {p.name}")
            frame = pd.read_excel(p, sheet_name="Master_RAW", dtype=object)
            frame["_Source_Weekly_File"] = p.name
            rows.append(frame)
        except Exception as exc:
            _log(progress, f"Skipped {p.name}: {exc}")
    master = pd.concat(rows, ignore_index=True) if rows else pd.DataFrame(columns=MASTER_RAW_COLUMNS)
    # Backward compatibility: older weekly workbooks may not yet contain City/category columns.
    for col in MASTER_RAW_COLUMNS:
        if col not in master.columns:
            master[col] = "" if col not in {"Sales_Qty", "Stock_Qty", "Year", "Week_Number"} else 0
    for col in ["Sales_Qty", "Stock_Qty"]:
        master[col] = pd.to_numeric(master[col], errors="coerce").fillna(0)
    # Fill store names/cities using OutletKey and inference.
    try:
        # Online retailers should never show as unassigned.
        online_mask = master["Retailer"].astype(str).str.lower().isin(["amazon", "noon"]) & (master["Store_Code"].fillna("").astype(str).str.strip() == "")
        master.loc[online_mask, "Store_Code"] = "Online"
        master.loc[online_mask, "Store_Name"] = "Online"
        master.loc[online_mask, "City"] = "Online"
        resolver = build_store_resolver(master_folder)
        metas = [resolver.resolve(r.get("Retailer"), r.get("Store_Code"), r.get("Store_Name")) for r in master.to_dict("records")]
        master["Store_Name"] = [m.get("Store_Name", "") or sn for m, sn in zip(metas, master["Store_Name"].fillna(""))]
        master["City"] = [m.get("City", "") or ct for m, ct in zip(metas, master["City"].fillna(""))]
    except Exception as exc:
        _log(progress, f"Store/city enrichment skipped: {exc}")
    master = enrich_categories(master, master_folder)
    out_dir = master_combined_dir(master_folder)
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / "Master_Master_All_Weeks.xlsx"
    # Master-Master is intentionally a clean backend raw-data workbook.
    # Dashboards will be built later online/BI using this sheet as source data.
    master = _aggregate_master_rows(master)
    try:
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            master[MASTER_RAW_COLUMNS].to_excel(writer, sheet_name="Master_RAW", index=False)
    except PermissionError as exc:
        raise PermissionError("Please close Master_Master_All_Weeks.xlsx and try again.") from exc
    wb = load_workbook(out)
    if "Master_RAW" in wb.sheetnames:
        _write_table(wb["Master_RAW"], "tblMasterAllWeeks")
    wb.save(out)
    _log(progress, f"Master-Master built: {len(master):,} rows, total sales {int(master['Sales_Qty'].sum()):,}, total stock {int(master['Stock_Qty'].sum()):,}")
    return out
