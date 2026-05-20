from __future__ import annotations

import hashlib
import json
import os
import re
import sys
import time
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path
from typing import Any, Callable, Iterable

import pandas as pd

PARSER_VERSION = "2026-05-08.05"

STANDARD_COLUMNS = [
    "Year",
    "Week",
    "Week_Number",
    "Week_Start_Date",
    "Week_End_Date",
    "Retailer",
    "Source_Code",
    "Source_AMT_Alias",
    "Source_Model",
    "Sales_Qty",
    "Stock_Qty",
    "Source_File",
    "Source_PartNumber",
    "EAN",
]

OUTPUT_DETAIL_COLUMNS = [
    "Year",
    "Week",
    "Week_Number",
    "Week_Start_Date",
    "Week_End_Date",
    "Retailer",
    "AMT_Code",
    "AMT_Description",
    "Sales_Qty",
    "Stock_Qty",
    "Source_Code",
    "Source_AMT_Alias",
    "Source_PartNumber",
    "EAN",
    "Source_Model",
    "Source_File",
    "Final_Match_Type",
]

SUMMARY_COLUMNS = [
    "Year",
    "Week",
    "Week_Number",
    "Week_Start_Date",
    "Week_End_Date",
    "Retailer",
    "AMT_Code",
    "AMT_Description",
    "Sales_Qty",
    "Stock_Qty",
]


def load_settings(base_dir: Path) -> dict[str, Any]:
    settings_path = base_dir / "settings.json"
    default = {
        "reporting_year": 2026,
        "input_folder": "01_Weekly_RAW_Files",
        "master_folder": "00_Master_Code_Map",
        "output_folder": "02_Output",
        "cache_folder": ".processor_cache",
        "keep_zero_rows": False,
        "write_detail_file": False,
        "week_start_day": "monday",
        "default_week_number": None,
        "master_raw_mode": "detail",
    }
    if settings_path.exists():
        try:
            with settings_path.open("r", encoding="utf-8") as f:
                user_settings = json.load(f)
            default.update(user_settings)
        except Exception as exc:
            print(f"WARNING: Could not read settings.json. Using defaults. Error: {exc}")
    else:
        with settings_path.open("w", encoding="utf-8") as f:
            json.dump(default, f, indent=2)
    return default


def norm_text(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    if text.endswith(".0") and re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    return re.sub(r"\s+", " ", text)


def clean_code(value: Any) -> str:
    text = norm_text(value)
    if not text or text.lower() in {"nan", "none", "null"}:
        return ""
    return text.strip()


def norm_col_name(value: Any) -> str:
    text = str(value).lower().strip()
    text = text.replace("\n", " ").replace("\r", " ")
    text = re.sub(r"[^a-z0-9]+", "", text)
    return text


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    cols = []
    seen: dict[str, int] = {}
    for c in df.columns:
        name = norm_text(c)
        if not name:
            name = "Column"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 0
        cols.append(name)
    df.columns = cols
    return df


def find_col(df: pd.DataFrame, candidates: Iterable[str], required: bool = True) -> str | None:
    lookup = {norm_col_name(c): c for c in df.columns}
    for cand in candidates:
        key = norm_col_name(cand)
        if key in lookup:
            return lookup[key]
    # contains fallback for long headers
    for cand in candidates:
        key = norm_col_name(cand)
        for normed, raw in lookup.items():
            if key and key in normed:
                return raw
    if required:
        raise KeyError(f"Could not find column. Candidates={list(candidates)}. Existing={list(df.columns)}")
    return None


def to_number(series: pd.Series) -> pd.Series:
    if series is None:
        return pd.Series(dtype="float64")
    cleaned = (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.replace("\u00a0", "", regex=False)
        .str.strip()
    )
    cleaned = cleaned.replace({"": "0", "nan": "0", "None": "0", "null": "0"})
    return pd.to_numeric(cleaned, errors="coerce").fillna(0)


def file_hash(path: Path) -> str:
    h = hashlib.sha1()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def iso_week_bounds(year: int, week_number: int) -> tuple[date, date]:
    # ISO week starts Monday. Week 1 is the week containing Jan 4.
    start = date.fromisocalendar(year, week_number, 1)
    return start, start + timedelta(days=6)


def extract_week(name: str) -> int | None:
    match = re.search(r"week\s*([0-9]{1,2})", name, flags=re.I)
    if match:
        return int(match.group(1))
    return None


def detect_file(path: Path) -> tuple[str, str, int | None]:
    n = path.name.lower()
    retailer = "Unknown"
    if n.startswith("sdg"):
        retailer = "SDG"
    elif n.startswith("virgin"):
        retailer = "Virgin"
    elif n.startswith("amazon"):
        retailer = "Amazon"
    elif n.startswith("xcity"):
        retailer = "Xcity"
    elif n.startswith("gs") or n.startswith("grand"):
        retailer = "GS"
    elif n.startswith("emax"):
        retailer = "Emax"
    elif n.startswith("ecity") or n.startswith("e city"):
        retailer = "Ecity"
    elif n.startswith("eros"):
        retailer = "Eros"
    elif n.startswith("ns") or n.startswith("national"):
        retailer = "NS"
    elif n.startswith("noon"):
        retailer = "Noon"
    elif n.startswith("jumbo"):
        retailer = "Jumbo"
    elif n.startswith("nmc"):
        retailer = "NMC"
    elif n.startswith("aab"):
        retailer = "AAB"

    file_type = "Combined"
    if "sale" in n or "sales" in n:
        file_type = "Sale"
    elif "stock" in n or "stocks" in n or "soh" in n:
        file_type = "Stock"
    return retailer, file_type, extract_week(path.name)


def list_excel_files(folder: Path) -> list[Path]:
    if not folder.exists():
        return []
    files = []
    for p in folder.rglob("*.xls*"):
        if p.name.startswith("~$"):
            continue
        if p.suffix.lower() not in {".xlsx", ".xlsm", ".xls"}:
            continue
        files.append(p)
    return sorted(files)


def get_sheet_name(path: Path, candidates: Iterable[str] | None = None) -> str:
    xl = pd.ExcelFile(path)
    sheets = xl.sheet_names
    if candidates:
        cand_norms = [norm_col_name(x) for x in candidates]
        for s in sheets:
            if norm_col_name(s) in cand_norms:
                return s
        for s in sheets:
            sn = norm_col_name(s)
            for c in cand_norms:
                if c and c in sn:
                    return s
    return sheets[0]


def read_excel_auto_header(path: Path, sheet_candidates: Iterable[str] | None, required_terms: Iterable[str], max_scan_rows: int = 30) -> pd.DataFrame:
    sheet = get_sheet_name(path, sheet_candidates)
    # Try standard header first
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype=object, engine="openpyxl")
        df = normalize_columns(df)
        existing = {norm_col_name(c) for c in df.columns}
        if all(any(norm_col_name(term) in e for e in existing) for term in required_terms):
            return df
    except Exception:
        pass

    raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=object, engine="openpyxl", nrows=max_scan_rows)
    required_norms = [norm_col_name(x) for x in required_terms]
    header_row = 0
    best_score = -1
    for idx, row in raw.iterrows():
        cells = [norm_col_name(x) for x in row.tolist()]
        score = 0
        for req in required_norms:
            if any(req and req in c for c in cells):
                score += 1
        if score > best_score:
            best_score = score
            header_row = int(idx)
        if score >= len(required_norms):
            break
    df = pd.read_excel(path, sheet_name=sheet, header=header_row, dtype=object, engine="openpyxl")
    return normalize_columns(df)


def contains_any(series: pd.Series, terms: Iterable[str]) -> pd.Series:
    text = series.astype(str).str.lower()
    mask = pd.Series(False, index=series.index)
    for term in terms:
        mask = mask | text.str.contains(str(term).lower(), na=False, regex=False)
    return mask


def filter_brand_dji(df: pd.DataFrame, brand_cols: Iterable[str]) -> pd.DataFrame:
    for col_candidate in brand_cols:
        col = find_col(df, [col_candidate], required=False)
        if col:
            mask = contains_any(df[col], ["dji", "dji phantom"])
            if mask.any():
                return df[mask].copy()
    return df.copy()




def filter_dji_rows(df: pd.DataFrame, brand_cols: Iterable[str] = (), text_cols: Iterable[str] = ()) -> pd.DataFrame:
    """Keep DJI rows without accidentally importing Hollyland/Godox/Plaud/etc.

    Priority:
    1) If a usable brand column contains DJI rows, keep only those.
    2) Otherwise, keep rows whose item text contains DJI/Osmo/Mavic/Mini/Neo/RS/Avata/Flip
       but exclude obvious non-DJI brands.
    """
    for col_candidate in brand_cols:
        col = find_col(df, [col_candidate], required=False)
        if col:
            mask = contains_any(df[col], ["dji", "dji phantom"])
            if mask.any():
                return df[mask].copy()

    cols = []
    for c in text_cols:
        col = find_col(df, [c], required=False)
        if col and col not in cols:
            cols.append(col)
    if not cols:
        return df.copy()

    text = pd.Series("", index=df.index, dtype="object")
    for c in cols:
        text = text + " " + df[c].astype(str)
    lower = text.str.lower()
    include_terms = [
        "dji", "osmo", "mavic", "neo", "rs 4", "rs 5", "avata", "flip", "ronin",
        "action 6", "action 5", "osmo action", "osmo mobile", "osmo pocket", "osmo nano",
        "tello", "spark", "phantom", "mavic air", "air 2s", "mini 4k", "mini 5 pro", "mic 3", "mic mini",
    ]
    exclude_terms = [
        "hollyland", "lark", "godox", "plaud", "nanlite", "shotgun microphone", "ring light",
        "ad300pro", "mars m1", "mirascreen", "portable flash", "led light", "profile wireless",
    ]
    include = pd.Series(False, index=df.index)
    for t in include_terms:
        include = include | lower.str.contains(t, na=False, regex=False)
    exclude = pd.Series(False, index=df.index)
    for t in exclude_terms:
        exclude = exclude | lower.str.contains(t, na=False, regex=False)
    mask = include & ~exclude
    if mask.any():
        return df[mask].copy()
    return df.copy()


def extract_amt_code_from_text(value: Any) -> str:
    """Extract one AMT-like code from a product description without swallowing the whole title.

    Examples:
    - "DJI ZPK300-C1 OSMO POCKET 3" -> "DJI-ZPK300-C1"
    - "DJI DJI-ZA600-C1 Osmo Action 6" -> "DJI-ZA600-C1"
    - "DJI MIC300 MIC 3" -> "DJI-MIC300"
    - "DJI OSMO ACTION EXTREME BATTERY" -> ""  (no AMT code present)
    """
    text = norm_text(value).upper()
    if not text:
        return ""
    text = text.replace("_", " ")
    tokens = re.split(r"\s+", text)
    families = ("ZPK", "ZA", "ZM", "ZN", "ZX", "MIC", "MVM", "MV", "RS", "NEO", "FLIP", "FAV", "ROMO")

    candidates: list[str] = []
    for i, tok in enumerate(tokens):
        t = tok.strip(" ,;:()[]{}")
        if not t:
            continue
        if t == "DJI" and i + 1 < len(tokens):
            nxt = tokens[i + 1].strip(" ,;:()[]{}")
            if nxt.startswith("DJI-"):
                nxt = nxt[4:]
            elif nxt.startswith("DJI") and len(nxt) > 3 and nxt[3] in {"-", "_"}:
                nxt = nxt[4:]
            candidates.append(nxt)
        if t.startswith("DJI-"):
            candidates.append(t[4:])
        elif t.startswith("DJI") and len(t) > 3 and t[3] in {"-", "_"}:
            candidates.append(t[4:])
        else:
            candidates.append(t)

    for cand in candidates:
        cand = cand.strip(" ,;:()[]{}")
        cand = cand.replace("_", "-").replace("/D", "-D")
        cand = re.sub(r"-+", "-", cand)
        if any(cand.startswith(fam) for fam in families):
            # Remove trailing descriptive words accidentally attached by punctuation.
            cand = re.split(r"[^A-Z0-9/-]", cand)[0]
            return "DJI-" + cand if not cand.startswith("DJI-") else cand
    return ""


def standardize_result(
    df: pd.DataFrame,
    *,
    retailer: str,
    source_file: str,
    year: int,
    week_number: int | None,
    source_code_col: str,
    source_model_col: str | None,
    sales_col: str | None,
    stock_col: str | None,
    source_amt_alias_col: str | None = None,
    source_part_col: str | None = None,
    ean_col: str | None = None,
    keep_zero_rows: bool = False,
) -> pd.DataFrame:
    out = pd.DataFrame()
    week_number = week_number or 0
    start, end = iso_week_bounds(year, week_number) if week_number else (pd.NaT, pd.NaT)
    out["Year"] = [year] * len(df)
    out["Week"] = [f"Week{week_number}" if week_number else ""] * len(df)
    out["Week_Number"] = [week_number] * len(df)
    out["Week_Start_Date"] = [start] * len(df)
    out["Week_End_Date"] = [end] * len(df)
    out["Retailer"] = [retailer] * len(df)
    out["Source_Code"] = df[source_code_col].map(clean_code) if source_code_col in df.columns else ""
    if source_amt_alias_col and source_amt_alias_col in df.columns:
        out["Source_AMT_Alias"] = df[source_amt_alias_col].map(clean_code)
    else:
        out["Source_AMT_Alias"] = ""
    if source_model_col and source_model_col in df.columns:
        out["Source_Model"] = df[source_model_col].map(norm_text)
    else:
        out["Source_Model"] = ""
    out["Sales_Qty"] = to_number(df[sales_col]) if sales_col and sales_col in df.columns else 0
    out["Stock_Qty"] = to_number(df[stock_col]) if stock_col and stock_col in df.columns else 0
    out["Source_File"] = source_file
    out["Source_PartNumber"] = df[source_part_col].map(clean_code) if source_part_col and source_part_col in df.columns else ""
    out["EAN"] = df[ean_col].map(clean_code) if ean_col and ean_col in df.columns else ""

    # Remove blank codes and optional zero-only rows.
    out = out[out["Source_Code"].astype(str).str.strip() != ""].copy()
    if not keep_zero_rows:
        out = out[(out["Sales_Qty"] != 0) | (out["Stock_Qty"] != 0)].copy()

    for c in ["Source_Code", "Source_AMT_Alias", "Source_Model", "Source_File", "Source_PartNumber", "EAN"]:
        out[c] = out[c].map(norm_text)

    # Group early to reduce downstream work.
    group_cols = [
        "Year",
        "Week",
        "Week_Number",
        "Week_Start_Date",
        "Week_End_Date",
        "Retailer",
        "Source_Code",
        "Source_AMT_Alias",
        "Source_Model",
        "Source_File",
        "Source_PartNumber",
        "EAN",
    ]
    if out.empty:
        return pd.DataFrame(columns=STANDARD_COLUMNS)
    grouped = out.groupby(group_cols, dropna=False, as_index=False)[["Sales_Qty", "Stock_Qty"]].sum()
    return grouped[STANDARD_COLUMNS]


@dataclass
class ParseContext:
    path: Path
    retailer: str
    file_type: str
    week_number: int | None
    year: int
    keep_zero_rows: bool


def parse_sdg_sales(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sale"], ["PartNumbers", "Sales Quantity"])
    code_col = find_col(df, ["Item_1", "Item.1", "Item Code", "Item"])
    # If Item is text description and Item_1 exists, prefer Item_1.
    for cand in ["Item_1", "Item.1", "Item Code"]:
        c = find_col(df, [cand], required=False)
        if c:
            code_col = c
            break
    return standardize_result(
        df,
        retailer="SDG",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=code_col,
        source_model_col=find_col(df, ["Item", "Article Description"], required=False),
        source_part_col=find_col(df, ["PartNumbers", "Part Numbers", "Part Number"], required=False),
        sales_col=find_col(df, ["Sales Quantity", "Sales Qty"], required=False),
        stock_col=None,
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_sdg_stock(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Stocks", "Stock"], ["Article", "Stock in Hand"])
    return standardize_result(
        df,
        retailer="SDG",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Article", "Item"]),
        source_model_col=find_col(df, ["Article Description", "Description"], required=False),
        sales_col=None,
        stock_col=find_col(df, ["Stock in Hand", "Stock", "SOH"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_virgin(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Table1", "Sheet1", "Report"], ["Sku", "SalesQuantity"])
    sku_col = find_col(df, ["Sku", "SKU"])
    name_col = find_col(df, ["Sku name", "SKU Name", "Description"], required=False)
    upc_col = find_col(df, ["UPC", "Barcode", "EAN"], required=False)
    base_cols = [c for c in [sku_col, name_col, upc_col] if c]
    metric_cols = [c for c in df.columns if "salesquantity" in norm_col_name(c) or "qtyonhand" in norm_col_name(c)]
    if not metric_cols:
        raise ValueError("Virgin parser could not find store-level SalesQuantity / Qty On Hand columns.")
    melted = df[base_cols + metric_cols].melt(id_vars=base_cols, value_vars=metric_cols, var_name="Attribute", value_name="Qty")
    attr_norm = melted["Attribute"].map(norm_col_name)
    melted["Metric"] = ""
    melted.loc[attr_norm.str.contains("salesquantity", na=False), "Metric"] = "Sales_Qty"
    melted.loc[attr_norm.str.contains("qtyonhand", na=False), "Metric"] = "Stock_Qty"
    melted = melted[melted["Metric"] != ""].copy()
    melted["Qty"] = to_number(melted["Qty"])
    piv = melted.pivot_table(index=base_cols, columns="Metric", values="Qty", aggfunc="sum", fill_value=0).reset_index()
    if "Sales_Qty" not in piv.columns:
        piv["Sales_Qty"] = 0
    if "Stock_Qty" not in piv.columns:
        piv["Stock_Qty"] = 0
    return standardize_result(
        piv,
        retailer="Virgin",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=sku_col,
        source_model_col=name_col,
        ean_col=upc_col,
        sales_col="Sales_Qty",
        stock_col="Stock_Qty",
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_xcity(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Report 1 (1)", "Report 1", "Sheet1"], ["Article", "Available Qty"])
    return standardize_result(
        df,
        retailer="Xcity",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Article", "SKU", "Item Code"]),
        source_model_col=find_col(df, ["Description", "Model Name", "Item Description"], required=False),
        source_part_col=find_col(df, ["Model Name"], required=False),
        ean_col=find_col(df, ["EAN", "Barcode", "UPC"], required=False),
        sales_col=find_col(df, ["Net Qty Sold", "Sales Qty", "Qty Sold"], required=False),
        stock_col=find_col(df, ["Available Qty", "Stock Qty", "SOH"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_amazon_sales(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["DJI SELL REPORT", "DF", "Sales"], ["ASIN", "Units"])
    return standardize_result(
        df,
        retailer="Amazon",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["ASIN"]),
        source_model_col=find_col(df, ["Product Title", "Title"], required=False),
        sales_col=find_col(df, ["Shipped Units", "Ordered Units", "Units"], required=False),
        stock_col=None,
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_amazon_stock(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["SOH", "Stock"], ["ASIN", "Sellable"])
    return standardize_result(
        df,
        retailer="Amazon",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["ASIN"]),
        source_model_col=find_col(df, ["Product Title", "Title"], required=False),
        sales_col=None,
        stock_col=find_col(df, ["Sellable On Hand Units", "Sellable Stock", "Stock"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_gs_sales(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sales"], ["ITEM CODE", "Grand Total"])
    brand_col = find_col(df, ["Brand", "Brand Name"], required=False)
    if brand_col:
        df[brand_col] = df[brand_col].ffill()
    df = filter_dji_rows(df, ["Brand", "Brand Name"], ["ITEM DESC", "ITEM Description", "Description", "Item Code"])
    return standardize_result(
        df,
        retailer="GS",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["ITEM CODE", "Item Code"]),
        source_model_col=find_col(df, ["ITEM DESC", "ITEM Description", "Description"], required=False),
        source_amt_alias_col=None,
        sales_col=find_col(df, ["Grand Total", "Total"], required=False),
        stock_col=None,
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_gs_stock(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Stocks", "Stock"], ["Item Code", "Total Qty"])
    brand_col = find_col(df, ["Brand Name", "Brand"], required=False)
    if brand_col:
        df[brand_col] = df[brand_col].ffill()
    df = filter_dji_rows(df, ["Brand Name", "Brand"], ["ITEM DESC", "ITEM Description", "Basic article", "Item Description", "Article Description", "Description", "Item Code", "Article"])
    return standardize_result(
        df,
        retailer="GS",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Item Code", "ITEM CODE"]),
        source_model_col=find_col(df, ["ITEM Description", "ITEM DESC", "Description"], required=False),
        sales_col=None,
        stock_col=find_col(df, ["Total Qty", "Stock Qty"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_emax_sales(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet1", "Sales"], ["Item Code", "Net Qty"])
    df = filter_dji_rows(df, ["Brand", "Brand Name"], ["Description", "Item Description", "Model No.", "Item Code"])
    return standardize_result(
        df,
        retailer="Emax",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Item Code", "ItemCode", "SKU"]),
        source_amt_alias_col=find_col(df, ["Model No.", "Model No", "Model"], required=False),
        source_model_col=find_col(df, ["Description", "Item Description"], required=False),
        sales_col=find_col(df, ["Net Qty", "Sales Qty", "Quantity"], required=False),
        stock_col=None,
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_emax_stock(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet1", "Stock"], ["Item Code", "Free Stock"])
    df = filter_dji_rows(df, ["Brand", "Brand Name"], ["Description", "Item Description", "Model No.", "Item Code"])
    return standardize_result(
        df,
        retailer="Emax",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Item Code", "ItemCode", "SKU"]),
        source_amt_alias_col=find_col(df, ["Model No.", "Model No", "Model"], required=False),
        source_model_col=find_col(df, ["Description", "Item Description"], required=False),
        sales_col=None,
        stock_col=find_col(df, ["Free Stock", "Stock", "SOH"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


def add_description_alias(df: pd.DataFrame, desc_col: str) -> pd.DataFrame:
    df = df.copy()
    df["_AMT_Alias_From_Description"] = df[desc_col].map(extract_amt_code_from_text)
    return df


def parse_ecity_sales(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet1", "Sales"], ["Item Code", "QTY"])
    df = filter_dji_rows(df, ["Brand", "Brand Name"], ["Description", "Item Description", "Model No.", "Item Code"])
    desc = find_col(df, ["Description", "Item Description"])
    df = add_description_alias(df, desc)
    return standardize_result(
        df,
        retailer="Ecity",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Item Code", "ItemCode", "SKU"]),
        source_amt_alias_col="_AMT_Alias_From_Description",
        source_model_col=desc,
        sales_col=find_col(df, ["QTY Sold", "Qty Sold", "Quantity", "QTY"], required=False),
        stock_col=None,
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_ecity_stock(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet1", "Stock"], ["Item Code", "Qty"])
    df = filter_dji_rows(df, ["Brand", "Brand Name"], ["Description", "Item Description", "Model No.", "Item Code"])
    desc = find_col(df, ["Description", "Item Description"])
    df = add_description_alias(df, desc)
    return standardize_result(
        df,
        retailer="Ecity",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Item Code", "ItemCode", "SKU"]),
        source_amt_alias_col="_AMT_Alias_From_Description",
        source_model_col=desc,
        sales_col=None,
        stock_col=find_col(df, ["Qty", "Stock Qty", "SOH"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_eros_sales(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["SALES", "Sales"], ["Sales Material", "Quantity"])
    df = filter_dji_rows(df, ["Brand Desc", "Brand"], ["Description", "Desc.", "Sales Material", "Material"])
    return standardize_result(
        df,
        retailer="Eros",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Sales Material", "Material", "Item Code"]),
        source_amt_alias_col=find_col(df, ["Sales Material", "Material", "Item Code"], required=False),
        source_model_col=find_col(df, ["Description", "Desc."], required=False),
        sales_col=find_col(df, ["Quantity", "Qty"], required=False),
        stock_col=None,
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_eros_stock(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["STOCK", "Stock"], ["Material", "Available"])
    df = filter_dji_rows(df, ["Brand", "Brand Desc"], ["Description", "Desc.", "Sales Material", "Material"])
    return standardize_result(
        df,
        retailer="Eros",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Material", "Sales Material", "Item Code"]),
        source_amt_alias_col=find_col(df, ["Material", "Sales Material", "Item Code"], required=False),
        source_model_col=find_col(df, ["Desc.", "Description"], required=False),
        sales_col=None,
        stock_col=find_col(df, ["Available Stock", "Stock", "Qty"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_ns_sales(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet", "Sheet1", "Sales"], ["Stock Description", "Quantity"])
    desc = find_col(df, ["Stock Description", "Stock description", "Description"])
    df = filter_dji_rows(df, [], [desc])
    return standardize_result(
        df,
        retailer="NS",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=desc,
        source_model_col=desc,
        sales_col=find_col(df, ["Quantity", "Qty"], required=False),
        stock_col=None,
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_ns_stock(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet", "Sheet1", "Stock"], ["Stock description", "Total Qty"])
    desc = find_col(df, ["Stock description", "Stock Description", "Description"])
    df = filter_dji_rows(df, [], [desc])
    return standardize_result(
        df,
        retailer="NS",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=desc,
        source_model_col=desc,
        sales_col=None,
        stock_col=find_col(df, ["Total Qty", "Qty", "Stock"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_noon_sales(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet1", "Sales"], ["SKU", "Units"])
    brand_col = find_col(df, ["Brand Code", "Brand"], required=False)
    if brand_col:
        mask = df[brand_col].astype(str).str.lower().str.strip().eq("dji")
        if mask.any():
            df = df[mask].copy()
    sku_col = find_col(df, ["SKU", "Sku"])
    title_col = find_col(df, ["Title En", "Title", "Product Title"], required=False)
    if title_col:
        df = filter_dji_rows(df, [], [title_col, sku_col])
    df = df.copy()
    df["_Noon_SKU_Base"] = df[sku_col].map(lambda x: clean_code(x).split("-")[0] if clean_code(x) else "")
    return standardize_result(
        df,
        retailer="Noon",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=sku_col,
        source_amt_alias_col="_Noon_SKU_Base",
        source_model_col=find_col(df, ["Title En", "Title", "Product Title"], required=False),
        sales_col=find_col(df, ["Units M", "Units", "Qty"], required=False),
        stock_col=None,
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_noon_stock(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet1", "Stock"], ["SKU Config", "Wms"])
    partner_col = find_col(df, ["ID Partner", "Partner"], required=False)
    if partner_col:
        mask = df[partner_col].map(clean_code).eq("9404")
        if mask.any():
            df = df[mask].copy()
    sku_col = find_col(df, ["SKU Config", "SKU", "Sku"])
    title_col = find_col(df, ["Title En", "Title", "Product Title"], required=False)
    if title_col:
        df = filter_dji_rows(df, [], [title_col, sku_col])
    return standardize_result(
        df,
        retailer="Noon",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=sku_col,
        source_amt_alias_col=sku_col,
        source_model_col=find_col(df, ["Title En", "Title", "Product Title"], required=False),
        sales_col=None,
        stock_col=find_col(df, ["Wms Saleable Stock", "WMS Saleable Stock", "Saleable Stock"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_jumbo_sales(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet1", "Sales"], ["Article", "Order Quantity"])
    df = filter_dji_rows(df, ["Brand Name", "Brand"], ["ITEM DESC", "ITEM Description", "Basic article", "Item Description", "Article Description", "Description", "Item Code", "Article"])
    return standardize_result(
        df,
        retailer="Jumbo",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Article", "Item Code", "SKU"]),
        source_model_col=find_col(df, ["Basic article", "Item Description", "Description"], required=False),
        sales_col=find_col(df, ["Order Quantity", "Qty", "Quantity"], required=False),
        stock_col=None,
        keep_zero_rows=ctx.keep_zero_rows,
    )


def parse_jumbo_stock(ctx: ParseContext) -> pd.DataFrame:
    df = read_excel_auto_header(ctx.path, ["Sheet1", "Stock"], ["Article", "ATP Physical"])
    df = filter_dji_rows(df, ["Brand", "Brand Name"], ["Description", "Item Description", "Model No.", "Item Code"])
    return standardize_result(
        df,
        retailer="Jumbo",
        source_file=ctx.path.name,
        year=ctx.year,
        week_number=ctx.week_number,
        source_code_col=find_col(df, ["Article", "Item Code", "SKU"]),
        source_part_col=find_col(df, ["Article Description"], required=False),
        source_model_col=find_col(df, ["Item Description", "Description"], required=False),
        sales_col=None,
        stock_col=find_col(df, ["ATP Physical", "Stock", "SOH"], required=False),
        keep_zero_rows=ctx.keep_zero_rows,
    )


PARSER_REGISTRY: dict[tuple[str, str], Callable[[ParseContext], pd.DataFrame]] = {
    ("SDG", "Sale"): parse_sdg_sales,
    ("SDG", "Stock"): parse_sdg_stock,
    ("Virgin", "Combined"): parse_virgin,
    ("Xcity", "Combined"): parse_xcity,
    ("Amazon", "Combined"): parse_amazon_sales,  # Fallback; stock needs Stock type in filename to separate.
    ("Amazon", "Sale"): parse_amazon_sales,
    ("Amazon", "Stock"): parse_amazon_stock,
    ("GS", "Sale"): parse_gs_sales,
    ("GS", "Stock"): parse_gs_stock,
    ("Emax", "Sale"): parse_emax_sales,
    ("Emax", "Stock"): parse_emax_stock,
    ("Ecity", "Sale"): parse_ecity_sales,
    ("Ecity", "Stock"): parse_ecity_stock,
    ("Eros", "Sale"): parse_eros_sales,
    ("Eros", "Stock"): parse_eros_stock,
    ("NS", "Sale"): parse_ns_sales,
    ("NS", "Stock"): parse_ns_stock,
    ("Noon", "Sale"): parse_noon_sales,
    ("Noon", "Stock"): parse_noon_stock,
    ("Jumbo", "Sale"): parse_jumbo_sales,
    ("Jumbo", "Stock"): parse_jumbo_stock,
}


def read_all_sheets(path: Path) -> dict[str, pd.DataFrame]:
    return pd.read_excel(path, sheet_name=None, dtype=object, engine="openpyxl")


def find_table_in_master_folder(folder: Path, required_cols: list[str], preferred_names: list[str]) -> tuple[pd.DataFrame, Path, str]:
    files = list_excel_files(folder)
    def score_path(p: Path) -> int:
        n = p.name.lower()
        return sum(1 for x in preferred_names if x.lower() in n)
    files = sorted(files, key=lambda p: score_path(p), reverse=True)
    for path in files:
        try:
            sheets = read_all_sheets(path)
        except Exception:
            continue
        for sheet_name, df in sheets.items():
            df = normalize_columns(df)
            normed = {norm_col_name(c) for c in df.columns}
            if all(norm_col_name(c) in normed for c in required_cols):
                return df, path, sheet_name
            # AMT description can use Itemcode/ItemName instead.
            if required_cols == ["AMT_Code", "AMT_Description"]:
                if {"itemcode", "itemname"}.issubset(normed):
                    return df, path, sheet_name
    raise FileNotFoundError(
        f"Could not find a master table with columns {required_cols} in {folder}. "
        f"Files checked: {[p.name for p in files]}"
    )


def load_code_map(master_folder: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    df, path, sheet = find_table_in_master_folder(
        master_folder,
        ["Retailer", "Retailer_Code", "AMT_Code"],
        ["code_map", "codemap", "mapping", "master"],
    )
    df = normalize_columns(df)
    retailer_col = find_col(df, ["Retailer"])
    retailer_code_col = find_col(df, ["Retailer_Code", "Retailer Code", "Code_To_Match"])
    amt_code_col = find_col(df, ["AMT_Code", "AMT Code"])
    amt_desc_col = find_col(df, ["AMT_Description", "AMT Description", "Description"], required=False)
    retailer_desc_col = find_col(df, ["Retailer_Description", "Retailer Description", "Source Description"], required=False)
    match_type_col = find_col(df, ["Match_Type", "Match Type"], required=False)

    out = pd.DataFrame({
        "Retailer": df[retailer_col].map(clean_code),
        "Retailer_Code": df[retailer_code_col].map(clean_code),
        "AMT_Code": df[amt_code_col].map(clean_code),
        "AMT_Description_From_Map": df[amt_desc_col].map(norm_text) if amt_desc_col else "",
        "Retailer_Description": df[retailer_desc_col].map(norm_text) if retailer_desc_col else "",
        "Match_Type": df[match_type_col].map(norm_text) if match_type_col else "Retailer SKU",
    })
    out = out[(out["Retailer"] != "") & (out["Retailer_Code"] != "") & (out["AMT_Code"] != "")].copy()
    out["Retailer_Norm"] = out["Retailer"].str.upper()
    out["Retailer_Code_Norm"] = out["Retailer_Code"].str.upper()

    duplicate_mask = out.duplicated(["Retailer_Norm", "Retailer_Code_Norm"], keep=False)
    duplicates = out[duplicate_mask].sort_values(["Retailer", "Retailer_Code"]).copy()

    # Keep first mapping for processing. Duplicates are exported for cleanup.
    out = out.drop_duplicates(["Retailer_Norm", "Retailer_Code_Norm"], keep="first").copy()
    print(f"Loaded Code_Map from {path.name} / {sheet}: {len(out):,} unique mappings; {len(duplicates):,} duplicate rows flagged.")
    return out, duplicates


def load_amt_descriptions(master_folder: Path, code_map: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Load official AMT descriptions.

    Priority is official AMT description sources only: AMT_Descriptions, Item Status, stock/brand reports.
    Code_Map descriptions are allowed only as a last-resort fallback because retailer/map descriptions
    can be inconsistent.
    """
    files = list_excel_files(master_folder)

    def official_score(path: Path) -> int:
        n = path.name.lower()
        score = 0
        for token in ["amt_description", "amt descriptions", "item status", "sellable stock", "all company", "brand"]:
            if token in n:
                score += 10
        if "code_map" in n or "codemap" in n or "mapping" in n:
            score -= 100
        return score

    issues: list[dict[str, Any]] = []
    official_files = sorted(files, key=official_score, reverse=True)
    for path in official_files:
        if official_score(path) < 0:
            continue
        try:
            sheets = read_all_sheets(path)
        except Exception as exc:
            issues.append({"Source_File": path.name, "Status": "ERROR", "Error": f"Could not read AMT description candidate: {exc}"})
            continue
        for sheet_name, raw_df in sheets.items():
            df = normalize_columns(raw_df)
            try:
                # Many AMT sellable reports have one or more blank/title rows before the real header.
                # If regular reading produces Unnamed columns, re-read with automatic header detection.
                if not (find_col(df, ["AMT_Code", "AMT Code"], required=False) or find_col(df, ["Itemcode", "Item Code"], required=False)):
                    try:
                        df = read_excel_auto_header(path, [sheet_name], ["Itemcode", "ItemName"])
                    except Exception:
                        try:
                            df = read_excel_auto_header(path, [sheet_name], ["AMT_Code", "AMT_Description"])
                        except Exception:
                            pass
                if find_col(df, ["AMT_Code", "AMT Code"], required=False) and find_col(df, ["AMT_Description", "AMT Description"], required=False):
                    code_col = find_col(df, ["AMT_Code", "AMT Code"])
                    desc_col = find_col(df, ["AMT_Description", "AMT Description"])
                elif find_col(df, ["Itemcode", "Item Code", "Itemcode"], required=False) and find_col(df, ["ItemName", "Item Name", "Description"], required=False):
                    code_col = find_col(df, ["Itemcode", "Item Code", "Itemcode"])
                    desc_col = find_col(df, ["ItemName", "Item Name", "Description"])
                else:
                    continue
                brand_col = find_col(df, ["Brand"], required=False)
                out = pd.DataFrame({
                    "AMT_Code": df[code_col].map(clean_code),
                    "AMT_Description": df[desc_col].map(norm_text),
                    "Brand": df[brand_col].map(norm_text) if brand_col else "",
                })
                if brand_col:
                    dji_mask = out["Brand"].str.lower().str.contains("dji", na=False)
                    if dji_mask.any():
                        out = out[dji_mask].copy()
                out = out[(out["AMT_Code"] != "") & (out["AMT_Description"] != "")].copy()
                if out.empty:
                    continue
                out["AMT_Code_Norm"] = out["AMT_Code"].str.upper()
                out = out.drop_duplicates(["AMT_Code_Norm"], keep="first")
                print(f"Loaded official AMT descriptions from {path.name} / {sheet_name}: {len(out):,} codes.")
                return out, pd.DataFrame(issues)
            except Exception as exc:
                issues.append({"Source_File": path.name, "Sheet": sheet_name, "Status": "ERROR", "Error": str(exc)})

    # Last resort fallback. This keeps the processor running, but Parser_Errors flags that official descriptions were missing.
    msg = "Official AMT description file not found. Falling back to Code_Map descriptions. Add AMT_Descriptions.xlsx or Item Status Report to 00_Master_Code_Map."
    print(f"WARNING: {msg}")
    out = code_map[["AMT_Code", "AMT_Description_From_Map"]].copy()
    out = out.rename(columns={"AMT_Description_From_Map": "AMT_Description"})
    out = out[(out["AMT_Code"] != "") & (out["AMT_Description"] != "")].copy()
    out["Brand"] = ""
    out["AMT_Code_Norm"] = out["AMT_Code"].str.upper()
    out = out.drop_duplicates(["AMT_Code_Norm"], keep="first")
    issues.append({"Source_File": "00_Master_Code_Map", "Status": "WARNING", "Error": msg})
    return out, pd.DataFrame(issues)

def build_global_maps(code_map: pd.DataFrame, amt_desc: pd.DataFrame) -> tuple[dict[str, dict[str, str]], dict[str, dict[str, str]]]:
    # AMT self map comes from AMT descriptions, not retailer descriptions.
    amt_self = {}
    for _, row in amt_desc.iterrows():
        code = clean_code(row["AMT_Code"]).upper()
        if code:
            amt_self[code] = {
                "AMT_Code": clean_code(row["AMT_Code"]),
                "AMT_Description": norm_text(row["AMT_Description"]),
                "Match_Type": "AMT Self Code",
            }

    ean_map: dict[str, dict[str, str]] = {}
    if "Match_Type" in code_map.columns:
        ean_rows = code_map[code_map["Match_Type"].str.lower().str.contains("ean|barcode|upc", na=False)].copy()
        for _, row in ean_rows.iterrows():
            key = clean_code(row["Retailer_Code"]).upper()
            if key and key not in ean_map:
                amt_code = clean_code(row["AMT_Code"])
                desc = norm_text(row.get("AMT_Description_From_Map", ""))
                if not desc:
                    desc_match = amt_desc[amt_desc["AMT_Code_Norm"].eq(amt_code.upper())]
                    desc = norm_text(desc_match.iloc[0]["AMT_Description"]) if not desc_match.empty else ""
                ean_map[key] = {
                    "AMT_Code": amt_code,
                    "AMT_Description": desc,
                    "Match_Type": "EAN",
                }
    return amt_self, ean_map


def is_amt_like(value: Any) -> bool:
    text = clean_code(value).upper()
    if not text:
        return False
    if text.startswith("DJI-"):
        return True
    # Allow some AMT codes without DJI- only if they are known families and contain digits.
    return bool(re.match(r"^(RS|ZA|ZM|ZN|ZX|ZPK|MIC|MVM|MV|NEO|FLIP|FAV)[A-Z0-9-]+$", text))


def normalize_amt_candidate(value: Any) -> str:
    text = clean_code(value).upper()
    if not text:
        return ""
    text = text.replace("_", "-").replace(" ", "-")
    text = re.sub(r"-+", "-", text)
    # Preserve display-unit suffixes if they exist in AMT desc; mapping stage handles exact first.
    if text.startswith("DJI-"):
        return text
    if re.match(r"^(RS|ZA|ZM|ZN|ZX|ZPK|MIC|MVM|MV|NEO|FLIP|FAV)[A-Z0-9-]+$", text):
        return "DJI-" + text
    return text


def map_rows(df: pd.DataFrame, code_map: pd.DataFrame, amt_desc: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        for c in ["AMT_Code", "AMT_Description", "Final_Match_Type"]:
            df[c] = []
        return df

    retailer_map: dict[tuple[str, str], dict[str, str]] = {}
    for _, row in code_map.iterrows():
        retailer = clean_code(row["Retailer"]).upper()
        code = clean_code(row["Retailer_Code"]).upper()
        if not retailer or not code:
            continue
        amt_code = clean_code(row["AMT_Code"])
        # AMT description is now expected to be maintained in Code_Map from the official sellable source.
        # Use the Code_Map AMT_Description first, and fall back to the official AMT description lookup only if blank.
        desc = norm_text(row.get("AMT_Description_From_Map", ""))
        if not desc:
            desc_match = amt_desc[amt_desc["AMT_Code_Norm"].eq(amt_code.upper())]
            desc = norm_text(desc_match.iloc[0]["AMT_Description"]) if not desc_match.empty else ""
        retailer_map[(retailer, code)] = {
            "AMT_Code": amt_code,
            "AMT_Description": desc,
            "Match_Type": norm_text(row.get("Match_Type", "Retailer SKU")) or "Retailer SKU",
        }
    amt_self, ean_map = build_global_maps(code_map, amt_desc)

    results_code = []
    results_desc = []
    results_type = []
    for _, row in df.iterrows():
        retailer = clean_code(row.get("Retailer", "")).upper()
        source_code = clean_code(row.get("Source_Code", "")).upper()
        source_alias = clean_code(row.get("Source_AMT_Alias", "")).upper()
        part_number = clean_code(row.get("Source_PartNumber", "")).upper()
        ean = clean_code(row.get("EAN", "")).upper()
        mapped = None

        # 1. Retailer + Source_Code
        if source_code:
            mapped = retailer_map.get((retailer, source_code))
        # 2. Retailer + Source_AMT_Alias
        if mapped is None and source_alias:
            mapped = retailer_map.get((retailer, source_alias))
        # 3. Global EAN / barcode map
        if mapped is None and ean:
            mapped = ean_map.get(ean)
        # 4. Global AMT self-code only for AMT-like candidates.
        if mapped is None:
            candidates = [source_alias, part_number, source_code]
            for cand in candidates:
                if is_amt_like(cand):
                    normalized = normalize_amt_candidate(cand)
                    mapped = amt_self.get(normalized)
                    if mapped is not None:
                        break
                    # Common display-unit suffix normalization: -D -> /D in AMT master.
                    if normalized.endswith("-D"):
                        mapped = amt_self.get(normalized[:-2] + " /D") or amt_self.get(normalized[:-2] + "/D")
                        if mapped is not None:
                            break

        if mapped is None:
            results_code.append("")
            results_desc.append("")
            results_type.append("Unmapped")
        else:
            results_code.append(mapped["AMT_Code"])
            results_desc.append(mapped.get("AMT_Description", ""))
            results_type.append(mapped.get("Match_Type", "Mapped"))

    out = df.copy()
    out["AMT_Code"] = results_code
    out["AMT_Description"] = results_desc
    out["Final_Match_Type"] = results_type
    return out


def cache_key_for(path: Path, parser_key: str, settings: dict[str, Any]) -> str:
    h = file_hash(path)
    payload = f"{path.name}|{parser_key}|{h}|{PARSER_VERSION}|{settings.get('reporting_year')}|{settings.get('keep_zero_rows')}"
    return hashlib.sha1(payload.encode("utf-8")).hexdigest()


def process_file(ctx: ParseContext, parser: Callable[[ParseContext], pd.DataFrame], cache_folder: Path, settings: dict[str, Any]) -> tuple[pd.DataFrame, dict[str, Any]]:
    parser_key = f"{ctx.retailer}_{ctx.file_type}_{parser.__name__}"
    cache_folder.mkdir(parents=True, exist_ok=True)
    key = cache_key_for(ctx.path, parser_key, settings)
    cache_file = cache_folder / f"{key}.pkl"
    log = {
        "Source_File": ctx.path.name,
        "Retailer": ctx.retailer,
        "File_Type": ctx.file_type,
        "Week_Number": ctx.week_number,
        "Parser": parser.__name__,
        "Cache_Status": "miss",
        "Rows_Normalized": 0,
        "Seconds": 0,
        "Status": "OK",
        "Error": "",
    }
    start = time.time()
    if cache_file.exists():
        df = pd.read_pickle(cache_file)
        log["Cache_Status"] = "hit"
        log["Rows_Normalized"] = len(df)
        log["Seconds"] = round(time.time() - start, 3)
        return df, log
    try:
        df = parser(ctx)
        df.to_pickle(cache_file)
        log["Rows_Normalized"] = len(df)
        log["Seconds"] = round(time.time() - start, 3)
        return df, log
    except Exception as exc:
        log["Status"] = "ERROR"
        log["Error"] = str(exc)
        log["Seconds"] = round(time.time() - start, 3)
        return pd.DataFrame(columns=STANDARD_COLUMNS), log



def is_probably_dji_unmapped(row: pd.Series) -> bool:
    """Keep Mapping_Issues focused on DJI rows only.

    Rows containing known non-DJI brand terms are suppressed. Rows with DJI/product-family
    terms remain so missing DJI mappings can be added manually.
    """
    parts = [
        row.get("Source_Code", ""), row.get("Source_AMT_Alias", ""), row.get("Source_PartNumber", ""),
        row.get("EAN", ""), row.get("Source_Model", ""), row.get("Source_File", ""),
    ]
    text = " ".join(norm_text(x) for x in parts).lower()
    if not text.strip():
        return False
    exclude_terms = [
        "hollyland", "lark", "godox", "plaud", "nanlite", "mirascreen", "ad300pro",
        "shotgun microphone", "ring light", "portable flash", "mars m1", "profile wireless", "led light",
    ]
    if any(t in text for t in exclude_terms):
        return False
    include_terms = [
        "dji", "osmo", "mavic", "neo", "avata", "flip", "ronin", "phantom", "tello", "spark",
        "osmo action", "osmo mobile", "osmo pocket", "osmo nano", "mini 4k", "mini 5 pro",
        "rs 4", "rs 5", "mic 3", "mic mini",
    ]
    if any(t in text for t in include_terms):
        return True
    # AMT-like code patterns are also likely DJI in this processor context.
    for value in [row.get("Source_Code", ""), row.get("Source_AMT_Alias", ""), row.get("Source_PartNumber", "")]:
        if is_amt_like(value):
            return True
    return False


def join_unique_values(series: pd.Series, max_items: int = 25) -> str:
    """Join unique non-empty values from a grouped column.

    This keeps Master_RAW pivot-friendly: one row per Week/Retailer/AMT_Code, while still
    preserving source detail fields for audit. Values are sorted in first-seen order.
    """
    seen: list[str] = []
    seen_norm: set[str] = set()
    for value in series:
        text = norm_text(value)
        if not text:
            continue
        key = text.upper()
        if key in seen_norm:
            continue
        seen_norm.add(key)
        seen.append(text)
        if len(seen) >= max_items:
            break
    if not seen:
        return ""
    suffix = "" if len(seen_norm) <= max_items else " ..."
    return " | ".join(seen) + suffix


def build_master_raw(mapped_ok: pd.DataFrame) -> pd.DataFrame:
    """Build the final business-facing Master_RAW.

    Output grain is intentionally one row per Year/Week/Retailer/AMT_Code.
    Sales and stock from separate retailer files are combined into the same row.
    Source audit columns are retained as joined unique values, so the user can still trace
    where the row came from and pivot later.
    """
    if mapped_ok.empty:
        return pd.DataFrame(columns=OUTPUT_DETAIL_COLUMNS)

    group_cols = [
        "Year", "Week", "Week_Number", "Week_Start_Date", "Week_End_Date",
        "Retailer", "AMT_Code", "AMT_Description",
    ]
    for c in OUTPUT_DETAIL_COLUMNS:
        if c not in mapped_ok.columns:
            mapped_ok[c] = "" if c not in {"Sales_Qty", "Stock_Qty", "Year", "Week_Number"} else 0

    agg_spec = {
        "Sales_Qty": ("Sales_Qty", "sum"),
        "Stock_Qty": ("Stock_Qty", "sum"),
        "Source_Code": ("Source_Code", join_unique_values),
        "Source_AMT_Alias": ("Source_AMT_Alias", join_unique_values),
        "Source_PartNumber": ("Source_PartNumber", join_unique_values),
        "EAN": ("EAN", join_unique_values),
        "Source_Model": ("Source_Model", join_unique_values),
        "Source_File": ("Source_File", join_unique_values),
        "Final_Match_Type": ("Final_Match_Type", join_unique_values),
    }
    out = mapped_ok.groupby(group_cols, dropna=False, as_index=False).agg(**agg_spec)
    out = out[OUTPUT_DETAIL_COLUMNS].copy()
    out = out.sort_values(["Year", "Week_Number", "Retailer", "AMT_Code"]).reset_index(drop=True)
    return out


def _write_excel_file(path: Path, master_raw_detail: pd.DataFrame, mapping_issues: pd.DataFrame) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        master_raw_detail.to_excel(writer, sheet_name="Master_RAW", index=False)
        mapping_issues.to_excel(writer, sheet_name="Mapping_Issues", index=False)
        wb = writer.book
        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for col_cells in ws.columns:
                header = str(col_cells[0].value or "")
                max_len = min(max([len(str(c.value)) if c.value is not None else 0 for c in col_cells[:200]] + [len(header)]) + 2, 55)
                ws.column_dimensions[col_cells[0].column_letter].width = max(10, max_len)


def write_output(output_path: Path, master_raw_detail: pd.DataFrame, mapping_issues: pd.DataFrame) -> Path:
    """Write only the two business-facing sheets requested by the user.

    If the normal output workbook is open in Excel/OneDrive and locked, write a timestamped
    fallback file instead of failing the whole run.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        _write_excel_file(output_path, master_raw_detail, mapping_issues)
        return output_path
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback_path = output_path.with_name(f"{output_path.stem}_{timestamp}{output_path.suffix}")
        print("WARNING: Could not overwrite the existing output file.")
        print("It is probably open in Excel, locked by OneDrive, or you do not have write permission.")
        print(f"Writing a new timestamped file instead: {fallback_path}")
        _write_excel_file(fallback_path, master_raw_detail, mapping_issues)
        return fallback_path


def main() -> int:
    base_dir = Path(__file__).resolve().parent
    settings = load_settings(base_dir)
    input_folder = base_dir / settings["input_folder"]
    master_folder = base_dir / settings["master_folder"]
    output_folder = base_dir / settings["output_folder"]
    cache_folder = base_dir / settings["cache_folder"]
    year = int(settings["reporting_year"])
    keep_zero_rows = bool(settings.get("keep_zero_rows", False))

    print("=" * 80)
    print("DJI Master RAW Processor")
    print(f"Base folder:   {base_dir}")
    print(f"Input folder:  {input_folder}")
    print(f"Master folder: {master_folder}")
    print(f"Output folder: {output_folder}")
    print(f"Year:          {year}")
    if settings.get("default_week_number") not in (None, "", 0):
        print(f"Default week:  {settings['default_week_number']}")
    print("=" * 80)

    if not input_folder.exists():
        print(f"ERROR: Input folder not found: {input_folder}")
        return 1
    if not master_folder.exists():
        print(f"ERROR: Master folder not found: {master_folder}")
        return 1

    code_map, map_duplicates = load_code_map(master_folder)
    amt_desc, amt_desc_load_issues = load_amt_descriptions(master_folder, code_map)

    all_rows = []
    logs = []
    unsupported = []
    files = list_excel_files(input_folder)
    if not files:
        print("No weekly report files found.")
        return 1

    print(f"Found {len(files)} Excel files in weekly folder.")
    for path in files:
        retailer, file_type, week_number = detect_file(path)
        if week_number is None and settings.get("default_week_number") not in (None, "", 0):
            week_number = int(settings["default_week_number"])
        parser = PARSER_REGISTRY.get((retailer, file_type))
        # Some workbooks contain both sales and stock sheets in one file. Process both.
        if retailer == "Amazon" and file_type == "Combined":
            for ft, prs in [("Sale", parse_amazon_sales), ("Stock", parse_amazon_stock)]:
                ctx = ParseContext(path, retailer, ft, week_number, year, keep_zero_rows)
                df, log = process_file(ctx, prs, cache_folder, settings)
                all_rows.append(df)
                logs.append(log)
                print(f"{path.name} [{ft}] -> {log['Rows_Normalized']:,} rows ({log['Cache_Status']}, {log['Seconds']}s)")
            continue
        if retailer == "GS" and file_type == "Combined":
            for ft, prs in [("Sale", parse_gs_sales), ("Stock", parse_gs_stock)]:
                ctx = ParseContext(path, retailer, ft, week_number, year, keep_zero_rows)
                df, log = process_file(ctx, prs, cache_folder, settings)
                all_rows.append(df)
                logs.append(log)
                print(f"{path.name} [{ft}] -> {log['Rows_Normalized']:,} rows ({log['Cache_Status']}, {log['Seconds']}s)")
            continue
        if parser is None:
            unsupported.append({
                "Source_File": path.name,
                "Retailer": retailer,
                "File_Type": file_type,
                "Week_Number": week_number,
                "Status": "UNSUPPORTED",
                "Error": "No parser registered for this retailer/file type."
            })
            print(f"UNSUPPORTED: {path.name} -> Retailer={retailer}, Type={file_type}")
            continue
        ctx = ParseContext(path, retailer, file_type, week_number, year, keep_zero_rows)
        df, log = process_file(ctx, parser, cache_folder, settings)
        all_rows.append(df)
        logs.append(log)
        print(f"{path.name} -> {log['Rows_Normalized']:,} rows ({log['Cache_Status']}, {log['Seconds']}s)")

    processing_log = pd.DataFrame(logs)
    parser_errors = pd.concat([
        processing_log[processing_log["Status"].ne("OK")].copy(),
        pd.DataFrame(unsupported),
        amt_desc_load_issues,
    ], ignore_index=True, sort=False)

    normalized = pd.concat(all_rows, ignore_index=True, sort=False) if all_rows else pd.DataFrame(columns=STANDARD_COLUMNS)
    for c in STANDARD_COLUMNS:
        if c not in normalized.columns:
            normalized[c] = "" if c not in {"Sales_Qty", "Stock_Qty", "Year", "Week_Number"} else 0
    normalized = normalized[STANDARD_COLUMNS].copy()

    print(f"Normalized rows before mapping: {len(normalized):,}")
    mapped = map_rows(normalized, code_map, amt_desc)

    # Final Master_RAW: one row per Year/Week/Retailer/AMT_Code.
    # Sales and stock from separate files are combined in the same row. Source audit columns
    # are retained as joined unique values for later pivoting / checking.
    mapped_ok = mapped[mapped["AMT_Code"].astype(str).str.strip().ne("")].copy()
    missing_desc = mapped_ok[mapped_ok["AMT_Description"].astype(str).str.strip().eq("")][["AMT_Code"]].drop_duplicates().copy()
    master_raw_detail = build_master_raw(mapped_ok)

    issues_base = mapped[mapped["AMT_Code"].astype(str).str.strip().eq("")].copy()
    if not issues_base.empty:
        issues_base = issues_base[issues_base.apply(is_probably_dji_unmapped, axis=1)].copy()
    issue_cols = ["Year", "Week", "Week_Number", "Week_Start_Date", "Week_End_Date", "Retailer", "Source_Code", "Source_AMT_Alias", "Source_PartNumber", "EAN", "Source_Model", "Source_File"]
    if issues_base.empty:
        mapping_issues = pd.DataFrame(columns=issue_cols + ["Rows", "Sales_Qty", "Stock_Qty"])
    else:
        mapping_issues = issues_base.groupby(issue_cols, dropna=False, as_index=False).agg(
            Rows=("Source_Code", "size"),
            Sales_Qty=("Sales_Qty", "sum"),
            Stock_Qty=("Stock_Qty", "sum"),
        ).sort_values(["Retailer", "Source_Code"]).reset_index(drop=True)

    output_path = output_folder / "Master_RAW_Output.xlsx"
    output_path = write_output(output_path, master_raw_detail, mapping_issues)

    print("=" * 80)
    print(f"Master_RAW rows:        {len(master_raw_detail):,}")
    print(f"Mapping issue rows:     {len(mapping_issues):,}")
    # Internal diagnostics are not exported; the workbook intentionally has only two sheets.
    print(f"Output saved:          {output_path}")
    print("=" * 80)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
