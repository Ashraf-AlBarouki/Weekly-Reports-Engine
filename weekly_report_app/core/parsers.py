from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Callable

import pandas as pd

from .dates import iso_week_dates
from .io_utils import clean_text, normalize_code
from .mapping import is_dji_like, NON_DJI_PATTERNS
from .models import MASTER_RAW_COLUMNS, ManifestFile, WeekManifest

ParserFunc = Callable[[Path, WeekManifest, ManifestFile, dict[str, Any]], pd.DataFrame]


def empty_frame() -> pd.DataFrame:
    return pd.DataFrame(columns=MASTER_RAW_COLUMNS + ["Is_DJI_Candidate"])


def _std_cols(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def _col(df: pd.DataFrame, *names: str) -> str | None:
    lower = {str(c).strip().lower(): c for c in df.columns}
    for name in names:
        if name.lower() in lower:
            return lower[name.lower()]
    # contains fallback
    for name in names:
        n = name.lower()
        for lk, orig in lower.items():
            if n in lk:
                return orig
    return None


def _read_table(path: Path, required_any: list[str] | None = None, sheet_hint: str | None = None, max_header: int = 12) -> tuple[pd.DataFrame, str]:
    xls = pd.ExcelFile(path)
    sheets = xls.sheet_names
    if sheet_hint:
        preferred = [s for s in sheets if sheet_hint.lower() in s.lower()]
        sheets = preferred + [s for s in sheets if s not in preferred]
    for sheet in sheets:
        for header in range(max_header + 1):
            try:
                df = pd.read_excel(path, sheet_name=sheet, header=header, dtype=object)
            except Exception:
                continue
            df = _std_cols(df)
            if required_any is None:
                return df, sheet
            cols = "|".join([c.lower() for c in df.columns])
            if all(any(r.lower() in c.lower() for c in df.columns) for r in required_any):
                return df, sheet
            if all(r.lower() in cols for r in required_any):
                return df, sheet
    # fallback first sheet
    return _std_cols(pd.read_excel(path, sheet_name=xls.sheet_names[0], dtype=object)), xls.sheet_names[0]


def _num(series: pd.Series | Any) -> pd.Series:
    if isinstance(series, pd.Series):
        return pd.to_numeric(series, errors="coerce").fillna(0)
    return pd.Series(dtype=float)




def _resolve_store(store_map: Any, retailer: str, store_code: Any = "", store_name: Any = "") -> dict[str, str]:
    if hasattr(store_map, "resolve"):
        return store_map.resolve(retailer, store_code, store_name)
    # Backward-compatible fallback for older store_map.json structures.
    code = clean_text(store_code)
    name = clean_text(store_name)
    city = ""
    if isinstance(store_map, dict):
        ret = store_map.get(retailer, {})
        if isinstance(ret, dict):
            val = ret.get(code) or ret.get(name) or ""
            if isinstance(val, dict):
                name = clean_text(val.get("Store_Name") or val.get("name") or name or code)
                city = clean_text(val.get("City") or "")
            elif val:
                name = clean_text(val)
    return {"Store_Name": name or code, "City": city, "Tier": ""}


def _infer_row_store_columns(df: pd.DataFrame) -> tuple[str | None, str | None]:
    # Prefer explicit code columns over text location columns.
    code_col = _col(df, "Storecodes", "Store Code", "Location Code", "Site", "Site Code", "Whs", "Stor. Loc.", "Header Storage Location", "Store", "Location")
    name_col = _col(df, "Store Name", "Site Name", "Site Name.1", "Location Name", "Location")
    return code_col, name_col


def _is_total_or_non_store_column(name: Any) -> bool:
    n = str(name or "").strip().lower()
    if not n:
        return True
    blocked = {
        "brand", "brand name", "item code", "item desc", "item description", "item description", "item", "description",
        "retail", "retp", "aging", "pending", "grand total", "total", "total qty", "total quantity",
        "source", "article", "article description", "basic article", "order quantity", "net value", "sales unit",
    }
    if n in blocked:
        return True
    if "total" in n or n.startswith("unnamed"):
        return True
    return False


def _parse_wide_store_report(
    path: Path,
    week: WeekManifest,
    mf: ManifestFile,
    sheet_hint: str,
    code_names: list[str],
    model_names: list[str],
    qty_col: str,
    store_map: dict[str, Any],
    brand_names: list[str] | None = None,
    exclude_cols: list[str] | None = None,
) -> pd.DataFrame:
    """Parse reports where each store/location is a separate column, e.g. GS Sales/Stocks."""
    df, sheet = _read_table(path, required_any=code_names + model_names, sheet_hint=sheet_hint, max_header=10)
    df = _std_cols(df)
    code_col = _col(df, *code_names)
    model_col = _col(df, *model_names)
    if code_col is None or model_col is None:
        raise ValueError(f"Missing required columns in {path.name}: code={code_col}, model={model_col}")
    brand_col = _col(df, *(brand_names or [])) if brand_names else None
    exclude = {str(c).strip().lower() for c in (exclude_cols or [])}
    identity_cols = {str(x).strip().lower() for x in [code_col, model_col, brand_col] if x}
    store_cols = []
    for c in df.columns:
        lc = str(c).strip().lower()
        if lc in identity_cols or lc in exclude or _is_total_or_non_store_column(c):
            continue
        # Keep columns that have at least one numeric/non-zero value.
        vals = pd.to_numeric(df[c], errors="coerce").fillna(0)
        if vals.abs().sum() != 0:
            store_cols.append(c)
    rows: list[dict[str, Any]] = []
    start, end = iso_week_dates(week.year, week.week_number)
    for idx, r in df.iterrows():
        source_code = normalize_code(r.get(code_col))
        source_model = clean_text(r.get(model_col))
        brand_text = clean_text(r.get(brand_col)) if brand_col else ""
        is_dji = ("DJI" in brand_text.upper()) or is_dji_like(source_code, source_model)
        if not is_dji or not source_code:
            continue
        for c in store_cols:
            val = pd.to_numeric(pd.Series([r.get(c)]), errors="coerce").fillna(0).iloc[0]
            if val == 0:
                continue
            store_code = clean_text(c)
            rows.append({
                "Year": week.year, "Week": week.week_id, "Week_Number": week.week_number,
                "Week_Start_Date": start.isoformat(), "Week_End_Date": end.isoformat(),
                "Retailer": mf.retailer, "Report_Type": mf.report_type,
                "Store_Code": store_code, "Store_Name": _resolve_store(store_map, mf.retailer, store_code, "").get("Store_Name", ""),
                "City": _resolve_store(store_map, mf.retailer, store_code, "").get("City", ""),
                "AMT_Code": "", "AMT_Description": "",
                "Sales_Qty": float(val) if qty_col == "Sales_Qty" else 0,
                "Stock_Qty": float(val) if qty_col == "Stock_Qty" else 0,
                "Source_Code": source_code, "Source_AMT_Alias": "", "Source_PartNumber": "", "EAN": "",
                "Source_Model": source_model, "Source_File": path.name, "Source_Sheet": sheet,
                "Source_Row_Number": int(idx) + 1, "Final_Match_Type": "", "Is_DJI_Candidate": True,
            })
    return _finish(pd.DataFrame(rows)) if rows else empty_frame()


def _common(week: WeekManifest, mf: ManifestFile, n: int, sheet: str, file_name: str) -> pd.DataFrame:
    start, end = iso_week_dates(week.year, week.week_number)
    return pd.DataFrame({
        "Year": [week.year] * n,
        "Week": [week.week_id] * n,
        "Week_Number": [week.week_number] * n,
        "Week_Start_Date": [start.isoformat()] * n,
        "Week_End_Date": [end.isoformat()] * n,
        "Retailer": [mf.retailer] * n,
        "Report_Type": [mf.report_type] * n,
        "Store_Code": [""] * n,
        "Store_Name": [""] * n,
        "City": [""] * n,
        "AMT_Code": [""] * n,
        "AMT_Description": [""] * n,
        "Source_File": [file_name] * n,
        "Source_Sheet": [sheet] * n,
        "Source_Row_Number": list(range(1, n + 1)),
    })


def _finish(df: pd.DataFrame) -> pd.DataFrame:
    for c in MASTER_RAW_COLUMNS:
        if c not in df.columns:
            df[c] = "" if c not in {"Sales_Qty", "Stock_Qty", "Year", "Week_Number"} else 0
    if "Is_DJI_Candidate" not in df.columns:
        df["Is_DJI_Candidate"] = df.apply(lambda r: is_dji_like(r.get("Source_Code"), r.get("Source_AMT_Alias"), r.get("Source_PartNumber"), r.get("Source_Model")), axis=1)
    df["Sales_Qty"] = pd.to_numeric(df["Sales_Qty"], errors="coerce").fillna(0)
    df["Stock_Qty"] = pd.to_numeric(df["Stock_Qty"], errors="coerce").fillna(0)
    for c in ["Source_Code", "Source_AMT_Alias", "Source_PartNumber", "EAN", "Source_Model", "Store_Code", "Store_Name", "City"]:
        if c in df.columns:
            df[c] = df[c].map(clean_text)
    df = df[df["Is_DJI_Candidate"].fillna(False)]
    return df[MASTER_RAW_COLUMNS + ["Is_DJI_Candidate"]]


def _basic_parse(path: Path, week: WeekManifest, mf: ManifestFile, store_map: Any, sheet_hint: str | None, code_names: list[str], model_names: list[str], qty_name: list[str], qty_col: str, brand_names: list[str] | None = None, alias_names: list[str] | None = None, ean_names: list[str] | None = None, part_names: list[str] | None = None) -> pd.DataFrame:
    df, sheet = _read_table(path, required_any=code_names + model_names, sheet_hint=sheet_hint)
    df = _std_cols(df)
    code_col = _col(df, *code_names)
    model_col = _col(df, *model_names)
    qty_src = _col(df, *qty_name)
    if code_col is None or model_col is None or qty_src is None:
        raise ValueError(f"Missing required columns in {path.name}: code={code_col}, model={model_col}, qty={qty_src}")
    brand_col = _col(df, *(brand_names or [])) if brand_names else None
    alias_col = _col(df, *(alias_names or [])) if alias_names else None
    ean_col = _col(df, *(ean_names or [])) if ean_names else None
    part_col = _col(df, *(part_names or [])) if part_names else None
    out = _common(week, mf, len(df), sheet, path.name)
    out["Source_Code"] = df[code_col].map(normalize_code)
    out["Source_Model"] = df[model_col].map(clean_text)
    out["Source_AMT_Alias"] = df[alias_col].map(normalize_code) if alias_col else ""
    out["Source_PartNumber"] = df[part_col].map(normalize_code) if part_col else ""
    out["EAN"] = df[ean_col].map(normalize_code) if ean_col else ""
    out["Sales_Qty"] = 0
    out["Stock_Qty"] = 0
    out[qty_col] = _num(df[qty_src])
    store_code_col, store_name_col = _infer_row_store_columns(df)
    if store_code_col:
        out["Store_Code"] = df[store_code_col].map(clean_text)
    if store_name_col:
        out["Store_Name"] = df[store_name_col].map(clean_text)
    if store_code_col or store_name_col:
        metas = [_resolve_store(store_map, mf.retailer, sc, sn) for sc, sn in zip(out["Store_Code"], out["Store_Name"])]
        out["Store_Name"] = [m.get("Store_Name", "") for m in metas]
        out["City"] = [m.get("City", "") for m in metas]
    elif mf.retailer in {"Amazon", "Noon"}:
        out["Store_Code"] = "Online"
        out["Store_Name"] = "Online"
        out["City"] = "Online"
    # Non-DJI patterns in the product text always win, even if a retailer's
    # brand column is unreliable or broadly tagged as DJI.
    text_block = (out["Source_Code"].astype(str) + " " + out["Source_AMT_Alias"].astype(str) + " " + out["Source_Model"].astype(str))
    not_non_dji = ~text_block.str.contains(NON_DJI_PATTERNS, na=False)
    if brand_col:
        brand = df[brand_col].astype(str)
        brand_is_dji = brand.str.contains("DJI", case=False, na=False) & not_non_dji
        inferred_is_dji = out.apply(lambda r: is_dji_like(r.get("Source_Code"), r.get("Source_AMT_Alias"), r.get("Source_Model")), axis=1)
        out["Is_DJI_Candidate"] = brand_is_dji | inferred_is_dji
    else:
        out["Is_DJI_Candidate"] = out.apply(lambda r: is_dji_like(r.get("Source_Code"), r.get("Source_AMT_Alias"), r.get("Source_Model")), axis=1)
    return _finish(out)


def parse_sdg_sale(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    df, sheet = _read_table(path, ["Sales Quantity"], "Sale")
    code = _col(df, "Item_1", "Item.1", "Item Code", "Item No", "Article") or "Item"
    model = _col(df, "Item") or code
    part = _col(df, "PartNumbers", "Part Numbers")
    qty = _col(df, "Sales Quantity", "Sale Quantity", "Qty")
    # SDG sales has duplicated Location columns: numeric site code and store name.
    location_cols = [c for c in df.columns if str(c).strip().lower().startswith("location")]
    loc_code_col = location_cols[0] if len(location_cols) >= 1 else None
    loc_name_col = location_cols[1] if len(location_cols) >= 2 else None
    out = _common(week, mf, len(df), sheet, path.name)
    out["Source_Code"] = df[code].map(normalize_code)
    out["Source_Model"] = df[model].map(clean_text)
    out["Source_PartNumber"] = df[part].map(normalize_code) if part else ""
    out["Sales_Qty"] = _num(df[qty]) if qty else 0
    out["Stock_Qty"] = 0
    if loc_code_col is not None:
        out["Store_Code"] = df[loc_code_col].map(clean_text)
    if loc_name_col is not None:
        out["Store_Name"] = df[loc_name_col].map(clean_text)
    if loc_code_col is not None or loc_name_col is not None:
        metas = [_resolve_store(store_map, mf.retailer, sc, sn) for sc, sn in zip(out["Store_Code"], out["Store_Name"])]
        out["Store_Name"] = [m.get("Store_Name", "") for m in metas]
        out["City"] = [m.get("City", "") for m in metas]
    out["Is_DJI_Candidate"] = True
    return _finish(out)


def parse_sdg_stock(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, "Stock", ["Article"], ["Article Description", "Description"], ["Stock in Hand", "SOH"], "Stock_Qty")


def parse_virgin_combined(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    df, sheet = _read_table(path, ["Sku", "Sku name"], None, max_header=15)
    sku = _col(df, "Sku")
    name = _col(df, "Sku name", "SKU Name")
    upc = _col(df, "UPC", "Barcode", "EAN")
    if not sku or not name:
        raise ValueError("Virgin parser could not find Sku/Sku name columns")
    store_cols = [c for c in df.columns if re.match(r"^\s*\d+\.(SalesQuantity|Qty On Hand)\s*$", str(c), flags=re.I)]
    rows: list[dict[str, Any]] = []
    virgin_store_map = store_map.get("Virgin", {}) if isinstance(store_map, dict) else {}
    start, end = iso_week_dates(week.year, week.week_number)
    for idx, r in df.iterrows():
        source_code = normalize_code(r.get(sku))
        source_model = clean_text(r.get(name))
        ean = normalize_code(r.get(upc)) if upc else ""
        if not is_dji_like(source_code, source_model, ean):
            continue
        bucket: dict[str, dict[str, float]] = {}
        for c in store_cols:
            m = re.match(r"^\s*(\d+)\.(SalesQuantity|Qty On Hand)\s*$", str(c), flags=re.I)
            if not m:
                continue
            store, metric = m.group(1), m.group(2).lower()
            val = pd.to_numeric(pd.Series([r.get(c)]), errors="coerce").fillna(0).iloc[0]
            if val == 0:
                # keep stock zero rows? no, avoid huge output
                continue
            bucket.setdefault(store, {"Sales_Qty": 0.0, "Stock_Qty": 0.0})
            if "sales" in metric:
                bucket[store]["Sales_Qty"] += float(val)
            else:
                bucket[store]["Stock_Qty"] += float(val)
        for store, vals in bucket.items():
            rows.append({
                "Year": week.year, "Week": week.week_id, "Week_Number": week.week_number,
                "Week_Start_Date": start.isoformat(), "Week_End_Date": end.isoformat(),
                "Retailer": mf.retailer, "Report_Type": mf.report_type,
                "Store_Code": store, "Store_Name": _resolve_store(store_map, mf.retailer, store, "").get("Store_Name", ""),
                "City": _resolve_store(store_map, mf.retailer, store, "").get("City", ""),
                "AMT_Code": "", "AMT_Description": "",
                "Sales_Qty": vals["Sales_Qty"], "Stock_Qty": vals["Stock_Qty"],
                "Source_Code": source_code, "Source_AMT_Alias": "", "Source_PartNumber": "", "EAN": ean,
                "Source_Model": source_model, "Source_File": path.name, "Source_Sheet": sheet,
                "Source_Row_Number": int(idx) + 1, "Final_Match_Type": "", "Is_DJI_Candidate": True,
            })
    return _finish(pd.DataFrame(rows)) if rows else empty_frame()


def parse_amazon_sale(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, "SELL", ["ASIN"], ["Product Title", "Title"], ["Shipped Units", "Ordered Units"], "Sales_Qty")


def parse_amazon_stock(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, "SOH", ["ASIN"], ["Product Title", "Title"], ["Sellable On Hand Units", "Sellable Stock"], "Stock_Qty")


def parse_amazon_combined(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    sale_mf = ManifestFile(path.name, mf.retailer, "Sale", True)
    stock_mf = ManifestFile(path.name, mf.retailer, "Stock", True)
    parts = []
    try:
        parts.append(parse_amazon_sale(path, week, sale_mf, store_map))
    except Exception:
        pass
    try:
        parts.append(parse_amazon_stock(path, week, stock_mf, store_map))
    except Exception:
        pass
    return pd.concat(parts, ignore_index=True) if parts else empty_frame()


def parse_xcity_combined(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    df, sheet = _read_table(path, ["Article"], "Report")
    code = _col(df, "Article")
    model = _col(df, "Description", "Model Name") or code
    sales = _col(df, "Net Qty Sold", "Sales Qty")
    stock = _col(df, "Available Qty", "Stock Qty")
    ean = _col(df, "EAN", "Barcode", "UPC")
    out = _common(week, mf, len(df), sheet, path.name)
    out["Source_Code"] = df[code].map(normalize_code)
    out["Source_Model"] = df[model].map(clean_text)
    out["EAN"] = df[ean].map(normalize_code) if ean else ""
    out["Sales_Qty"] = _num(df[sales]) if sales else 0
    out["Stock_Qty"] = _num(df[stock]) if stock else 0
    out["Is_DJI_Candidate"] = out.apply(lambda r: is_dji_like(r.get("Source_Code"), r.get("Source_Model"), r.get("EAN")), axis=1)
    return _finish(out)


def parse_gs_sale(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _parse_wide_store_report(
        path, week, mf, "Sales", ["ITEM CODE"], ["ITEM DESC"], "Sales_Qty", store_map,
        brand_names=["Brand"], exclude_cols=["Retail", "Grand Total"]
    )


def parse_gs_stock(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _parse_wide_store_report(
        path, week, mf, "Stocks", ["Item Code"], ["ITEM Description"], "Stock_Qty", store_map,
        brand_names=["Brand Name", "Brand"], exclude_cols=["Aging", "Pending", "Total Qty", "RetP"]
    )


def parse_gs_combined(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    sale_mf = ManifestFile(path.name, mf.retailer, "Sale", True)
    stock_mf = ManifestFile(path.name, mf.retailer, "Stock", True)
    parts = []
    try: parts.append(parse_gs_sale(path, week, sale_mf, store_map))
    except Exception: pass
    try: parts.append(parse_gs_stock(path, week, stock_mf, store_map))
    except Exception: pass
    return pd.concat(parts, ignore_index=True) if parts else empty_frame()


def parse_emax_sale(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, None, ["Item Code"], ["Description"], ["Net Qty"], "Sales_Qty", brand_names=["Brand"], alias_names=["Model No."])


def parse_emax_stock(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, None, ["Item Code"], ["Description"], ["Free Stock"], "Stock_Qty", brand_names=["Brand"], alias_names=["Model No."])


def _extract_amt_from_text(text: Any) -> str:
    t = clean_text(text).upper()
    m = re.search(r"DJI[-\s]+([A-Z0-9]+(?:-[A-Z0-9]+){0,3})", t)
    if m:
        return "DJI-" + m.group(1).replace(" ", "-")
    m2 = re.search(r"\b(RS\d{3,4}[A-Z0-9-]*)\b", t)
    if m2:
        return m2.group(1)
    return ""


def parse_ecity_sale(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    out = _basic_parse(path, week, mf, store_map, None, ["Item Code"], ["Description"], ["QTY Sold", "Qty Sold"], "Sales_Qty", brand_names=["Brand"])
    out["Source_AMT_Alias"] = out["Source_Model"].map(_extract_amt_from_text)
    return _finish(out)


def parse_ecity_stock(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    out = _basic_parse(path, week, mf, store_map, None, ["Item Code"], ["Description"], ["Qty", "Quantity"], "Stock_Qty", brand_names=["Brand"])
    out["Source_AMT_Alias"] = out["Source_Model"].map(_extract_amt_from_text)
    return _finish(out)


def parse_eros_sale(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, "SALES", ["Sales Material"], ["Description"], ["Quantity"], "Sales_Qty", brand_names=["Brand Desc"], alias_names=["Sales Material"])


def parse_eros_stock(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, "STOCK", ["Material"], ["Desc.", "Description"], ["Available Stock"], "Stock_Qty", brand_names=["Brand"], alias_names=["Material"])


def parse_ns_sale(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, None, ["Stock Description"], ["Stock Description"], ["Quantity"], "Sales_Qty")


def parse_ns_stock(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    # NS stock is a two-row header wide-store report: row 3 has store names, row 4 has Qty.
    raw = pd.read_excel(path, sheet_name=0, header=None, dtype=object)
    if raw.shape[0] < 4:
        return empty_frame()
    store_header = raw.iloc[2].tolist()
    qty_header = raw.iloc[3].tolist()
    data = raw.iloc[4:].reset_index(drop=True)
    rows: list[dict[str, Any]] = []
    start, end = iso_week_dates(week.year, week.week_number)
    for idx, r in data.iterrows():
        source_model = clean_text(r.iloc[0] if len(r) else "")
        if not is_dji_like(source_model):
            continue
        for j in range(1, len(r)):
            store_raw = clean_text(store_header[j] if j < len(store_header) else "")
            qty_label = clean_text(qty_header[j] if j < len(qty_header) else "")
            if not store_raw or "grand" in store_raw.lower() or "total" in qty_label.lower():
                continue
            val = pd.to_numeric(pd.Series([r.iloc[j]]), errors="coerce").fillna(0).iloc[0]
            if val == 0:
                continue
            # Store header is usually like '106-Dubai Mall'.
            if "-" in store_raw:
                code, name = store_raw.split("-", 1)
            else:
                code, name = store_raw, store_raw
            meta = _resolve_store(store_map, mf.retailer, code.strip(), name.strip())
            rows.append({
                "Year": week.year, "Week": week.week_id, "Week_Number": week.week_number,
                "Week_Start_Date": start.isoformat(), "Week_End_Date": end.isoformat(),
                "Retailer": mf.retailer, "Report_Type": mf.report_type,
                "Store_Code": clean_text(code), "Store_Name": meta.get("Store_Name", "") or clean_text(name),
                "City": meta.get("City", ""),
                "AMT_Code": "", "AMT_Description": "",
                "Sales_Qty": 0, "Stock_Qty": float(val),
                "Source_Code": source_model, "Source_AMT_Alias": "", "Source_PartNumber": "", "EAN": "",
                "Source_Model": source_model, "Source_File": path.name, "Source_Sheet": "Sheet",
                "Source_Row_Number": int(idx) + 5, "Final_Match_Type": "", "Is_DJI_Candidate": True,
            })
    return _finish(pd.DataFrame(rows)) if rows else empty_frame()


def parse_noon_sale(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    out = _basic_parse(path, week, mf, store_map, None, ["SKU"], ["Title En", "Title"], ["Units M", "Units"], "Sales_Qty", brand_names=["Brand Code", "Brand"], alias_names=["SKU"])
    out["Source_AMT_Alias"] = out["Source_AMT_Alias"].map(lambda x: normalize_code(str(x).split("-")[0]) if normalize_code(x) else "")
    return _finish(out)


def parse_noon_stock(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, None, ["SKU Config"], ["Title En", "Title"], ["Wms Saleable Stock", "Saleable Stock"], "Stock_Qty", alias_names=["SKU Config"])


def parse_jumbo_sale(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, None, ["Article"], ["Basic article"], ["Order Quantity"], "Sales_Qty", brand_names=["Brand Name"])


def parse_jumbo_stock(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    return _basic_parse(path, week, mf, store_map, None, ["Article"], ["Item Description", "Article Description"], ["ATP Physical"], "Stock_Qty", brand_names=["Brand"], part_names=["Article Description"])


def parse_unsupported(path: Path, week: WeekManifest, mf: ManifestFile, store_map: dict[str, Any]) -> pd.DataFrame:
    raise NotImplementedError(f"No parser yet for {mf.retailer} / {mf.report_type}")

PARSER_REGISTRY: dict[tuple[str, str], ParserFunc] = {
    ("SDG", "Sale"): parse_sdg_sale,
    ("SDG", "Stock"): parse_sdg_stock,
    ("Virgin", "Combined"): parse_virgin_combined,
    ("Amazon", "Sale"): parse_amazon_sale,
    ("Amazon", "Stock"): parse_amazon_stock,
    ("Amazon", "Combined"): parse_amazon_combined,
    ("Xcity", "Combined"): parse_xcity_combined,
    ("Xcity", "Sale"): parse_xcity_combined,
    ("Xcity", "Stock"): parse_xcity_combined,
    ("GS", "Combined"): parse_gs_combined,
    ("GS", "Sale"): parse_gs_sale,
    ("GS", "Stock"): parse_gs_stock,
    ("Emax", "Sale"): parse_emax_sale,
    ("Emax", "Stock"): parse_emax_stock,
    ("Ecity", "Sale"): parse_ecity_sale,
    ("Ecity", "Stock"): parse_ecity_stock,
    ("Eros", "Sale"): parse_eros_sale,
    ("Eros", "Stock"): parse_eros_stock,
    ("NS", "Sale"): parse_ns_sale,
    ("NS", "Stock"): parse_ns_stock,
    ("Noon", "Sale"): parse_noon_sale,
    ("Noon", "Stock"): parse_noon_stock,
    ("Jumbo", "Sale"): parse_jumbo_sale,
    ("Jumbo", "Stock"): parse_jumbo_stock,
}
