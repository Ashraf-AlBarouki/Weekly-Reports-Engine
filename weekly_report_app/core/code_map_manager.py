from __future__ import annotations

import shutil
from pathlib import Path
from typing import Any

import pandas as pd

from .io_utils import clean_text, normalize_key
from .paths import master_map_dir

REQUIRED_CODE_MAP_COLUMNS = [
    "Retailer",
    "Retailer_Code",
    "AMT_Code",
    "AMT_Description",
    "Retailer_Description",
    "Match_Type",
]

DEFAULT_MATCH_TYPES = [
    "Retailer SKU",
    "ASIN",
    "EAN",
    "UPC",
    "Barcode",
    "AMT Self Code",
    "Retailer Alias",
]


def code_map_path(master_folder: Path) -> Path:
    return master_map_dir(master_folder) / "Code_Map.xlsx"


def template_code_map_path() -> Path:
    # templates/ is located two parents above this file: package_root/templates
    return Path(__file__).resolve().parents[2] / "templates" / "Code_Map.xlsx"


def ensure_code_map(master_folder: Path) -> Path:
    master_map_dir(master_folder).mkdir(parents=True, exist_ok=True)
    target = code_map_path(master_folder)
    if target.exists():
        return target
    template = template_code_map_path()
    if template.exists():
        shutil.copy2(template, target)
        return target
    # Create an empty code map if no template exists.
    df = pd.DataFrame(columns=REQUIRED_CODE_MAP_COLUMNS)
    with pd.ExcelWriter(target, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Code_Map", index=False)
    return target


def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    # Try to recover common naming differences.
    rename = {}
    for c in df.columns:
        norm = normalize_key(c).replace(" ", "_")
        if norm in {"RETAILER", "RETAILER_NAME"}:
            rename[c] = "Retailer"
        elif norm in {"RETAILER_CODE", "SOURCE_CODE", "CODE_TO_MATCH", "SKU", "ASIN", "EAN"}:
            rename[c] = "Retailer_Code"
        elif norm in {"AMT_CODE", "AMT_ITEM_CODE", "ITEMCODE", "ITEM_CODE"}:
            rename[c] = "AMT_Code"
        elif norm in {"AMT_DESCRIPTION", "AMT_DESC", "ITEMNAME", "ITEM_NAME"}:
            rename[c] = "AMT_Description"
        elif norm in {"RETAILER_DESCRIPTION", "SOURCE_MODEL", "DESCRIPTION"}:
            rename[c] = "Retailer_Description"
        elif norm in {"MATCH_TYPE", "TYPE"}:
            rename[c] = "Match_Type"
    if rename:
        df = df.rename(columns=rename)
    for col in REQUIRED_CODE_MAP_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df = df[REQUIRED_CODE_MAP_COLUMNS].copy()
    for col in REQUIRED_CODE_MAP_COLUMNS:
        df[col] = df[col].map(lambda x: clean_text(x))
    df = df[(df["Retailer_Code"].str.strip() != "") & (df["AMT_Code"].str.strip() != "")].copy()
    return df


def load_code_map(master_folder: Path) -> pd.DataFrame:
    path = ensure_code_map(master_folder)
    try:
        xls = pd.ExcelFile(path)
        sheet = "Code_Map" if "Code_Map" in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(path, sheet_name=sheet, dtype=object)
    except Exception as exc:
        raise RuntimeError(f"Could not read Code_Map.xlsx: {exc}") from exc
    df = _normalize_columns(df)
    df.insert(0, "Row_ID", range(1, len(df) + 1))
    return df


def save_code_map(master_folder: Path, df: pd.DataFrame) -> Path:
    path = ensure_code_map(master_folder)
    df = df.copy()
    if "Row_ID" in df.columns:
        df = df.drop(columns=["Row_ID"])
    df = _normalize_columns(df)
    # Keep only one mapping per Retailer + Retailer_Code. Last edit wins.
    df["_key"] = df["Retailer"].map(normalize_key) + "|" + df["Retailer_Code"].map(normalize_key)
    df = df.drop_duplicates(subset=["_key"], keep="last").drop(columns=["_key"])
    df = df.sort_values(["Retailer", "Retailer_Code", "AMT_Code"], kind="stable")
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Code_Map", index=False)
    return path


def search_code_map(master_folder: Path, query: str = "", retailer: str = "", limit: int = 1000) -> list[dict[str, Any]]:
    df = load_code_map(master_folder)
    if retailer:
        df = df[df["Retailer"].map(normalize_key) == normalize_key(retailer)]
    if query:
        q = normalize_key(query)
        mask = pd.Series(False, index=df.index)
        for col in REQUIRED_CODE_MAP_COLUMNS:
            mask = mask | df[col].map(normalize_key).str.contains(q, regex=False, na=False)
        df = df[mask]
    return df.head(limit).fillna("").to_dict("records")


def add_mapping(master_folder: Path, row: dict[str, Any]) -> dict[str, Any]:
    df = load_code_map(master_folder)
    new = {col: clean_text(row.get(col, "")) for col in REQUIRED_CODE_MAP_COLUMNS}
    if not new["Retailer"] or not new["Retailer_Code"] or not new["AMT_Code"]:
        raise ValueError("Retailer, Retailer_Code, and AMT_Code are required.")
    df = pd.concat([df, pd.DataFrame([new])], ignore_index=True)
    save_code_map(master_folder, df)
    # Return the matching saved row.
    rows = search_code_map(master_folder, new["Retailer_Code"], new["Retailer"], limit=50)
    return rows[-1] if rows else new


def update_mapping(master_folder: Path, row_id: int, row: dict[str, Any]) -> dict[str, Any]:
    df = load_code_map(master_folder)
    if row_id < 1 or row_id > len(df):
        raise IndexError("Invalid Row_ID")
    idx = df.index[row_id - 1]
    for col in REQUIRED_CODE_MAP_COLUMNS:
        if col in row:
            df.at[idx, col] = clean_text(row.get(col, ""))
    if not df.at[idx, "Retailer"] or not df.at[idx, "Retailer_Code"] or not df.at[idx, "AMT_Code"]:
        raise ValueError("Retailer, Retailer_Code, and AMT_Code are required.")
    save_code_map(master_folder, df)
    return load_code_map(master_folder).iloc[min(row_id - 1, len(load_code_map(master_folder)) - 1)].fillna("").to_dict()


def delete_mapping(master_folder: Path, row_id: int) -> None:
    df = load_code_map(master_folder)
    if row_id < 1 or row_id > len(df):
        raise IndexError("Invalid Row_ID")
    df = df.drop(df.index[row_id - 1]).reset_index(drop=True)
    save_code_map(master_folder, df)


def replace_code_map_from_file(master_folder: Path, source_file: Path) -> Path:
    target = code_map_path(master_folder)
    master_map_dir(master_folder).mkdir(parents=True, exist_ok=True)
    # Validate it can be read and normalized before replacing.
    xls = pd.ExcelFile(source_file)
    sheet = "Code_Map" if "Code_Map" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(source_file, sheet_name=sheet, dtype=object)
    df = _normalize_columns(df)
    if df.empty:
        raise ValueError("The selected file does not contain valid code-map rows.")
    save_code_map(master_folder, df)
    return target


def code_map_summary(master_folder: Path) -> dict[str, Any]:
    df = load_code_map(master_folder)
    duplicate_count = 0
    if not df.empty:
        keys = df["Retailer"].map(normalize_key) + "|" + df["Retailer_Code"].map(normalize_key)
        duplicate_count = int(keys.duplicated(keep=False).sum())
    return {
        "path": str(code_map_path(master_folder)),
        "rows": int(len(df)),
        "retailers": sorted([x for x in df["Retailer"].dropna().unique().tolist() if str(x).strip()]),
        "duplicate_key_rows": duplicate_count,
    }
