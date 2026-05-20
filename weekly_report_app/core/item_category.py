from __future__ import annotations

import shutil
from pathlib import Path
from typing import Any

import pandas as pd

from .io_utils import clean_text, normalize_key, normalize_code
from .paths import master_map_dir

CATEGORY_COLUMNS = ["Category", "Sub_Cat_1", "Sub_Cat_2", "Sub_Cat_3", "Sub_Cat_4"]


def template_item_category_path() -> Path:
    return Path(__file__).resolve().parents[2] / "templates" / "DJI_Item_Master_Category.xlsx"


def item_category_path(master_folder: Path) -> Path:
    return master_map_dir(master_folder) / "DJI_Item_Master_Category.xlsx"


def ensure_item_category(master_folder: Path) -> Path | None:
    master_map_dir(master_folder).mkdir(parents=True, exist_ok=True)
    target = item_category_path(master_folder)
    if target.exists():
        return target
    template = template_item_category_path()
    if template.exists():
        shutil.copy2(template, target)
        return target
    return None


def _normalize_category_df(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    rename: dict[Any, str] = {}
    for c in df.columns:
        k = normalize_key(c).replace(" ", "_")
        if k in {"CODE", "ITEMCODE", "ITEM_CODE", "AMT_CODE"}:
            rename[c] = "AMT_Code"
        elif k in {"DESC", "DESCRIPTION", "AMT_DESCRIPTION", "ITEMNAME"}:
            rename[c] = "AMT_Description"
        elif k in {"CATEGORY", "CAT"}:
            rename[c] = "Category"
        elif k in {"SUB_CAT_1", "SUBCAT1", "SUB_CATEGORY_1"}:
            rename[c] = "Sub_Cat_1"
        elif k in {"SUB_CAT_2", "SUBCAT2", "SUB_CATEGORY_2"}:
            rename[c] = "Sub_Cat_2"
        elif k in {"SUB_CAT_3", "SUBCAT3", "SUB_CATEGORY_3"}:
            rename[c] = "Sub_Cat_3"
        elif k in {"SUB_CAT_4", "SUBCAT4", "SUB_CATEGORY_4"}:
            rename[c] = "Sub_Cat_4"
    if rename:
        df = df.rename(columns=rename)
    if "AMT_Code" not in df.columns:
        return pd.DataFrame(columns=["AMT_Code"] + CATEGORY_COLUMNS)
    for c in CATEGORY_COLUMNS:
        if c not in df.columns:
            df[c] = ""
    out = df[["AMT_Code"] + CATEGORY_COLUMNS].copy()
    out["AMT_Code"] = out["AMT_Code"].map(normalize_code)
    for c in CATEGORY_COLUMNS:
        out[c] = out[c].map(clean_text)
    out = out[out["AMT_Code"].str.strip() != ""].drop_duplicates(subset=["AMT_Code"], keep="last")
    return out


def load_item_categories(master_folder: Path) -> pd.DataFrame:
    path = ensure_item_category(master_folder)
    files: list[Path] = []
    if path and path.exists():
        files.append(path)
    files.extend([p for p in master_map_dir(master_folder).glob("*Item*Master*Category*.xlsx") if p not in files])
    for p in files:
        try:
            xls = pd.ExcelFile(p)
        except Exception:
            continue
        for sheet in xls.sheet_names:
            for header in range(0, 8):
                try:
                    df = pd.read_excel(p, sheet_name=sheet, header=header, dtype=object)
                except Exception:
                    continue
                norm = _normalize_category_df(df)
                if not norm.empty:
                    return norm
    return pd.DataFrame(columns=["AMT_Code"] + CATEGORY_COLUMNS)


def enrich_categories(df: pd.DataFrame, master_folder: Path) -> pd.DataFrame:
    out = df.copy()
    for c in CATEGORY_COLUMNS:
        if c not in out.columns:
            out[c] = ""
    cats = load_item_categories(master_folder)
    if cats.empty or "AMT_Code" not in out.columns:
        return out
    cats = cats.copy()
    cats["_k"] = cats["AMT_Code"].map(normalize_key)
    lookup = cats.set_index("_k")[CATEGORY_COLUMNS].to_dict("index")
    vals = [lookup.get(normalize_key(code), {}) for code in out["AMT_Code"]]
    for c in CATEGORY_COLUMNS:
        out[c] = [clean_text(v.get(c, "")) for v in vals]
    return out
