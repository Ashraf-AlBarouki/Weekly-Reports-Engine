from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pandas as pd

from .io_utils import clean_text, normalize_key, normalize_code
from .paths import master_map_dir

NON_DJI_PATTERNS = re.compile(
    r"HOLLYLAND|\bLARK\b|GODOX|PLAUD|MIRASCREEN|NANLITE|AD300|SHOTGUN MICROPHONE|BI-COLOR|RING LIGHT|MARS M1|PROFILE WIRELESS|FOC\s*-\s*DJI",
    re.I,
)
DJI_PATTERNS = re.compile(
    r"\bDJI\b|OSMO|MAVIC|\bMINI\s*[345]\b|\bNEO\b|AVATA|RONIN|\bRS\s*[345]\b|\bRS[345]\b|POCKET\s*[234]|ACTION\s*[456]|MIC\s*[123]|\bOM\s*[678]\b|ZENMUSE|PHANTOM|TELLO|FLIP",
    re.I,
)
AMT_CODE_PATTERN = re.compile(r"^(DJI-|RS\d|RS\d|DJI[A-Z0-9])", re.I)


def is_dji_like(*values: Any) -> bool:
    text = " ".join(clean_text(v) for v in values if clean_text(v))
    if not text:
        return False
    if NON_DJI_PATTERNS.search(text):
        return False
    return bool(DJI_PATTERNS.search(text) or re.search(r"\bDJI-[A-Z0-9]", text, re.I))


def is_amt_like(value: Any) -> bool:
    text = normalize_key(value)
    if not text:
        return False
    return text.startswith("DJI-") or bool(re.match(r"^RS\d", text))


def normalize_amt_candidate(value: Any) -> str:
    """Return an official AMT code candidate if the value clearly contains one.

    Safe fallback only: this function maps AMT-like aliases/part numbers, not
    arbitrary retailer SKUs. It supports common retailer formatting variants
    such as MVM500P-C3 -> DJI-MVM500P-C3 and ZPK400C2 -> DJI-ZPK400-C2.
    """
    text = normalize_key(value)
    if not text:
        return ""
    text = text.replace("DJI ", "DJI-").replace("_", "-")
    text = re.sub(r"[^A-Z0-9/\-\s]", "", text).strip()
    text = text.replace(" ", "-")
    if text.endswith("-D"):
        text = text[:-2]
    if text.endswith("/D"):
        text = text[:-2]
    # direct AMT-like
    if text.startswith("DJI-") or re.match(r"^RS\d", text):
        return text if text.startswith("DJI-") else f"DJI-{text}"
    # Common source part-number variants without DJI- prefix.
    t = text
    replacements = {
        "MVM2004KC1": "MVM200-4K-C1",
    }
    t = replacements.get(t, t)
    m = re.match(r"^(MVM500P)C([123])$", t)
    if m:
        t = f"{m.group(1)}-C{m.group(2)}"
    m = re.match(r"^(RS400P)C1$", t)
    if m:
        t = "RS400P-C1"
    m = re.match(r"^([A-Z]+\d+)(C\d)$", t)
    if m:
        t = f"{m.group(1)}-{m.group(2)}"
    # Known short DJI family codes.
    if re.match(r"^(MIC|MVM|ZPK|ZN|ZA|ZM|ZX|FAV|NEO|FLIP|MVA|RS)\w", t):
        return f"DJI-{t}"
    return ""


def extract_amt_candidate_from_text(value: Any) -> str:
    text = clean_text(value)
    if not text:
        return ""
    upper = text.upper()
    # Specific descriptions where a short code does not directly equal AMT code.
    if "ZPK400C2" in upper or ("POCKET 4" in upper and "CREATOR" in upper):
        return "DJI-ZPK400-C2"
    if "ZPK400C1" in upper or ("POCKET 4" in upper and "STANDARD" in upper):
        return "DJI-ZPK400-C1"
    if "ON001" in upper and "128GB" in upper:
        return "DJI-ZN100-128G"
    if "ON001" in upper and "64GB" in upper:
        return "DJI-ZN100-64G"
    if "AC004" in upper and "ADVENTURE" in upper:
        return "DJI-ZA500-C2"
    if "AC004" in upper and "STANDARD" in upper:
        return "DJI-ZA500-C1"
    # Direct DJI-code patterns inside descriptions.
    m = re.search(r"\bDJI[-\s]([A-Z0-9]+(?:[-]?[A-Z0-9]+){0,4})", upper)
    if m:
        return normalize_amt_candidate("DJI-" + m.group(1))
    return ""


def _standardize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def _find_columns(df: pd.DataFrame, candidates: list[str]) -> dict[str, str]:
    lower = {str(c).strip().lower(): c for c in df.columns}
    out: dict[str, str] = {}
    for cand in candidates:
        if cand.lower() in lower:
            out[cand] = lower[cand.lower()]
    return out


def _read_first_matching_table(path: Path, required_columns: list[str], sheet_hints: list[str] | None = None) -> tuple[pd.DataFrame, str]:
    xls = pd.ExcelFile(path)
    sheets = xls.sheet_names
    if sheet_hints:
        preferred = [s for s in sheets if any(h.lower() in s.lower() for h in sheet_hints)]
        sheets = preferred + [s for s in sheets if s not in preferred]
    for sheet in sheets:
        for header in range(0, 12):
            try:
                df = pd.read_excel(path, sheet_name=sheet, header=header, dtype=object)
            except Exception:
                continue
            df = _standardize_columns(df)
            cols = {c.lower() for c in df.columns}
            if all(req.lower() in cols for req in required_columns):
                return df, sheet
    raise FileNotFoundError(f"Could not find table with columns {required_columns} in {path.name}")


class MappingEngine:
    def __init__(self, master_folder: Path):
        self.master_folder = master_folder
        self.code_map = self._load_code_map()
        self.amt_descriptions = self._load_amt_descriptions()
        self.retailer_code_map = self._build_retailer_map()
        self.global_amt_codes = {normalize_key(k): v for k, v in self.amt_descriptions.items()}
        self.global_ean_map = self._build_global_ean_map()

    def _load_code_map(self) -> pd.DataFrame:
        folder = master_map_dir(self.master_folder)
        candidates = [folder / "Code_Map.xlsx", folder / "Code Map.xlsx", folder / "code_map.xlsx"]
        existing = [p for p in candidates if p.exists()]
        if not existing:
            existing = list(folder.glob("*Code*Map*.xlsx"))
        if not existing:
            raise FileNotFoundError(f"Code_Map.xlsx not found in {folder}")
        path = existing[0]
        df, _sheet = _read_first_matching_table(path, ["Retailer", "Retailer_Code", "AMT_Code"], ["code", "map"])
        df = _standardize_columns(df)
        for col in ["Retailer", "Retailer_Code", "AMT_Code", "AMT_Description", "Retailer_Description", "Match_Type"]:
            if col not in df.columns:
                df[col] = ""
            df[col] = df[col].map(normalize_code)
        df = df[(df["Retailer"].astype(str).str.strip() != "") & (df["Retailer_Code"].astype(str).str.strip() != "") & (df["AMT_Code"].astype(str).str.strip() != "")]
        df["Retailer_Key"] = df["Retailer"].map(normalize_key)
        df["Retailer_Code_Key"] = df["Retailer_Code"].map(normalize_key)
        df = df.drop_duplicates(subset=["Retailer_Key", "Retailer_Code_Key"], keep="last")
        return df

    def _load_amt_descriptions(self) -> dict[str, str]:
        folder = master_map_dir(self.master_folder)
        files = []
        for pat in ["AMT_Descriptions*.xlsx", "*Sellable*Stock*.xlsx", "*Item*Status*.xlsx", "dji codes*.xlsx"]:
            files.extend(folder.glob(pat))
        files = [p for p in files if p.name.lower() != "code_map.xlsx"]
        descriptions: dict[str, str] = {}
        for path in files:
            try:
                xls = pd.ExcelFile(path)
            except Exception:
                continue
            for sheet in xls.sheet_names:
                for header in range(0, 12):
                    try:
                        df = pd.read_excel(path, sheet_name=sheet, header=header, dtype=object)
                    except Exception:
                        continue
                    df = _standardize_columns(df)
                    cols_lower = {c.lower(): c for c in df.columns}
                    code_col = cols_lower.get("amt_code") or cols_lower.get("itemcode") or cols_lower.get("item code") or cols_lower.get("code")
                    desc_col = cols_lower.get("amt_description") or cols_lower.get("itemname") or cols_lower.get("item name") or cols_lower.get("description")
                    brand_col = cols_lower.get("brand")
                    if not code_col or not desc_col:
                        continue
                    temp = df[[code_col, desc_col] + ([brand_col] if brand_col else [])].copy()
                    temp.columns = ["AMT_Code", "AMT_Description"] + (["Brand"] if brand_col else [])
                    if "Brand" in temp.columns:
                        temp = temp[temp["Brand"].map(lambda x: normalize_key(x) == "DJI")]
                    for _, row in temp.iterrows():
                        code = normalize_code(row.get("AMT_Code"))
                        desc = clean_text(row.get("AMT_Description"))
                        if code and desc and is_amt_like(code):
                            descriptions[normalize_key(code)] = desc
        # code_map fallback descriptions
        if hasattr(self, "code_map"):
            for _, row in self.code_map.iterrows():
                code = normalize_code(row.get("AMT_Code"))
                desc = clean_text(row.get("AMT_Description"))
                if code and desc and normalize_key(code) not in descriptions:
                    descriptions[normalize_key(code)] = desc
        if not descriptions:
            raise FileNotFoundError("No AMT descriptions found. Add AMT_Descriptions.xlsx or Item Status/Sellable Stock report in 00_Master_Code_Map.")
        return descriptions

    def _build_retailer_map(self) -> dict[tuple[str, str], dict[str, str]]:
        out: dict[tuple[str, str], dict[str, str]] = {}
        for _, r in self.code_map.iterrows():
            key = (normalize_key(r["Retailer"]), normalize_key(r["Retailer_Code"]))
            amt = normalize_code(r["AMT_Code"])
            desc = self.official_description(amt) or clean_text(r.get("AMT_Description"))
            out[key] = {"AMT_Code": amt, "AMT_Description": desc, "Match_Type": clean_text(r.get("Match_Type")) or "Retailer SKU"}
        return out

    def _build_global_ean_map(self) -> dict[str, dict[str, str]]:
        out: dict[str, dict[str, str]] = {}
        for _, r in self.code_map.iterrows():
            match_type = normalize_key(r.get("Match_Type"))
            code = normalize_key(r.get("Retailer_Code"))
            if match_type in {"EAN", "UPC", "BARCODE"} or (code.isdigit() and len(code) >= 11):
                amt = normalize_code(r.get("AMT_Code"))
                if amt:
                    out[code] = {"AMT_Code": amt, "AMT_Description": self.official_description(amt), "Match_Type": "EAN"}
        return out

    def official_description(self, amt_code: Any) -> str:
        return self.amt_descriptions.get(normalize_key(amt_code), "")

    def map_row(self, row: dict[str, Any]) -> tuple[str, str, str]:
        retailer = normalize_key(row.get("Retailer"))
        source_code = normalize_key(row.get("Source_Code"))
        alias = normalize_key(row.get("Source_AMT_Alias"))
        part = normalize_key(row.get("Source_PartNumber"))
        ean = normalize_key(row.get("EAN"))
        source_model = clean_text(row.get("Source_Model"))

        # 1) Retailer-specific mappings are the primary truth.
        for code, label in [(source_code, "Retailer SKU"), (alias, "Retailer Alias"), (ean, "Retailer EAN")]:
            if code and (retailer, code) in self.retailer_code_map:
                m = self.retailer_code_map[(retailer, code)]
                return m["AMT_Code"], self.official_description(m["AMT_Code"]) or m["AMT_Description"], m["Match_Type"] or label

        # 2) Safe AMT-code fallback. Only maps values that clearly normalize to
        # official AMT codes already present in AMT descriptions / sellable source.
        for raw in [alias, part, source_code]:
            cand = normalize_amt_candidate(raw)
            if cand and normalize_key(cand) in self.global_amt_codes:
                return cand, self.global_amt_codes[normalize_key(cand)], "AMT Self Code"

        # 3) Exact AMT-code extraction from source model text.
        cand = extract_amt_candidate_from_text(source_model)
        if cand and normalize_key(cand) in self.global_amt_codes:
            return cand, self.global_amt_codes[normalize_key(cand)], "AMT Text Code"

        # 4) Global EAN/UPC fallback.
        if ean and ean in self.global_ean_map:
            m = self.global_ean_map[ean]
            return m["AMT_Code"], self.official_description(m["AMT_Code"]) or m["AMT_Description"], m["Match_Type"]

        return "", "", "Unmapped"
