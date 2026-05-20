from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .models import RETAILERS, REPORT_TYPES
from .parsers import PARSER_REGISTRY

RETAILER_KEYWORDS: list[tuple[str, str]] = [
    ("SDG", r"\b(sdg|sharaf|sharaf\s*dg)\b"),
    ("Virgin", r"\b(virgin|sns|report[_\s-]*by[_\s-]*store)\b"),
    ("Amazon", r"\b(amazon|asin)\b"),
    ("Xcity", r"\b(xcity|x\s*city)\b"),
    ("GS", r"\b(gs|grand\s*stores?|grand)\b"),
    ("Emax", r"\b(emax|e\s*max)\b"),
    ("Ecity", r"\b(ecity|e\s*city)\b"),
    ("Eros", r"\b(eros)\b"),
    ("NS", r"\b(ns|national\s*stores?)\b"),
    ("Noon", r"\b(noon)\b"),
    ("Jumbo", r"\b(jumbo)\b"),
    ("NMC", r"\b(nmc)\b"),
    ("AAB", r"\b(aab)\b"),
]


def _norm(text: Any) -> str:
    return re.sub(r"\s+", " ", str(text or "").strip()).lower()


def _file_text(path: Path, max_rows: int = 10, max_cols: int = 45) -> tuple[list[str], str]:
    """Return sheet names and a compact searchable text sample from workbook headers."""
    if path.suffix.lower() not in {".xlsx", ".xlsm", ".xls"}:
        return [], ""
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return [], ""
    sheet_names = list(wb.sheetnames)
    chunks: list[str] = []
    try:
        for ws in wb.worksheets[:8]:
            chunks.append(ws.title)
            for row in ws.iter_rows(min_row=1, max_row=max_rows, max_col=max_cols, values_only=True):
                vals = [str(v) for v in row if v is not None]
                if vals:
                    chunks.append(" | ".join(vals))
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return sheet_names, _norm("\n".join(chunks))


def guess_file_tag(path: Path) -> tuple[str, str, str]:
    """Guess (retailer, report_type, confidence_note). Empty strings mean user review required."""
    name_text = _norm(path.stem.replace("_", " ").replace("-", " "))
    sheets, sample_text = _file_text(path)
    search = f"{name_text}\n{sample_text}"

    retailer = ""
    for r, pat in RETAILER_KEYWORDS:
        if re.search(pat, search, flags=re.I):
            retailer = r
            break

    report_type = ""
    # Strong content signatures first.
    sheet_l = " ".join(s.lower() for s in sheets)
    if retailer == "Virgin" or ("salesquantity" in sample_text and "qty on hand" in sample_text):
        retailer = retailer or "Virgin"
        report_type = "Combined"
    elif retailer == "GS" and "sales" in sheet_l and "stocks" in sheet_l:
        report_type = "Combined"
    elif retailer == "Amazon" and (("soh" in sheet_l and "sell" in sheet_l) or ("asin" in sample_text and "sellable on hand" in sample_text and "shipped units" in sample_text)):
        report_type = "Combined"
    elif "sellable on hand" in sample_text or "free stock" in sample_text or "atp physical" in sample_text or "stock in hand" in sample_text or "wms saleable stock" in sample_text or re.search(r"\bstock(s)?\b", name_text):
        report_type = "Stock"
    elif "sales quantity" in sample_text or "order quantity" in sample_text or "net qty" in sample_text or "qty sold" in sample_text or "shipped units" in sample_text or re.search(r"\bsales?\b", name_text):
        report_type = "Sale"

    # Filename fallbacks can override weak/blank content guesses.
    if re.search(r"\bstock(s)?\b", name_text):
        report_type = "Stock"
    elif re.search(r"\bsales?\b", name_text):
        report_type = "Sale"
    elif report_type == "":
        report_type = "Combined" if retailer in {"Virgin", "Xcity", "GS"} else ""

    if retailer and report_type and (retailer, report_type) in PARSER_REGISTRY:
        return retailer, report_type, "Auto-detected"
    if retailer == "Amazon" and report_type == "Combined":
        return retailer, report_type, "Auto-detected"
    if retailer and report_type:
        return retailer, report_type, "Needs review: no parser for this combination"
    if retailer:
        return retailer, "", "Needs review: report type unknown"
    if report_type:
        return "", report_type, "Needs review: retailer unknown"
    return "", "", "Needs review: could not auto-detect"


def supported_tag(retailer: str, report_type: str) -> bool:
    return (retailer, report_type) in PARSER_REGISTRY
