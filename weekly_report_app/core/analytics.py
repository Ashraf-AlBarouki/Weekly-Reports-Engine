from __future__ import annotations

from pathlib import Path
from typing import Any
import pandas as pd

from .models import MASTER_RAW_COLUMNS
from .paths import master_combined_dir


def master_master_path(master_folder: Path) -> Path:
    return master_combined_dir(master_folder) / "Master_Master_All_Weeks.xlsx"


def load_master_history(master_folder: Path) -> pd.DataFrame:
    path = master_master_path(master_folder)
    if not path.exists():
        return pd.DataFrame(columns=MASTER_RAW_COLUMNS)
    df = pd.read_excel(path, sheet_name="Master_RAW", dtype=object)
    for col in MASTER_RAW_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    for col in ["Sales_Qty", "Stock_Qty", "Year", "Week_Number"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df


def search_items(master_folder: Path, term: str = "", retailer: str = "", city: str = "") -> pd.DataFrame:
    df = load_master_history(master_folder)
    if df.empty:
        return df
    work = df.copy()
    if term:
        t = term.lower().strip()
        mask = (
            work["AMT_Code"].astype(str).str.lower().str.contains(t, na=False)
            | work["AMT_Description"].astype(str).str.lower().str.contains(t, na=False)
            | work["Category"].astype(str).str.lower().str.contains(t, na=False)
        )
        work = work[mask]
    if retailer:
        work = work[work["Retailer"].astype(str).str.lower() == retailer.lower()]
    if city:
        work = work[work["City"].astype(str).str.lower() == city.lower()]
    group_cols = ["AMT_Code", "AMT_Description", "Category", "Sub_Cat_1"]
    out = work.groupby(group_cols, dropna=False, as_index=False).agg(
        Sales_Qty=("Sales_Qty", "sum"),
        Stock_Qty=("Stock_Qty", "sum"),
        Retailers=("Retailer", lambda s: ", ".join(sorted(set(str(x) for x in s if str(x).strip()))[:8])),
        Cities=("City", lambda s: ", ".join(sorted(set(str(x) for x in s if str(x).strip()))[:8])),
        Weeks=("Week_Number", "nunique"),
    )
    out["Stock_to_Sales_Ratio"] = out.apply(lambda r: round(float(r["Stock_Qty"]) / float(r["Sales_Qty"]), 2) if float(r["Sales_Qty"] or 0) else None, axis=1)
    return out.sort_values("Sales_Qty", ascending=False, kind="stable")


def _streaks_for_group(g: pd.DataFrame) -> list[dict[str, Any]]:
    rows = []
    g = g.sort_values(["Year", "Week_Number"], kind="stable")
    active = None
    for _, r in g.iterrows():
        out_of_stock = float(r.get("Stock_Qty", 0) or 0) <= 0
        if out_of_stock:
            if active is None:
                active = {
                    "Start_Year": int(r.get("Year", 0) or 0),
                    "Start_Week_Number": int(r.get("Week_Number", 0) or 0),
                    "Start_Week": r.get("Week", ""),
                    "Weeks_Out_Of_Stock": 0,
                    "Sales_During_Stockout": 0.0,
                }
            active["Weeks_Out_Of_Stock"] += 1
            active["Sales_During_Stockout"] += float(r.get("Sales_Qty", 0) or 0)
            active["End_Year"] = int(r.get("Year", 0) or 0)
            active["End_Week_Number"] = int(r.get("Week_Number", 0) or 0)
            active["End_Week"] = r.get("Week", "")
        else:
            if active is not None:
                rows.append(active)
                active = None
    if active is not None:
        rows.append(active)
    return rows


def stockout_analysis(master_folder: Path, term: str = "") -> pd.DataFrame:
    df = load_master_history(master_folder)
    if df.empty:
        return pd.DataFrame()
    if term:
        t = term.lower().strip()
        df = df[df["AMT_Code"].astype(str).str.lower().str.contains(t, na=False) | df["AMT_Description"].astype(str).str.lower().str.contains(t, na=False)]
    if df.empty:
        return pd.DataFrame()
    # Weekly stock per retailer/item. Stores are summed to understand retailer-level stock risk.
    weekly = df.groupby(["Year", "Week_Number", "Week", "Retailer", "AMT_Code", "AMT_Description"], dropna=False, as_index=False).agg(
        Sales_Qty=("Sales_Qty", "sum"),
        Stock_Qty=("Stock_Qty", "sum"),
    )
    records = []
    for (retailer, code, desc), g in weekly.groupby(["Retailer", "AMT_Code", "AMT_Description"], dropna=False):
        for st in _streaks_for_group(g):
            records.append({
                "Retailer": retailer,
                "AMT_Code": code,
                "AMT_Description": desc,
                **st,
                "Approx_Months": round(float(st["Weeks_Out_Of_Stock"]) / 4.345, 1),
            })
    out = pd.DataFrame(records)
    if out.empty:
        return out
    return out.sort_values(["Weeks_Out_Of_Stock", "Sales_During_Stockout"], ascending=[False, False], kind="stable")


def retailer_performance(master_folder: Path) -> pd.DataFrame:
    df = load_master_history(master_folder)
    if df.empty:
        return pd.DataFrame()
    out = df.groupby(["Retailer"], dropna=False, as_index=False).agg(
        Sales_Qty=("Sales_Qty", "sum"),
        Stock_Qty=("Stock_Qty", "sum"),
        Active_Weeks=("Week_Number", "nunique"),
        Unique_SKUs=("AMT_Code", "nunique"),
        Cities=("City", "nunique"),
        Stores=("Store_Code", "nunique"),
    )
    out["Avg_Weekly_Sales"] = out.apply(lambda r: round(float(r["Sales_Qty"]) / float(r["Active_Weeks"] or 1), 1), axis=1)
    out["Stock_to_Sales_Ratio"] = out.apply(lambda r: round(float(r["Stock_Qty"]) / float(r["Sales_Qty"]), 2) if float(r["Sales_Qty"] or 0) else None, axis=1)
    return out.sort_values("Sales_Qty", ascending=False, kind="stable")


def export_history_insights(master_folder: Path, out_path: Path | None = None) -> Path:
    out_path = out_path or (master_combined_dir(master_folder) / "History_Insights.xlsx")
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        search_items(master_folder).head(5000).to_excel(writer, sheet_name="Item_Search_Summary", index=False)
        stockout_analysis(master_folder).head(5000).to_excel(writer, sheet_name="Stockout_Streaks", index=False)
        retailer_performance(master_folder).to_excel(writer, sheet_name="Retailer_Performance", index=False)
    return out_path
