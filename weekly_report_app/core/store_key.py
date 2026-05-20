from __future__ import annotations

import re
import shutil
from pathlib import Path
from typing import Any

import pandas as pd

from .io_utils import clean_text, normalize_key
from .paths import master_map_dir

OUTLET_KEY_COLUMNS = ["Account", "AC Outlet naming", "Outlet name", "City", "Tier"]

# Hard business-safe aliases for common UAE malls/warehouse labels seen in retailer reports.
# These are used only when OutletKey.xlsx does not already provide a stronger match.
KNOWN_STORE_ALIASES: dict[str, tuple[str, str]] = {
    # Dubai
    "MOE": ("Mall of the Emirates", "Dubai"),
    "MALLOFEMIRATES": ("Mall of the Emirates", "Dubai"),
    "MALLOFTHEEMIRATES": ("Mall of the Emirates", "Dubai"),
    "DUBAIMALL": ("Dubai Mall", "Dubai"),
    "THEDUBAIMALL": ("Dubai Mall", "Dubai"),
    "DM": ("Dubai Mall", "Dubai"),
    "DMLG": ("Dubai Mall", "Dubai"),
    "DMSF": ("Dubai Mall", "Dubai"),
    "DCC": ("Deira City Centre", "Dubai"),
    "DEIRACITYCENTRE": ("Deira City Centre", "Dubai"),
    "DEIRACITYCENTER": ("Deira City Centre", "Dubai"),
    "MCC": ("Mirdif City Centre", "Dubai"),
    "MIRDIFCITYCENTRE": ("Mirdif City Centre", "Dubai"),
    "MIRDIFFCITYCENTRE": ("Mirdif City Centre", "Dubai"),
    "MIRDIFCITYCENTER": ("Mirdif City Centre", "Dubai"),
    "IBN": ("Ibn Battuta Mall", "Dubai"),
    "IBNBATTUTA": ("Ibn Battuta Mall", "Dubai"),
    "IBNBATUTTA": ("Ibn Battuta Mall", "Dubai"),
    "BURJUMANCENTER": ("Burjuman Center", "Dubai"),
    "BURJUMANCENTRE": ("Burjuman Center", "Dubai"),
    "NAKHEELMALL": ("Nakheel Mall", "Dubai"),
    "DUBAIHILLS": ("Dubai Hills Mall", "Dubai"),
    "DUBAIHILLSMALL": ("Dubai Hills Mall", "Dubai"),
    "DUBAIMARINA": ("Dubai Marina", "Dubai"),
    "GARHOUD": ("Garhoud", "Dubai"),
    "SPRING": ("Spring Mall", "Dubai"),
    "TIMESSQUARECENTRE": ("Times Square Centre", "Dubai"),
    "TIMESSQUARECENTER": ("Times Square Centre", "Dubai"),
    "BURDUBAI": ("Bur Dubai", "Dubai"),
    "MANKHOOL": ("Mankhool", "Dubai"),
    "JEBELALI": ("Jebel Ali", "Dubai"),
    "JABALALI": ("Jebel Ali", "Dubai"),
    "JAFZA": ("Jebel Ali Free Zone", "Dubai"),
    "WAREHOUSEJEBELALI": ("Jebel Ali Warehouse", "Dubai"),
    "ERETAILJEBELALIWAREHOUSE": ("E-Retail Jebel Ali Warehouse", "Online"),
    # Abu Dhabi
    "ABUDHABIMALL": ("Abu Dhabi Mall", "Abu Dhabi"),
    "AUHMALL": ("Abu Dhabi Mall", "Abu Dhabi"),
    "ALWAHDA": ("Al Wahda Mall", "Abu Dhabi"),
    "ALWAHDAMALL": ("Al Wahda Mall", "Abu Dhabi"),
    "DALMA": ("Dalma Mall", "Abu Dhabi"),
    "DALMAMALL": ("Dalma Mall", "Abu Dhabi"),
    "YAS": ("Yas Mall", "Abu Dhabi"),
    "YASMALL": ("Yas Mall", "Abu Dhabi"),
    "GALLERIA": ("The Galleria Al Maryah Island", "Abu Dhabi"),
    "GALLERIAALMARYAHISLAND": ("The Galleria Al Maryah Island", "Abu Dhabi"),
    "ALMARYAH": ("The Galleria Al Maryah Island", "Abu Dhabi"),
    "ALMARIYAH": ("The Galleria Al Maryah Island", "Abu Dhabi"),
    "MYM": ("The Galleria Al Maryah Island", "Abu Dhabi"),
    "ALMARIYAHMALL": ("The Galleria Al Maryah Island", "Abu Dhabi"),
    "KHALIDIYA": ("Khalidiya Mall", "Abu Dhabi"),
    "KHALIDIYAMALL": ("Khalidiya Mall", "Abu Dhabi"),
    "MUSHRIF": ("Mushrif Mall", "Abu Dhabi"),
    "MUSHRIFMALL": ("Mushrif Mall", "Abu Dhabi"),
    "REEM": ("Reem Mall", "Abu Dhabi"),
    "REEMMALL": ("Reem Mall", "Abu Dhabi"),
    "HAMDAN": ("Hamdan", "Abu Dhabi"),
    "HMD": ("Hamdan", "Abu Dhabi"),
    "BAWABAT": ("Bawabat Al Sharq Mall", "Abu Dhabi"),
    "BAWABATALSHARQ": ("Bawabat Al Sharq Mall", "Abu Dhabi"),
    # Other emirates
    "SHARJAHCITYCENTRE": ("Sharjah City Centre", "Sharjah"),
    "SHARJAHCITYCENTER": ("Sharjah City Centre", "Sharjah"),
    "SCC": ("Sharjah City Centre", "Sharjah"),
    "ZAHIA": ("Al Zahia City Centre", "Sharjah"),
    "ZCC": ("Al Zahia City Centre", "Sharjah"),
    "ALZAHIACITYCENTRE": ("Al Zahia City Centre", "Sharjah"),
    "MEGAMALL": ("Mega Mall", "Sharjah"),
    "SAHARA": ("Sahara Centre", "Sharjah"),
    "SAHARACENTRE": ("Sahara Centre", "Sharjah"),
    "SAHARACENTER": ("Sahara Centre", "Sharjah"),
    "ALAINMALL": ("Al Ain Mall", "Al Ain"),
    "ALJIMI": ("Al Jimi Mall", "Al Ain"),
    "JIMI": ("Al Jimi Mall", "Al Ain"),
    "BAWADIMALL": ("Bawadi Mall", "Al Ain"),
    "AJMANCITYCENTRE": ("Ajman City Centre", "Ajman"),
    "AJMANCITYCENTER": ("Ajman City Centre", "Ajman"),
    "ALHAMRA": ("Al Hamra Mall", "RAK"),
    "ALHAMRAMALL": ("Al Hamra Mall", "RAK"),
    "MANARMALL": ("Manar Mall", "RAK"),
    "ALMANARMALL": ("Al Manar Mall", "RAK"),
    "NAEEMMALL": ("Al Naeem Mall", "RAK"),
    "RAKSHOWROOM": ("RAK Showroom", "RAK"),
    "FUJAIRAHCITYCENTRE": ("Fujairah City Centre", "Fujairah"),
    "FUJAIRAHCITYCENTER": ("Fujairah City Centre", "Fujairah"),
    # Online / non-store
    "ONLINE": ("Online", "Online"),
    "ECOM": ("Online", "Online"),
    "ECOMMERCE": ("Online", "Online"),
    "OMNICHANNEL": ("Online", "Online"),
    "GS ECOM": ("Online", "Online"),
    "FBAAMZ": ("Online", "Online"),
    "AMAZON": ("Online", "Online"),
    "NOON": ("Online", "Online"),
}


def template_outlet_key_path() -> Path:
    return Path(__file__).resolve().parents[2] / "templates" / "OutletKey.xlsx"


def outlet_key_path(master_folder: Path) -> Path:
    return master_map_dir(master_folder) / "OutletKey.xlsx"


def ensure_outlet_key(master_folder: Path) -> Path | None:
    master_map_dir(master_folder).mkdir(parents=True, exist_ok=True)
    target = outlet_key_path(master_folder)
    if target.exists():
        return target
    template = template_outlet_key_path()
    if template.exists():
        shutil.copy2(template, target)
        return target
    return None


def _normalize_outlet_key(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    rename: dict[Any, str] = {}
    for c in df.columns:
        k = normalize_key(c).replace(" ", "_")
        if k in {"ACCOUNT", "RETAILER", "RETAILER_NAME"}:
            rename[c] = "Account"
        elif k in {"AC_OUTLET_NAMING", "AC_OUTLET", "STORE_CODE", "LOCATION_CODE", "SITE", "WHSE", "WHS"}:
            rename[c] = "AC Outlet naming"
        elif k in {"OUTLET_NAME", "STORE_NAME", "LOCATION", "LOCATION_NAME", "SITE_NAME", "MALL_NAME"}:
            rename[c] = "Outlet name"
        elif k == "CITY":
            rename[c] = "City"
        elif k == "TIER":
            rename[c] = "Tier"
    if rename:
        df = df.rename(columns=rename)
    for c in OUTLET_KEY_COLUMNS:
        if c not in df.columns:
            df[c] = ""
    df = df[OUTLET_KEY_COLUMNS].copy()
    for c in OUTLET_KEY_COLUMNS:
        df[c] = df[c].map(clean_text)
    df = df[(df["Account"].str.strip() != "") & ((df["AC Outlet naming"].str.strip() != "") | (df["Outlet name"].str.strip() != ""))]
    return df.drop_duplicates().reset_index(drop=True)


def load_outlet_key(master_folder: Path) -> pd.DataFrame:
    path = ensure_outlet_key(master_folder)
    if not path or not path.exists():
        return pd.DataFrame(columns=OUTLET_KEY_COLUMNS)
    try:
        xls = pd.ExcelFile(path)
        sheet = "Outlet Key" if "Outlet Key" in xls.sheet_names else xls.sheet_names[0]
        return _normalize_outlet_key(pd.read_excel(path, sheet_name=sheet, dtype=object))
    except Exception:
        return pd.DataFrame(columns=OUTLET_KEY_COLUMNS)


def city_from_text(value: Any) -> str:
    t = clean_text(value).lower()
    if not t:
        return ""
    # Order matters: check specific terms before generic words.
    rules = [
        ("Online", ["online", "ecom", "e-com", "e retail", "e-retail", "omni channel", "seller flex", "fba", "amazon", "noon", "virtual"]),
        ("Abu Dhabi", ["abu dhabi", "abudhabi", "auh", "wahda", "dalma", "yas", "khalidiya", "maryah", "mariyah", "galleria", "mushrif", "reem", "hamdan", "bawabat", "al sharq"]),
        ("Dubai", ["dubai", "dxb", "moe", "mall of emirates", "mall of the emirates", "deira", "mirdif", "mirdiff", "merdiff", "mcc", "dubai mall", "dmc", "dhs", "jumeirah", "marina", "nakheel", "ibn", "burjuman", "ghurair", "hills", "garhoud", "festival", "mankhool", "bur dubai", "jebel ali", "jabal ali", "jafza", "warehouse", "times square", "palm"]),
        ("Sharjah", ["sharjah", "shj", "zahia", "sahara", "scc", "mega mall", "union co-op"]),
        ("Al Ain", ["al ain", "jimi", "bawadi"]),
        ("Ajman", ["ajman"]),
        ("RAK", ["rak", "ras al khaimah", "hamra", "naeem", "manar"]),
        ("Fujairah", ["fujairah"]),
    ]
    for city, keys in rules:
        if any(k in t for k in keys):
            return city
    return ""


def _simple_key(v: Any) -> str:
    s = normalize_key(v)
    # Remove report-specific boilerplate and retailer prefixes.
    s = re.sub(r"\bJRET\b", "", s)
    s = re.sub(r"\bTHE\b", "", s)
    s = re.sub(r"\bRETAIL\b", "", s)
    s = re.sub(r"\bSTORE\b", "", s)
    s = re.sub(r"\bSR\b", "", s)
    s = s.replace("CITYCENTER", "CITYCENTRE")
    s = s.replace("MIRDIFF", "MIRDIF")
    return re.sub(r"[^A-Z0-9]+", "", s)


def _candidate_keys(v: Any) -> set[str]:
    raw = clean_text(v)
    if not raw:
        return set()
    vals = {raw}
    # Split common combined labels like 'JRET-Galleria, AL Maryah Islan' and '106-Dubai Mall'.
    if "-" in raw:
        vals.add(raw.split("-", 1)[0])
        vals.add(raw.split("-", 1)[1])
    if "," in raw:
        vals.add(raw.split(",", 1)[0])
    vals.add(raw.replace("Centre", "Center"))
    vals.add(raw.replace("Center", "Centre"))
    return {k for val in vals for k in [_simple_key(val)] if k}


class StoreResolver:
    def __init__(self, outlet_df: pd.DataFrame | None = None, manual_map: dict[str, Any] | None = None):
        self.manual_map = manual_map or {}
        self.index: dict[tuple[str, str], dict[str, str]] = {}
        if outlet_df is not None and not outlet_df.empty:
            for row in outlet_df.to_dict("records"):
                account = normalize_key(row.get("Account"))
                city = clean_text(row.get("City"))
                name = clean_text(row.get("Outlet name"))
                ac = clean_text(row.get("AC Outlet naming"))
                tier = clean_text(row.get("Tier"))
                payload = {"Store_Name": name or ac, "City": city or city_from_text(name or ac), "Tier": tier}
                for key_val in {ac, name}:
                    for k in _candidate_keys(key_val):
                        if account and k:
                            self.index[(account, k)] = payload
                            # Also allow lookup without account for exact store names/codes.
                            self.index[("", k)] = payload

    def _known_alias(self, value: Any) -> dict[str, str] | None:
        for k in _candidate_keys(value):
            if k in KNOWN_STORE_ALIASES:
                name, city = KNOWN_STORE_ALIASES[k]
                return {"Store_Name": name, "City": city, "Tier": ""}
        # Partial matching for truncated store labels such as Galleria / Al Maryah.
        for k in _candidate_keys(value):
            if "GALLERIA" in k or "ALMARYAH" in k or "ALMARIYAH" in k:
                return {"Store_Name": "The Galleria Al Maryah Island", "City": "Abu Dhabi", "Tier": ""}
        text_city = city_from_text(value)
        if text_city:
            return {"Store_Name": clean_text(value), "City": text_city, "Tier": ""}
        return None

    def resolve(self, retailer: Any, store_code: Any = "", store_name: Any = "") -> dict[str, str]:
        ret = normalize_key(retailer)
        code = clean_text(store_code)
        name = clean_text(store_name)
        manual_ret = self.manual_map.get(clean_text(retailer), {}) if isinstance(self.manual_map, dict) else {}
        if isinstance(manual_ret, dict):
            for key in [code, name]:
                if key and key in manual_ret:
                    v = manual_ret[key]
                    if isinstance(v, dict):
                        return {"Store_Name": clean_text(v.get("Store_Name") or v.get("Outlet name") or v.get("name") or name or code), "City": clean_text(v.get("City") or city_from_text(name or code)), "Tier": clean_text(v.get("Tier", ""))}
                    return {"Store_Name": clean_text(v) or name or code, "City": city_from_text(v or name or code), "Tier": ""}
        # Try exact and normalized matches by account first, then global.
        for key in [code, name]:
            for k in _candidate_keys(key):
                for lookup_ret in [ret, ""]:
                    if (lookup_ret, k) in self.index:
                        found = self.index[(lookup_ret, k)]
                        return {"Store_Name": found.get("Store_Name", "") or name or code, "City": found.get("City", "") or city_from_text(name or code), "Tier": found.get("Tier", "")}
                alias = self._known_alias(k)
                if alias:
                    return alias
        # Final fallback using both text fields together.
        alias = self._known_alias(f"{code} {name}")
        if alias:
            if alias["Store_Name"] == clean_text(f"{code} {name}"):
                alias["Store_Name"] = name or code
            return alias
        return {"Store_Name": name or code, "City": city_from_text(name or code), "Tier": ""}


def build_store_resolver(master_folder: Path, manual_map: dict[str, Any] | None = None) -> StoreResolver:
    return StoreResolver(load_outlet_key(master_folder), manual_map=manual_map)
