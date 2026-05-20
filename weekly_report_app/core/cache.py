from __future__ import annotations

import pickle
import shutil
from pathlib import Path

import pandas as pd

from .io_utils import file_sha256, normalize_key
from .paths import cache_dir

# Bump this whenever parser/output logic changes so old cache is automatically ignored.
PROCESSOR_VERSION = "manifest-gui-v4-store-details-dedupe"


def cache_key(file_path: Path, retailer: str, report_type: str) -> str:
    digest = file_sha256(file_path)
    tag = f"{PROCESSOR_VERSION}|{normalize_key(retailer)}|{normalize_key(report_type)}|{digest}"
    import hashlib
    return hashlib.sha256(tag.encode("utf-8")).hexdigest()


def cache_path(master_folder: Path, key: str) -> Path:
    return cache_dir(master_folder) / f"{key}.pkl"


def load_cached(master_folder: Path, key: str) -> pd.DataFrame | None:
    p = cache_path(master_folder, key)
    if not p.exists():
        return None
    try:
        with p.open("rb") as f:
            obj = pickle.load(f)
        if isinstance(obj, pd.DataFrame):
            return obj
    except Exception:
        return None
    return None


def save_cached(master_folder: Path, key: str, df: pd.DataFrame) -> None:
    p = cache_path(master_folder, key)
    p.parent.mkdir(parents=True, exist_ok=True)
    with p.open("wb") as f:
        pickle.dump(df, f)


def clear_cache(master_folder: Path) -> int:
    """Delete all cached parsed file outputs. Returns number of files removed."""
    cdir = cache_dir(master_folder)
    count = 0
    if cdir.exists():
        for p in cdir.glob("**/*"):
            if p.is_file():
                count += 1
        shutil.rmtree(cdir, ignore_errors=True)
    cdir.mkdir(parents=True, exist_ok=True)
    return count
