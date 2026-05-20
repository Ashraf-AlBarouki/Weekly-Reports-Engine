from __future__ import annotations

import hashlib
import json
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any


def read_json(path: Path, default: Any) -> Any:
    if not path.exists():
        return default
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)


def file_sha256(path: Path, chunk_size: int = 1024 * 1024) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        while True:
            chunk = f.read(chunk_size)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def safe_filename(name: str) -> str:
    base = re.sub(r"[^A-Za-z0-9._ -]+", "_", name).strip()
    return base or "file.xlsx"


def copy_into_folder(src: Path, dest_dir: Path) -> Path:
    dest_dir.mkdir(parents=True, exist_ok=True)
    target = dest_dir / safe_filename(src.name)
    if target.exists():
        stem, suffix = target.stem, target.suffix
        i = 2
        while True:
            candidate = dest_dir / f"{stem} ({i}){suffix}"
            if not candidate.exists():
                target = candidate
                break
            i += 1
    shutil.copy2(src, target)
    return target


def now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")


def normalize_code(value: Any) -> str:
    if value is None:
        return ""
    try:
        if isinstance(value, float) and value.is_integer():
            value = int(value)
    except Exception:
        pass
    text = str(value).strip()
    if text.lower() in {"nan", "none", "nat", "null"}:
        return ""
    if text.endswith(".0") and text[:-2].replace(".", "", 1).isdigit():
        text = text[:-2]
    text = re.sub(r"\s+", " ", text)
    return text


def normalize_key(value: Any) -> str:
    return normalize_code(value).upper()


def clean_text(value: Any) -> str:
    text = normalize_code(value)
    return re.sub(r"\s+", " ", text).strip()
