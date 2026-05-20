from __future__ import annotations

from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Any
import shutil
import uuid

from .io_utils import file_sha256, read_json, write_json, safe_filename, now_iso
from .paths import duplicate_files_dir, duplicates_path, source_files_dir


@dataclass
class DuplicateRecord:
    duplicate_id: str
    original_name: str
    stored_name: str
    reason: str
    existing_file: str
    detected_at: str
    status: str = "Pending"
    note: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @staticmethod
    def from_dict(data: dict[str, Any]) -> "DuplicateRecord":
        return DuplicateRecord(
            duplicate_id=str(data.get("duplicate_id", "")),
            original_name=str(data.get("original_name", "")),
            stored_name=str(data.get("stored_name", "")),
            reason=str(data.get("reason", "")),
            existing_file=str(data.get("existing_file", "")),
            detected_at=str(data.get("detected_at", "")),
            status=str(data.get("status", "Pending")),
            note=str(data.get("note", "")),
        )


def load_duplicates(master_folder: Path, week_id: str) -> list[DuplicateRecord]:
    data = read_json(duplicates_path(master_folder, week_id), [])
    return [DuplicateRecord.from_dict(x) for x in data]


def save_duplicates(master_folder: Path, week_id: str, records: list[DuplicateRecord]) -> None:
    write_json(duplicates_path(master_folder, week_id), [r.to_dict() for r in records])


def _unique_dest(dest_dir: Path, file_name: str) -> Path:
    dest_dir.mkdir(parents=True, exist_ok=True)
    safe = safe_filename(file_name)
    target = dest_dir / safe
    if not target.exists():
        return target
    stem, suffix = target.stem, target.suffix
    i = 2
    while True:
        candidate = dest_dir / f"{stem} ({i}){suffix}"
        if not candidate.exists():
            return candidate
        i += 1


def check_duplicate(master_folder: Path, week_id: str, src: Path) -> tuple[bool, str, str]:
    """Return (is_duplicate, reason, existing_file). Detects same filename or same content hash."""
    src_dir = source_files_dir(master_folder, week_id)
    src_dir.mkdir(parents=True, exist_ok=True)
    safe = safe_filename(src.name)
    # Exact same filename conflict first.
    if (src_dir / safe).exists():
        return True, "same_file_name", safe
    # Same content hash conflict.
    try:
        incoming_hash = file_sha256(src)
        for p in src_dir.iterdir():
            if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}:
                try:
                    if file_sha256(p) == incoming_hash:
                        return True, "same_file_content", p.name
                except Exception:
                    continue
    except Exception:
        pass
    return False, "", ""


def record_duplicate(master_folder: Path, week_id: str, src: Path, reason: str, existing_file: str) -> DuplicateRecord:
    dup_dir = duplicate_files_dir(master_folder, week_id)
    stored_path = _unique_dest(dup_dir, src.name)
    shutil.copy2(src, stored_path)
    rec = DuplicateRecord(
        duplicate_id=str(uuid.uuid4())[:8],
        original_name=src.name,
        stored_name=stored_path.name,
        reason=reason,
        existing_file=existing_file,
        detected_at=now_iso(),
    )
    records = load_duplicates(master_folder, week_id)
    records.append(rec)
    save_duplicates(master_folder, week_id, records)
    return rec


def remove_duplicate(master_folder: Path, week_id: str, duplicate_id: str, delete_stored: bool = True) -> None:
    records = load_duplicates(master_folder, week_id)
    keep: list[DuplicateRecord] = []
    for r in records:
        if r.duplicate_id == duplicate_id:
            if delete_stored:
                p = duplicate_files_dir(master_folder, week_id) / r.stored_name
                if p.exists():
                    p.unlink()
        else:
            keep.append(r)
    save_duplicates(master_folder, week_id, keep)


def duplicate_stored_path(master_folder: Path, week_id: str, duplicate_id: str) -> Path | None:
    for r in load_duplicates(master_folder, week_id):
        if r.duplicate_id == duplicate_id:
            return duplicate_files_dir(master_folder, week_id) / r.stored_name
    return None


def scan_and_park_existing_duplicates(master_folder: Path, week_id: str) -> int:
    """Move extra same-content files already in source_files into duplicate_files and remove manifest rows.

    Keeps the first file for each content hash and parks later duplicates. Returns number parked.
    """
    from .manifest import load_manifest, save_manifest
    src_dir = source_files_dir(master_folder, week_id)
    manifest = load_manifest(master_folder, week_id)
    seen: dict[str, str] = {}
    parked: list[str] = []
    records = load_duplicates(master_folder, week_id)
    for mf in list(manifest.files):
        p = src_dir / mf.file_name
        if not p.exists() or not p.is_file():
            continue
        try:
            h = file_sha256(p)
        except Exception:
            continue
        if h not in seen:
            seen[h] = mf.file_name
            continue
        existing = seen[h]
        dup_dir = duplicate_files_dir(master_folder, week_id)
        stored_path = _unique_dest(dup_dir, p.name)
        shutil.move(str(p), str(stored_path))
        records.append(DuplicateRecord(
            duplicate_id=str(uuid.uuid4())[:8],
            original_name=mf.original_name or mf.file_name,
            stored_name=stored_path.name,
            reason="existing_same_file_content",
            existing_file=existing,
            detected_at=now_iso(),
            status="Pending",
            note="Moved by duplicate scan",
        ))
        parked.append(mf.file_name)
    if parked:
        manifest.files = [f for f in manifest.files if f.file_name not in set(parked)]
        save_manifest(master_folder, manifest)
        save_duplicates(master_folder, week_id, records)
    return len(parked)
