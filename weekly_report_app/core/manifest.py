from __future__ import annotations

from pathlib import Path
from typing import Any

from .dates import make_week_id, parse_week_id, week_output_id
from .io_utils import read_json, write_json, copy_into_folder, now_iso, safe_filename
from .models import ManifestFile, WeekManifest
from .paths import ensure_base_dirs, manifest_path, source_files_dir, week_dir, weekly_root, duplicate_files_dir, config_dir
from .code_map_manager import ensure_code_map
from .store_key import ensure_outlet_key
from .item_category import ensure_item_category

DEFAULT_EXPECTED_REPORTS = {
    "required_reports": {
        "SDG": ["Sale", "Stock"],
        "Virgin": ["Combined"],
        "Amazon": ["Sale", "Stock"],
        "Xcity": ["Combined"],
        "GS": ["Combined"],
        "Emax": ["Sale", "Stock"],
        "Ecity": ["Sale", "Stock"],
        "Eros": ["Sale", "Stock"],
        "NS": ["Sale", "Stock"],
        "Noon": ["Sale", "Stock"],
        "Jumbo": ["Sale", "Stock"],
        "NMC": ["Sale", "Stock"],
        "AAB": ["Sale", "Stock"],
    }
}

DEFAULT_STORE_MAP = {
    "Virgin": {
        "402": "",
        "404": "",
        "406": "",
    }
}


def expected_reports_path(master_folder: Path) -> Path:
    return config_dir(master_folder) / "expected_reports.json"


def store_map_path(master_folder: Path) -> Path:
    return config_dir(master_folder) / "store_map.json"


def ensure_config_files(master_folder: Path) -> None:
    ensure_base_dirs(master_folder)
    ensure_code_map(master_folder)
    ensure_outlet_key(master_folder)
    ensure_item_category(master_folder)
    p = expected_reports_path(master_folder)
    if not p.exists():
        write_json(p, DEFAULT_EXPECTED_REPORTS)
    sp = store_map_path(master_folder)
    if not sp.exists():
        write_json(sp, DEFAULT_STORE_MAP)


def load_expected_reports(master_folder: Path) -> dict[str, Any]:
    ensure_config_files(master_folder)
    return read_json(expected_reports_path(master_folder), DEFAULT_EXPECTED_REPORTS)


def load_store_map(master_folder: Path) -> dict[str, Any]:
    ensure_config_files(master_folder)
    return read_json(store_map_path(master_folder), DEFAULT_STORE_MAP)


def create_week(master_folder: Path, year: int, week_number: int) -> WeekManifest:
    """Create/open one raw report folder for a week.

    Folder name uses the new architecture: YYYY-WXX-Reports. The function is
    idempotent, so clicking it again will never create duplicate folders.
    """
    ensure_config_files(master_folder)
    week_id = make_week_id(year, week_number, reports_suffix=True)
    week_dir(master_folder, week_id).mkdir(parents=True, exist_ok=True)
    duplicate_files_dir(master_folder, week_id).mkdir(parents=True, exist_ok=True)
    p = manifest_path(master_folder, week_id)
    if p.exists():
        return load_manifest(master_folder, week_id)
    manifest = WeekManifest(week_id=week_id, year=int(year), week_number=int(week_number), files=[])
    save_manifest(master_folder, manifest)
    return manifest


def create_year_week_folders(master_folder: Path, year: int, weeks: int = 54) -> dict[str, int]:
    """Create all week report folders for a year once. Safe to rerun.

    Returns counts: {created, existing}.
    """
    ensure_config_files(master_folder)
    created = 0
    existing = 0
    for week_number in range(1, int(weeks) + 1):
        week_id = make_week_id(year, week_number, reports_suffix=True)
        folder = week_dir(master_folder, week_id)
        already = folder.exists()
        folder.mkdir(parents=True, exist_ok=True)
        duplicate_files_dir(master_folder, week_id).mkdir(parents=True, exist_ok=True)
        if not manifest_path(master_folder, week_id).exists():
            save_manifest(master_folder, WeekManifest(week_id=week_id, year=int(year), week_number=int(week_number), files=[]))
        if already:
            existing += 1
        else:
            created += 1
    return {"created": created, "existing": existing}


def list_weeks(master_folder: Path) -> list[str]:
    root = weekly_root(master_folder)
    if not root.exists():
        return []
    weeks: list[str] = []
    for p in sorted(root.iterdir()):
        if p.is_dir():
            try:
                parse_week_id(p.name)
                weeks.append(p.name)
            except Exception:
                continue
    return weeks


def load_manifest(master_folder: Path, week_id: str) -> WeekManifest:
    p = manifest_path(master_folder, week_id)
    if not p.exists():
        year, week_number = parse_week_id(week_id)
        return create_week(master_folder, year, week_number)
    return WeekManifest.from_dict(read_json(p, {}))


def save_manifest(master_folder: Path, manifest: WeekManifest) -> None:
    write_json(manifest_path(master_folder, manifest.week_id), manifest.to_dict())



def _is_report_file(path: Path) -> bool:
    return (
        path.is_file()
        and path.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}
        and not path.name.startswith("~$")
        and not path.name.startswith(".")
    )


def sync_week_folder_files(master_folder: Path, week_id: str, auto_tag: bool = True) -> dict[str, int]:
    """Add files that the team dropped directly into the week folder to manifest.

    This does not copy files; it records them. Duplicate content/name handling is
    handled by scan_and_park_existing_duplicates from the Duplicate Uploads tab.
    """
    from .tagging import guess_file_tag
    manifest = load_manifest(master_folder, week_id)
    src_dir = source_files_dir(master_folder, week_id)
    src_dir.mkdir(parents=True, exist_ok=True)
    known = {f.file_name for f in manifest.files}
    added = 0
    for p in sorted(src_dir.iterdir()):
        if not _is_report_file(p):
            continue
        if p.name in known:
            continue
        retailer = ""
        report_type = ""
        note = "Synced from week folder"
        if auto_tag:
            try:
                retailer, report_type, note = guess_file_tag(p)
            except Exception as exc:
                note = f"Synced; auto-tag failed: {exc}"
        manifest.files.append(ManifestFile(
            file_name=p.name,
            retailer=retailer or "",
            report_type=report_type or "",
            enabled=True,
            original_name=p.name,
            added_at=now_iso(),
            notes=note,
        ))
        known.add(p.name)
        added += 1
    # Remove manifest rows where file was manually deleted from folder.
    existing = {p.name for p in src_dir.iterdir() if _is_report_file(p)}
    before = len(manifest.files)
    manifest.files = [f for f in manifest.files if f.file_name in existing]
    removed = before - len(manifest.files)
    save_manifest(master_folder, manifest)
    return {"added": added, "removed_missing": removed}

def add_file_to_week(master_folder: Path, week_id: str, src: Path, retailer: str, report_type: str, enabled: bool = True) -> ManifestFile:
    manifest = load_manifest(master_folder, week_id)
    dest = copy_into_folder(src, source_files_dir(master_folder, week_id))
    mf = ManifestFile(
        file_name=dest.name,
        retailer=retailer,
        report_type=report_type,
        enabled=enabled,
        original_name=src.name,
        added_at=now_iso(),
    )
    manifest.files.append(mf)
    save_manifest(master_folder, manifest)
    return mf


def update_manifest_file(master_folder: Path, week_id: str, file_name: str, retailer: str, report_type: str, enabled: bool) -> None:
    manifest = load_manifest(master_folder, week_id)
    for f in manifest.files:
        if f.file_name == file_name:
            f.retailer = retailer
            f.report_type = report_type
            f.enabled = enabled
            break
    save_manifest(master_folder, manifest)


def remove_manifest_file(master_folder: Path, week_id: str, file_name: str, delete_source: bool = False) -> None:
    manifest = load_manifest(master_folder, week_id)
    manifest.files = [f for f in manifest.files if f.file_name != file_name]
    save_manifest(master_folder, manifest)
    if delete_source:
        p = source_files_dir(master_folder, week_id) / file_name
        if p.exists():
            p.unlink()



def add_file_to_week_checked(master_folder: Path, week_id: str, src: Path, retailer: str, report_type: str, enabled: bool = True):
    """Add a file unless it conflicts by same name/content.

    Returns a tuple: ("added", ManifestFile) or ("duplicate", DuplicateRecord).
    """
    from .duplicates import check_duplicate, record_duplicate
    is_dup, reason, existing = check_duplicate(master_folder, week_id, src)
    if is_dup:
        return "duplicate", record_duplicate(master_folder, week_id, src, reason, existing)
    return "added", add_file_to_week(master_folder, week_id, src, retailer, report_type, enabled)


def add_duplicate_as_renamed_file(master_folder: Path, week_id: str, duplicate_id: str, new_file_name: str, retailer: str, report_type: str, enabled: bool = True):
    """Move a pending duplicate into source_files using a user-supplied unique file name."""
    from shutil import copy2
    from .duplicates import duplicate_stored_path, remove_duplicate
    src = duplicate_stored_path(master_folder, week_id, duplicate_id)
    if src is None or not src.exists():
        raise FileNotFoundError("Duplicate source file was not found.")
    target_name = safe_filename(new_file_name or src.name)
    if not Path(target_name).suffix:
        target_name += src.suffix
    dest = source_files_dir(master_folder, week_id) / target_name
    if dest.exists():
        raise FileExistsError(f"A source file already exists with this name: {target_name}")
    source_files_dir(master_folder, week_id).mkdir(parents=True, exist_ok=True)
    copy2(src, dest)
    manifest = load_manifest(master_folder, week_id)
    mf = ManifestFile(
        file_name=dest.name,
        retailer=retailer,
        report_type=report_type,
        enabled=enabled,
        original_name=src.name,
        added_at=now_iso(),
        notes=f"Added from duplicate {duplicate_id}",
    )
    manifest.files.append(mf)
    save_manifest(master_folder, manifest)
    remove_duplicate(master_folder, week_id, duplicate_id, delete_stored=True)
    return mf


def replace_existing_with_duplicate(master_folder: Path, week_id: str, duplicate_id: str, retailer: str = "", report_type: str = "", enabled: bool = True):
    """Replace the existing conflicting source file with the pending duplicate and update its manifest tag."""
    from shutil import copy2
    from .duplicates import duplicate_stored_path, load_duplicates, remove_duplicate
    records = load_duplicates(master_folder, week_id)
    rec = next((r for r in records if r.duplicate_id == duplicate_id), None)
    if rec is None:
        raise FileNotFoundError("Duplicate record was not found.")
    src = duplicate_stored_path(master_folder, week_id, duplicate_id)
    if src is None or not src.exists():
        raise FileNotFoundError("Duplicate source file was not found.")
    dest = source_files_dir(master_folder, week_id) / rec.existing_file
    if not dest.exists():
        raise FileNotFoundError(f"Existing file no longer exists: {rec.existing_file}")
    copy2(src, dest)
    manifest = load_manifest(master_folder, week_id)
    for f in manifest.files:
        if f.file_name == rec.existing_file:
            if retailer:
                f.retailer = retailer
            if report_type:
                f.report_type = report_type
            f.enabled = enabled
            f.notes = f"Replaced from duplicate {duplicate_id}"
            break
    save_manifest(master_folder, manifest)
    remove_duplicate(master_folder, week_id, duplicate_id, delete_stored=True)
    return rec.existing_file
