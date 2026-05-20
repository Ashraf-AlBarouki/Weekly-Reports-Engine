from __future__ import annotations

import os
import subprocess
from pathlib import Path

MASTER_MAP_DIR = "00_Master_Code_Map"
# Raw team-upload folders shared on OneDrive.
WEEKLY_DIR = "01_Weekly_Report_Folders"
# Generated weekly master workbooks are kept in one folder across years.
MASTER_WEEKLY_DIR = "02_Master_Weekly_Reports"
# Master-of-master output that appends all generated weekly masters.
MASTER_COMBINED_DIR = "03_Master_Master"

# Hidden application data. This keeps week folders clean: no manifest.json,
# no duplicate folders, no cache folders inside the visible weekly folders.
APP_DATA_DIR = ".amt_app"
METADATA_DIR = "metadata"
DUPLICATES_DIR = "duplicate_uploads"
CACHE_SUBDIR = "cache"
CONFIG_DIR = "config"


def _hide_on_windows(path: Path) -> None:
    """Best-effort hide for Windows Explorer. No-op on other OSes."""
    try:
        if os.name == "nt" and path.exists():
            subprocess.run(["attrib", "+h", str(path)], check=False, capture_output=True)
    except Exception:
        pass


def master_map_dir(master_folder: Path) -> Path:
    return master_folder / MASTER_MAP_DIR


def weekly_root(master_folder: Path) -> Path:
    return master_folder / WEEKLY_DIR


def master_weekly_dir(master_folder: Path) -> Path:
    return master_folder / MASTER_WEEKLY_DIR


def master_combined_dir(master_folder: Path) -> Path:
    return master_folder / MASTER_COMBINED_DIR


def app_data_dir(master_folder: Path) -> Path:
    return master_folder / APP_DATA_DIR


def metadata_dir(master_folder: Path) -> Path:
    return app_data_dir(master_folder) / METADATA_DIR


def config_dir(master_folder: Path) -> Path:
    return app_data_dir(master_folder) / CONFIG_DIR


def duplicates_root(master_folder: Path) -> Path:
    return app_data_dir(master_folder) / DUPLICATES_DIR


def week_dir(master_folder: Path, week_id: str) -> Path:
    return weekly_root(master_folder) / week_id


def source_files_dir(master_folder: Path, week_id: str) -> Path:
    # Team uploads raw report files directly into the week folder.
    return week_dir(master_folder, week_id)


def duplicate_files_dir(master_folder: Path, week_id: str) -> Path:
    # Hidden duplicate parking area; never inside the visible week folder.
    return duplicates_root(master_folder) / week_id


def duplicates_path(master_folder: Path, week_id: str) -> Path:
    return metadata_dir(master_folder) / f"{week_id}__duplicates.json"


def manifest_path(master_folder: Path, week_id: str) -> Path:
    return metadata_dir(master_folder) / f"{week_id}__manifest.json"


def weekly_output_path(master_folder: Path, week_id: str) -> Path:
    from .dates import week_output_id
    return master_weekly_dir(master_folder) / f"{week_output_id(week_id)}.xlsx"


def cache_dir(master_folder: Path) -> Path:
    return app_data_dir(master_folder) / CACHE_SUBDIR


def ensure_base_dirs(master_folder: Path) -> None:
    master_map_dir(master_folder).mkdir(parents=True, exist_ok=True)
    weekly_root(master_folder).mkdir(parents=True, exist_ok=True)
    master_weekly_dir(master_folder).mkdir(parents=True, exist_ok=True)
    master_combined_dir(master_folder).mkdir(parents=True, exist_ok=True)

    app_data_dir(master_folder).mkdir(parents=True, exist_ok=True)
    metadata_dir(master_folder).mkdir(parents=True, exist_ok=True)
    config_dir(master_folder).mkdir(parents=True, exist_ok=True)
    duplicates_root(master_folder).mkdir(parents=True, exist_ok=True)
    cache_dir(master_folder).mkdir(parents=True, exist_ok=True)
    _hide_on_windows(app_data_dir(master_folder))
