from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd

from .manifest import load_expected_reports, load_manifest, list_weeks
from .validation import validate_week_manifest
from .paths import source_files_dir, weekly_output_path


def warnings_for_week(master_folder: Path, week_id: str, mapping_issues_count: int | None = None, parser_errors: list[str] | None = None) -> list[str]:
    warnings: list[str] = []
    expected = load_expected_reports(master_folder).get("required_reports", {})
    manifest = load_manifest(master_folder, week_id)
    present = {(f.retailer, f.report_type) for f in manifest.files if f.enabled and f.retailer and f.report_type}
    for retailer, required_types in expected.items():
        for rt in required_types:
            if (retailer, rt) not in present:
                warnings.append(f"{week_id}: missing {retailer} {rt}")
    for f in manifest.files:
        if not f.retailer or not f.report_type:
            warnings.append(f"{week_id}: untagged file {f.file_name}")
        if not f.enabled:
            warnings.append(f"{week_id}: disabled file {f.file_name}")
    out = weekly_output_path(master_folder, week_id)
    src_dir = source_files_dir(master_folder, week_id)
    if out.exists() and src_dir.exists():
        out_mtime = out.stat().st_mtime
        for p in src_dir.glob("*"):
            if p.is_file() and p.stat().st_mtime > out_mtime:
                warnings.append(f"{week_id}: output is stale because {p.name} changed after output generation")
                break
    if mapping_issues_count is not None and mapping_issues_count:
        warnings.append(f"{week_id}: {mapping_issues_count} mapping issues")
    for err in parser_errors or []:
        warnings.append(f"{week_id}: parser error - {err}")
    return warnings


def warnings_all_weeks(master_folder: Path) -> list[str]:
    out: list[str] = []
    for week_id in list_weeks(master_folder):
        validation = validate_week_manifest(master_folder, week_id)
        for e in validation.get("errors", []):
            out.append(f"{week_id}: ERROR - {e}")
        # Keep missing-report warnings from the original warning function; avoid duplicating all validation warnings.
        out.extend(warnings_for_week(master_folder, week_id))
    return out
