from __future__ import annotations

from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

from .manifest import load_manifest, load_expected_reports
from .parsers import PARSER_REGISTRY


def validate_week_manifest(master_folder: Path, week_id: str) -> dict[str, list[str]]:
    """Return blocking errors and non-blocking warnings for the selected week."""
    manifest = load_manifest(master_folder, week_id)
    errors: list[str] = []
    warnings: list[str] = []

    enabled_files = [f for f in manifest.files if f.enabled]
    if not enabled_files:
        errors.append("No enabled report files are tagged for this week.")

    for f in manifest.files:
        label = f.file_name
        if not f.enabled:
            warnings.append(f"Disabled file: {label}")
            continue
        if not f.retailer:
            errors.append(f"Untagged retailer: {label}")
        if not f.report_type:
            errors.append(f"Untagged report type: {label}")
        if f.retailer and f.report_type and (f.retailer, f.report_type) not in PARSER_REGISTRY:
            errors.append(f"Unsupported tag: {label} is tagged as {f.retailer} / {f.report_type}, but no parser exists.")

    # Duplicate tag combinations are usually accidental. GS/Amazon/Virgin Combined are single combined reports.
    counts = Counter((f.retailer, f.report_type) for f in enabled_files if f.retailer and f.report_type)
    by_key = defaultdict(list)
    for f in enabled_files:
        if f.retailer and f.report_type:
            by_key[(f.retailer, f.report_type)].append(f.file_name)
    for key, count in counts.items():
        if count > 1:
            files = ", ".join(by_key[key])
            errors.append(f"Duplicate enabled tag {key[0]} / {key[1]} appears {count} times: {files}. Disable or retag the extra file before processing.")

    expected = load_expected_reports(master_folder).get("required_reports", {})
    present = {(f.retailer, f.report_type) for f in enabled_files if f.retailer and f.report_type}
    for retailer, report_types in expected.items():
        for report_type in report_types:
            if (retailer, report_type) not in present:
                warnings.append(f"Missing expected report: {retailer} / {report_type}")

    return {"errors": errors, "warnings": warnings}
