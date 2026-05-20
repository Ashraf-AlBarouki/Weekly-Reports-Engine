from __future__ import annotations

import os
from pathlib import Path
from tempfile import NamedTemporaryFile

from fastapi import FastAPI, UploadFile, File, Form, HTTPException

from weekly_report_app.core.manifest import create_week, create_year_week_folders, sync_week_folder_files, list_weeks, load_manifest, add_file_to_week_checked, update_manifest_file, ensure_config_files
from weekly_report_app.core.models import RETAILERS, REPORT_TYPES
from weekly_report_app.core.processor import process_week, process_all_weeks, build_master_all_weeks
from weekly_report_app.core.warnings import warnings_all_weeks, warnings_for_week
from weekly_report_app.core.validation import validate_week_manifest
from weekly_report_app.core.tagging import guess_file_tag
from weekly_report_app.core.cache import clear_cache
from weekly_report_app.core.duplicates import load_duplicates, remove_duplicate
from weekly_report_app.core.code_map_manager import (
    search_code_map, add_mapping, update_mapping, delete_mapping,
    replace_code_map_from_file, code_map_summary
)

app = FastAPI(title="AMT Weekly Retailer Report Processor API")


def root() -> Path:
    p = os.environ.get("REPORT_MASTER_FOLDER") or os.getcwd()
    r = Path(p).resolve()
    ensure_config_files(r)
    return r


@app.get("/health")
def health():
    return {"status": "ok", "master_folder": str(root())}


@app.get("/retailers")
def retailers():
    return {"retailers": RETAILERS, "report_types": REPORT_TYPES}


@app.get("/weeks")
def weeks():
    return {"weeks": list_weeks(root())}


@app.post("/weeks")
def create_week_endpoint(year: int = Form(...), week_number: int = Form(...)):
    m = create_week(root(), year, week_number)
    return m.to_dict()


@app.post("/years/{year}/create-week-folders")
def create_year_folders_endpoint(year: int, weeks: int = 54):
    return create_year_week_folders(root(), year, weeks)


@app.post("/weeks/{week_id}/sync-folder")
def sync_week_folder_endpoint(week_id: str, auto_tag: bool = True):
    return sync_week_folder_files(root(), week_id, auto_tag=auto_tag)


@app.get("/weeks/{week_id}/manifest")
def get_manifest(week_id: str):
    return load_manifest(root(), week_id).to_dict()


@app.post("/weeks/{week_id}/files/auto")
async def upload_file_auto_tag(week_id: str, enabled: bool = Form(True), file: UploadFile = File(...)):
    suffix = Path(file.filename or "report.xlsx").suffix or ".xlsx"
    with NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(await file.read())
        tmp_path = Path(tmp.name)
    try:
        # Preserve the original file name for better filename-based auto detection.
        named_tmp = tmp_path.with_name(file.filename or tmp_path.name)
        try:
            tmp_path.rename(named_tmp)
            tmp_path = named_tmp
        except Exception:
            pass
        retailer, report_type, note = guess_file_tag(tmp_path)
        status, obj = add_file_to_week_checked(root(), week_id, tmp_path, retailer, report_type, enabled)
        out = obj.to_dict()
        out["status"] = status
        out["auto_detect_note"] = note
        return out
    finally:
        try:
            tmp_path.unlink()
        except Exception:
            pass


@app.post("/weeks/{week_id}/files")
async def upload_file(week_id: str, retailer: str = Form(...), report_type: str = Form(...), enabled: bool = Form(True), file: UploadFile = File(...)):
    if retailer not in RETAILERS:
        raise HTTPException(status_code=400, detail="Invalid retailer")
    if report_type not in REPORT_TYPES:
        raise HTTPException(status_code=400, detail="Invalid report type")
    suffix = Path(file.filename or "report.xlsx").suffix or ".xlsx"
    with NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(await file.read())
        tmp_path = Path(tmp.name)
    try:
        status, obj = add_file_to_week_checked(root(), week_id, tmp_path, retailer, report_type, enabled)
        out = obj.to_dict()
        out["status"] = status
        return out
    finally:
        try:
            tmp_path.unlink()
        except Exception:
            pass


@app.post("/weeks/{week_id}/files/{file_name}/tag")
def tag_file(week_id: str, file_name: str, retailer: str = Form(...), report_type: str = Form(...), enabled: bool = Form(True)):
    update_manifest_file(root(), week_id, file_name, retailer, report_type, enabled)
    return {"ok": True}


@app.get("/weeks/{week_id}/validate")
def validate_week_endpoint(week_id: str):
    sync_week_folder_files(root(), week_id, auto_tag=True)
    return validate_week_manifest(root(), week_id)


@app.post("/weeks/{week_id}/process")
def process_week_endpoint(week_id: str):
    sync_week_folder_files(root(), week_id, auto_tag=True)
    result = process_week(root(), week_id)
    return {
        "week_id": result.week_id,
        "output_path": str(result.output_path),
        "master_rows": result.master_rows,
        "mapping_issue_rows": result.mapping_issue_rows,
        "warnings": result.warnings,
        "parser_errors": result.parser_errors,
    }


@app.post("/process-all")
def process_all_endpoint():
    results = process_all_weeks(root())
    return {"results": [r.__dict__ | {"output_path": str(r.output_path)} for r in results]}


@app.post("/build-master")
def build_master_endpoint():
    out = build_master_all_weeks(root())
    return {"output_path": str(out)}


@app.get("/warnings")
def warnings_all():
    return {"warnings": warnings_all_weeks(root())}


@app.get("/weeks/{week_id}/warnings")
def warnings_week(week_id: str):
    return {"warnings": warnings_for_week(root(), week_id)}




@app.get("/weeks/{week_id}/duplicates")
def list_duplicates_endpoint(week_id: str):
    return {"duplicates": [r.to_dict() for r in load_duplicates(root(), week_id)]}


@app.delete("/weeks/{week_id}/duplicates/{duplicate_id}")
def delete_duplicate_endpoint(week_id: str, duplicate_id: str):
    remove_duplicate(root(), week_id, duplicate_id, delete_stored=True)
    return {"ok": True}


@app.post("/cache/clear")
def clear_cache_endpoint():
    count = clear_cache(root())
    return {"ok": True, "deleted_files": count}


@app.get("/code-map")
def code_map(query: str = "", retailer: str = "", limit: int = 1000):
    return {"summary": code_map_summary(root()), "rows": search_code_map(root(), query=query, retailer=retailer, limit=limit)}


@app.post("/code-map")
def add_code_map_row(
    retailer: str = Form(...),
    retailer_code: str = Form(...),
    amt_code: str = Form(...),
    amt_description: str = Form(""),
    retailer_description: str = Form(""),
    match_type: str = Form("Retailer SKU"),
):
    row = add_mapping(root(), {
        "Retailer": retailer,
        "Retailer_Code": retailer_code,
        "AMT_Code": amt_code,
        "AMT_Description": amt_description,
        "Retailer_Description": retailer_description,
        "Match_Type": match_type,
    })
    return row


@app.put("/code-map/{row_id}")
def update_code_map_row(
    row_id: int,
    retailer: str = Form(...),
    retailer_code: str = Form(...),
    amt_code: str = Form(...),
    amt_description: str = Form(""),
    retailer_description: str = Form(""),
    match_type: str = Form("Retailer SKU"),
):
    row = update_mapping(root(), row_id, {
        "Retailer": retailer,
        "Retailer_Code": retailer_code,
        "AMT_Code": amt_code,
        "AMT_Description": amt_description,
        "Retailer_Description": retailer_description,
        "Match_Type": match_type,
    })
    return row


@app.delete("/code-map/{row_id}")
def delete_code_map_row(row_id: int):
    delete_mapping(root(), row_id)
    return {"ok": True}


@app.post("/code-map/import")
async def import_code_map(file: UploadFile = File(...)):
    suffix = Path(file.filename or "Code_Map.xlsx").suffix or ".xlsx"
    with NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(await file.read())
        tmp_path = Path(tmp.name)
    try:
        target = replace_code_map_from_file(root(), tmp_path)
        return {"ok": True, "path": str(target), "summary": code_map_summary(root())}
    finally:
        try:
            tmp_path.unlink()
        except Exception:
            pass
