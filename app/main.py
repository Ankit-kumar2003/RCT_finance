from __future__ import annotations

import csv
import datetime as dt
from pathlib import Path
from typing import Any, Optional

from fastapi import FastAPI, File, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from app.generator import generate_document
from app.models import (
    CaseRecord,
    GenerateRequest,
    GenerateResponse,
    MergeNewEntriesRequest,
    NewEntryRequest,
    RestoreWorkbookBackupRequest,
)
from app.reader import ExcelCaseReader, load_config
from app.validator import amount_to_indian_words, format_indian_number, validate_case
from app.workbook_entries import (
    WorkbookEntryError,
    discard_staged_entry,
    get_staged_entry_details,
    list_entry_activity,
    list_new_entries,
    list_workbook_backups,
    merge_new_entries,
    reopen_staged_entry,
    restore_workbook_backup,
    rollback_merged_entry,
    stage_new_entry,
    update_staged_entry,
)

BASE_DIR = Path(__file__).resolve().parent.parent
CONFIG_PATH = BASE_DIR / "config" / "sheets_config.yaml"

app = FastAPI(title="RCT Finance Automation API", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Runtime state (defaults from config, supports switching Excel file without restarting)
_STATE: dict[str, Any] = {
    "excel_path": None,
}


def _get_config() -> dict[str, Any]:
    return load_config(CONFIG_PATH)


def _get_excel_path(cfg: dict[str, Any]) -> Path:
    if _STATE["excel_path"] is not None:
        return Path(_STATE["excel_path"])
    rel = cfg.get("default_excel_path", "Data_Feeding.xlsx_updated.xlsx")
    p = Path(rel)
    return p if p.is_absolute() else (BASE_DIR / p)


def _get_templates_dir(cfg: dict[str, Any]) -> Path:
    p = Path(cfg.get("templates_dir", "templates"))
    return p if p.is_absolute() else (BASE_DIR / p)


def _get_output_dir(cfg: dict[str, Any]) -> Path:
    p = Path(cfg.get("output_dir", "output"))
    return p if p.is_absolute() else (BASE_DIR / p)


@app.get("/api/config")
def get_app_config():
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    templates_dir = _get_templates_dir(cfg)
    templates = sorted(
        [f.name for f in templates_dir.glob("*.docx") if not f.name.startswith("~$")]
    ) if templates_dir.exists() else []
    return {
        "excel_filename": excel_path.name,
        "excel_exists": excel_path.exists(),
        "today_date": dt.date.today().strftime("%d.%m.%Y"),
        "case_prefix": cfg.get("case_prefix", {}),
        "bank_defaults": cfg.get("bank_defaults", {}),
        "default_template": cfg.get("default_template", "payment_order_template.docx"),
        "templates": templates,
    }


@app.get("/api/sheets")
def list_sheets():
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    if not excel_path.exists():
        raise HTTPException(status_code=404, detail=f"Excel file not found: {excel_path.name}")
    reader = ExcelCaseReader(excel_path, cfg)
    return {"sheets": reader.list_sheets()}


@app.get("/api/cases")
def list_cases(
    sheet: Optional[str] = Query(default="Single_App"),
    q: Optional[str] = Query(default=""),
):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    if not excel_path.exists():
        raise HTTPException(status_code=404, detail=f"Excel file not found: {excel_path.name}")
    reader = ExcelCaseReader(excel_path, cfg)
    items = reader.list_cases(sheet_name=sheet)
    if q and q.strip():
        needle = q.strip().lower()
        items = [
            it
            for it in items
            if needle in it.case_no_raw.lower() or needle in it.lead_applicant.lower()
        ]
    return {"total": len(items), "cases": items}


@app.get("/api/case", response_model=CaseRecord)
def get_case(
    case_no: str = Query(..., min_length=1),
    sheet: Optional[str] = Query(default="__ALL__"),
    group_id: Optional[str] = Query(default=None),
):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    if not excel_path.exists():
        raise HTTPException(status_code=404, detail=f"Excel file not found: {excel_path.name}")
    reader = ExcelCaseReader(excel_path, cfg)
    record = reader.get_case(case_no=case_no, sheet_name=sheet, group_id=group_id)
    if not record:
        raise HTTPException(status_code=404, detail=f"Case No. '{case_no}' not found.")
    record.audit_issues = validate_case(record)
    return record


@app.post("/api/validate")
def validate_draft(req: GenerateRequest):
    issues = validate_case(req)
    applicant_previews = []
    for app in req.applicants:
        applicant_previews.append(
            {
                "sr_no": app.sr_no,
                "neft_fmt": format_indian_number(app.neft),
                "neft_words": amount_to_indian_words(app.neft),
                "fdr_fmt": format_indian_number(app.fdr),
                "fdr_words": amount_to_indian_words(app.fdr),
                "total_fmt": format_indian_number(app.total_compensation),
            }
        )
    return {
        "issues": issues,
        "decreed_fmt": format_indian_number(req.decreed_amount),
        "interest_fmt": format_indian_number(req.interest_amount),
        "deposited_fmt": format_indian_number(req.total_deposited),
        "applicants": applicant_previews,
    }


@app.post("/api/generate", response_model=GenerateResponse)
def generate_order(req: GenerateRequest):
    cfg = _get_config()
    templates_dir = _get_templates_dir(cfg)
    output_dir = _get_output_dir(cfg)
    try:
        return generate_document(req, templates_dir=templates_dir, output_dir=output_dir)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.get("/api/download/{filename}")
def download_generated(filename: str):
    cfg = _get_config()
    output_dir = _get_output_dir(cfg).resolve()
    target = (output_dir / filename).resolve()
    if target.parent != output_dir or not target.exists():
        raise HTTPException(status_code=404, detail="Generated file not found.")
    media_type = (
        "application/pdf"
        if target.suffix.lower() == ".pdf"
        else "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    return FileResponse(path=str(target), filename=target.name, media_type=media_type)


@app.get("/api/history")
def generation_history(limit: int = 30):
    cfg = _get_config()
    output_dir = _get_output_dir(cfg)
    log_path = output_dir / "generation_log.csv"
    if not log_path.exists():
        return {"items": []}
    with open(log_path, "r", encoding="utf-8") as f:
        rows = list(csv.DictReader(f))
    rows.reverse()
    return {"items": rows[:limit]}


@app.post("/api/upload-excel")
async def upload_excel(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Please upload a valid .xlsx or .xlsm Excel file.")
    uploads_dir = BASE_DIR / "uploads"
    uploads_dir.mkdir(parents=True, exist_ok=True)
    dest = uploads_dir / Path(file.filename).name
    content = await file.read()
    dest.write_bytes(content)
    _STATE["excel_path"] = str(dest)
    return {"excel_filename": dest.name, "message": f"Switched active workbook to {dest.name}"}


@app.post("/api/reset-excel")
def reset_excel():
    _STATE["excel_path"] = None
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    return {"excel_filename": excel_path.name}


@app.get("/api/new-entries")
def get_new_entries():
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return list_new_entries(excel_path, cfg)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail="The active workbook is unavailable. Close it in Excel and try again.",
        ) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.get("/api/new-entries/{entry_id}/details")
def get_new_entry_details(entry_id: str):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return get_staged_entry_details(excel_path, cfg, entry_id)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail="The active workbook is unavailable. Close it in Excel and try again.",
        ) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.get("/api/new-entries/backups")
def get_entry_backups():
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return {"backups": list_workbook_backups(excel_path)}
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.get("/api/new-entries/activity")
def get_entry_activity(limit: int = 100):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return {"events": list_entry_activity(excel_path, limit)}
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.post("/api/new-entries/backups/restore")
def restore_entry_backup(req: RestoreWorkbookBackupRequest):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return restore_workbook_backup(excel_path, req.filename)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail="Could not restore the active workbook. Close it in Excel and try again.",
        ) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.post("/api/new-entries")
def create_new_entry(req: NewEntryRequest):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return stage_new_entry(excel_path, req, cfg)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail="Could not update the active workbook. Close it in Excel and try again.",
        ) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.put("/api/new-entries/{entry_id}")
def update_new_entry(entry_id: str, req: NewEntryRequest):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return update_staged_entry(excel_path, cfg, entry_id, req)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail="Could not update the active workbook. Close it in Excel and try again.",
        ) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.post("/api/new-entries/{entry_id}/discard")
def discard_new_entry(entry_id: str):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return discard_staged_entry(excel_path, cfg, entry_id)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail="Could not update the active workbook. Close it in Excel and try again.",
        ) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.post("/api/new-entries/{entry_id}/reopen")
def reopen_new_entry(entry_id: str):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return reopen_staged_entry(excel_path, cfg, entry_id)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail="Could not update the active workbook. Close it in Excel and try again.",
        ) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.post("/api/new-entries/{entry_id}/rollback")
def rollback_new_entry(entry_id: str):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return rollback_merged_entry(excel_path, cfg, entry_id)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail="Could not update the active workbook. Close it in Excel and try again.",
        ) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.post("/api/new-entries/merge")
def merge_staged_entries(req: MergeNewEntriesRequest):
    cfg = _get_config()
    excel_path = _get_excel_path(cfg)
    try:
        return merge_new_entries(
            excel_path,
            cfg,
            confirm_existing_cases=req.confirm_existing_cases,
            entry_ids=req.entry_ids,
        )
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail="Could not update the active workbook. Close it in Excel and try again.",
        ) from exc
    except WorkbookEntryError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


# Serve built React frontend when available
FRONTEND_DIST = BASE_DIR / "frontend" / "dist"
if FRONTEND_DIST.exists():
    app.mount("/", StaticFiles(directory=str(FRONTEND_DIST), html=True), name="frontend")
