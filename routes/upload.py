"""
routes/upload.py
----------------
Endpoints related to uploading and managing the Excel source file.

  POST /upload-excel       – upload a new Excel file
  GET  /get-upload-status  – current file / source status
  GET  /get-sheets         – list all sheet names in the uploaded file
  POST /select-sheet       – change the active sheet
  GET  /get-active-sheet   – return active-sheet info
"""

import io
import os
import shutil
import logging

from fastapi           import APIRouter, HTTPException, UploadFile, File
from typing            import List

from config       import EXCEL_FILE, EXCEL_BACKUP, load_source_config, save_source_config
from excel_utils  import get_all_sheet_names, get_active_sheet, detect_excel_format
from task_fetcher import get_tasks_smart
from models       import SelectSheetRequest

logger = logging.getLogger(__name__)
router = APIRouter()


# ── POST /upload-excel ─────────────────────────────────────────────────────────
@router.post("/upload-excel")
async def upload_excel(file: UploadFile = File(...)):
    """
    Upload an Excel file.

    The file is read completely into a BytesIO buffer first so that openpyxl
    never sees a .tmp extension — this prevents the classic 422 error.
    Only after all validation passes is the file written to disk as .xlsx.
    """
    filename = file.filename or ""
    ext      = os.path.splitext(filename)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise HTTPException(
            status_code=400,
            detail="Only .xlsx or .xls files are supported.",
        )

    # ── Read entire upload into memory (no temp file) ─────────────────────────
    try:
        raw_bytes = await file.read()
        file_buf  = io.BytesIO(raw_bytes)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to read uploaded file: {e}")

    logger.info(f"Upload received: '{filename}' ({len(raw_bytes):,} bytes)")

    # ── List all sheets from the in-memory buffer ─────────────────────────────
    sheets = get_all_sheet_names(file_buf)
    if not sheets:
        raise HTTPException(
            status_code=422,
            detail=(
                "Could not read any sheets from the uploaded file. "
                "Make sure it is a valid .xlsx or .xls file."
            ),
        )

    logger.info(f"Sheets found: {sheets}")

    # ── Detect format for each sheet (still in memory) ───────────────────────
    sheet_info: List[dict] = []
    for s in sheets:
        file_buf.seek(0)
        fmt = detect_excel_format(file_buf, s)
        sheet_info.append({"name": s, "format": fmt, "is_active": False})

    default_sheet              = sheets[0]
    sheet_info[0]["is_active"] = True
    default_fmt                = sheet_info[0]["format"]

    # ── Write to disk ONLY after validation ───────────────────────────────────
    if os.path.exists(EXCEL_FILE):
        shutil.copy2(EXCEL_FILE, EXCEL_BACKUP)
        logger.info("Previous file backed up.")

    with open(EXCEL_FILE, "wb") as out:
        out.write(raw_bytes)
    logger.info(f"File written to disk: {EXCEL_FILE}")

    # ── Persist config ────────────────────────────────────────────────────────
    config                     = load_source_config()
    config["source_type"]      = "local"
    config["label"]            = f"Local: {filename}"
    config["active_sheet"]     = default_sheet
    config["available_sheets"] = sheets
    config["excel_format"]     = default_fmt
    save_source_config(config)

    # ── Quick stats for the default sheet ────────────────────────────────────
    today_count = overdue_count = total_equip = 0
    try:
        result        = get_tasks_smart(EXCEL_FILE, default_sheet)
        today_count   = len([t for t in result["tasks"] if t.get("Status") == "Pending"])
        overdue_count = len([t for t in result["tasks"] if t.get("Status") == "Overdue"])
        if result.get("calendar_data"):
            total_equip = len(result["calendar_data"].get("equipment_list", []))
    except Exception as e:
        logger.warning(f"Post-upload stats failed: {e}")

    logger.info(
        f"Upload OK: '{filename}' | sheets={sheets} | "
        f"default='{default_sheet}' | format={default_fmt}"
    )

    return {
        "message":         f"✅ File '{filename}' uploaded successfully.",
        "filename":        filename,
        "sheets":          sheet_info,
        "total_sheets":    len(sheets),
        "active_sheet":    default_sheet,
        "excel_format":    default_fmt,
        "today_tasks":     today_count,
        "overdue_tasks":   overdue_count,
        "total_equipment": total_equip,
    }


# ── GET /get-upload-status ────────────────────────────────────────────────────
@router.get("/get-upload-status")
async def get_upload_status():
    """Return current file / source metadata — checks online config first."""
    import json as _j
    from datetime import datetime

    # Check if Google Sheets is connected — if so, report that as the source
    online_cfg_path = os.path.join(os.path.dirname(EXCEL_FILE), "online_config.json")
    if os.path.exists(online_cfg_path):
        try:
            with open(online_cfg_path) as _f:
                ocfg = _j.load(_f)
            if ocfg.get("connected") and ocfg.get("spreadsheet_id"):
                worksheets = ocfg.get("worksheets", [])
                active_ws  = ocfg.get("active_worksheet", "Sheet1")
                return {
                    "uploaded":         True,
                    "source_type":      "google_sheets_live",
                    "label":            ocfg.get("label", "Google Sheets"),
                    "url":              ocfg.get("sheet_url"),
                    "excel_format":     "calendar",
                    "active_sheet":     active_ws,
                    "available_sheets": [w["title"] for w in worksheets],
                    "total_sheets":     max(len(worksheets), 1),
                    "total_rows":       0,   # live fetch — not cached
                    "today_tasks":      0,
                    "message":          (
                        f"Connected to Google Sheets — worksheet '{active_ws}'. "
                        f"{len(worksheets)} worksheet(s) available."
                    ),
                    "write_enabled":    bool(ocfg.get("script_url")),
                    "connected_at":     ocfg.get("connected_at"),
                }
        except Exception:
            pass  # fall through to local check

    config       = load_source_config()
    local_exists = os.path.exists(EXCEL_FILE)
    sheets       = get_all_sheet_names(EXCEL_FILE) if local_exists else []
    active       = get_active_sheet(config, sheets)

    base = {
        "uploaded":         local_exists,
        "source_type":      config.get("source_type", "local"),
        "label":            config.get("label", "Local Excel File"),
        "url":              config.get("url"),
        "excel_format":     config.get("excel_format", "unknown"),
        "active_sheet":     active,
        "available_sheets": sheets,
        "total_sheets":     len(sheets),
        "total_rows":       0,
        "today_tasks":      0,
    }

    if not local_exists:
        base["message"] = "No Excel file uploaded yet."
        return base

    try:
        result = get_tasks_smart(EXCEL_FILE, active)
        base.update({
            "uploaded":        True,
            "message":         result["message"],
            "total_rows":      len(result["tasks"]),
            "today_tasks":     len([t for t in result["tasks"] if t.get("Status") == "Pending"]),
            "overdue_tasks":   len([t for t in result["tasks"] if t.get("Status") == "Overdue"]),
            "excel_format":    result["format"],
            "file_size_bytes": os.path.getsize(EXCEL_FILE),
            "last_modified":   datetime.fromtimestamp(
                os.path.getmtime(EXCEL_FILE)
            ).isoformat(),
        })
        if result.get("calendar_data"):
            base["total_equipment"] = len(
                result["calendar_data"].get("equipment_list", [])
            )
    except Exception as e:
        base["message"] = f"File loaded but error reading: {e}"

    return base


# ── GET /get-sheets ───────────────────────────────────────────────────────────
@router.get("/get-sheets")
async def get_sheets():
    """Return all sheet names — checks online Google Sheets config first."""
    import json as _json
    from datetime import datetime as _dt

    # ── Check online config first ──────────────────────────────────────────
    online_cfg_path = os.path.join(os.path.dirname(EXCEL_FILE), "online_config.json")
    if os.path.exists(online_cfg_path):
        try:
            with open(online_cfg_path) as _f:
                ocfg = _json.load(_f)
            if ocfg.get("connected") and ocfg.get("spreadsheet_id"):
                worksheets  = ocfg.get("worksheets", [])
                active_ws   = ocfg.get("active_worksheet", "Sheet1")
                # If no worksheets listed yet, return at least the active one
                if not worksheets:
                    worksheets = [{"title": active_ws, "gid": "0", "index": 0}]
                sheet_info = [
                    {
                        "name":      w.get("title", f"Sheet{i+1}"),
                        "format":    "calendar",
                        "is_active": w.get("title") == active_ws,
                        "gid":       w.get("gid", str(i)),
                    }
                    for i, w in enumerate(worksheets)
                ]
                return {
                    "sheets":       sheet_info,
                    "total":        len(sheet_info),
                    "active_sheet": active_ws,
                    "source_type":  "google_sheets_live",
                    "label":        ocfg.get("label", "Google Sheets"),
                }
        except Exception as _e:
            logger.warning(f"Could not read online_config.json in /get-sheets: {_e}")

    # ── Fall back to local Excel ───────────────────────────────────────────
    if not os.path.exists(EXCEL_FILE):
        raise HTTPException(status_code=404, detail={
            "error":   "no_file",
            "message": "No Excel file uploaded yet.",
        })

    sheets = get_all_sheet_names(EXCEL_FILE)
    if not sheets:
        raise HTTPException(status_code=422, detail="Could not read sheet names.")

    config = load_source_config()
    active = get_active_sheet(config, sheets)

    sheet_info = [
        {
            "name":      s,
            "format":    detect_excel_format(EXCEL_FILE, s),
            "is_active": s == active,
        }
        for s in sheets
    ]

    return {"sheets": sheet_info, "total": len(sheets), "active_sheet": active}


# ── POST /select-sheet ────────────────────────────────────────────────────────
@router.post("/select-sheet")
async def select_sheet(request: SelectSheetRequest):
    """Switch the active sheet used for all reads and writes."""
    if not os.path.exists(EXCEL_FILE):
        raise HTTPException(status_code=404, detail="No Excel file found.")

    sheets = get_all_sheet_names(EXCEL_FILE)
    if request.sheet_name not in sheets:
        raise HTTPException(
            status_code=404,
            detail=f"Sheet '{request.sheet_name}' not found. Available: {sheets}",
        )

    fmt    = detect_excel_format(EXCEL_FILE, request.sheet_name)
    config = load_source_config()
    config["active_sheet"]     = request.sheet_name
    config["available_sheets"] = sheets
    config["excel_format"]     = fmt
    save_source_config(config)

    result        = get_tasks_smart(EXCEL_FILE, request.sheet_name)
    today_count   = len([t for t in result["tasks"] if t.get("Status") == "Pending"])
    overdue_count = len([t for t in result["tasks"] if t.get("Status") == "Overdue"])

    logger.info(f"Active sheet → '{request.sheet_name}' (format={fmt})")
    return {
        "message":       f"✅ Sheet '{request.sheet_name}' selected.",
        "sheet_name":    request.sheet_name,
        "excel_format":  fmt,
        "today_tasks":   today_count,
        "overdue_tasks": overdue_count,
        "total_tasks":   len(result["tasks"]),
        "has_data":      result["has_data"],
    }


# ── GET /get-active-sheet ─────────────────────────────────────────────────────
@router.get("/get-active-sheet")
async def get_active_sheet_info():
    """Return the currently selected sheet and all available sheets — online-aware."""
    import json as _json

    # Check online config first
    online_cfg_path = os.path.join(os.path.dirname(EXCEL_FILE), "online_config.json")
    if os.path.exists(online_cfg_path):
        try:
            with open(online_cfg_path) as _f:
                ocfg = _json.load(_f)
            if ocfg.get("connected") and ocfg.get("spreadsheet_id"):
                worksheets = ocfg.get("worksheets", [])
                active_ws  = ocfg.get("active_worksheet", "Sheet1")
                all_titles = [w.get("title", f"Sheet{i+1}") for i, w in enumerate(worksheets)]
                if not all_titles:
                    all_titles = [active_ws]
                return {
                    "active_sheet":     active_ws,
                    "available_sheets": all_titles,
                    "excel_format":     "calendar",
                    "file_exists":      True,
                    "source_type":      "google_sheets_live",
                    "label":            ocfg.get("label", "Google Sheets"),
                }
        except Exception as _e:
            logger.warning(f"Could not read online_config.json in /get-active-sheet: {_e}")

    config = load_source_config()
    sheets = get_all_sheet_names(EXCEL_FILE) if os.path.exists(EXCEL_FILE) else []
    active = get_active_sheet(config, sheets)
    return {
        "active_sheet":     active,
        "available_sheets": sheets,
        "excel_format":     config.get("excel_format", "unknown"),
        "file_exists":      os.path.exists(EXCEL_FILE),
        "source_type":      config.get("source_type", "local"),
    }
