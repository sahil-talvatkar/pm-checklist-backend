"""
main.py
-------
PM Checklist System — FastAPI application entry point.

This file is intentionally thin: it creates the FastAPI app, registers
middleware, and mounts all route modules.  All business logic lives in
dedicated modules:

  config.py           – constants, file paths, source-config persistence
  models.py           – Pydantic request/response models
  excel_utils.py      – workbook opener, sheet-name reader, format detector
  calendar_parser.py  – calendar-format Excel parser + calendar matrix builder
  excel_writer.py     – ACT cell writer + schedule writer + colour map
  task_fetcher.py     – high-level task fetcher (auto-detects format)
  scheduler.py        – PM schedule generator + validator

Route modules (one logical domain per file):
  routes/upload.py    – POST /upload-excel, GET /get-upload-status,
                        GET /get-sheets, POST /select-sheet,
                        GET /get-active-sheet
  routes/tasks.py     – GET /get-todays-pm, GET /get-calendar-data,
                        POST /update-pm
  routes/history.py   – GET /get-history
  routes/schedule.py  – POST /generate-schedule, GET /download-excel
  routes/online.py    – POST /online/upload-credentials,
                        GET  /online/credentials-status,
                        POST /online/connect,
                        GET  /online/worksheets,
                        POST /online/select-worksheet,
                        GET  /online/read,
                        POST /online/write-cell,
                        POST /online/update-pm,
                        DELETE /online/disconnect,
                        GET  /online/status

Run with:
  uvicorn main:app --reload --port 8000
"""

import os
import logging
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

# ── Logging ────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
logger = logging.getLogger(__name__)

# ── App ────────────────────────────────────────────────────────────────────────
app = FastAPI(
    title="PM Checklist System API",
    description=(
        "Preventive Maintenance Checklist System — "
        "Multi-sheet Excel support with calendar format, "
        "auto-scheduling and full audit history."
    ),
    version="8.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ── Route modules ──────────────────────────────────────────────────────────────
from routes.upload   import router as upload_router
from routes.tasks    import router as tasks_router
from routes.history  import router as history_router
from routes.schedule import router as schedule_router
from routes.online   import router as online_router

app.include_router(upload_router)
app.include_router(tasks_router)
app.include_router(history_router)
app.include_router(schedule_router)
app.include_router(online_router)


# ── Root-level /test-connection (backward compat with old frontend calls) ─────
from fastapi import Query as FQuery
from routes.online import test_connection as _online_test_connection

@app.get("/test-connection", tags=["Online Source"])
async def root_test_connection(url: str = FQuery(..., description="Google Sheets share URL to test")):
    """
    Backward-compatible root-level alias for /online/test-connection.
    Tests whether a Google Sheets URL is publicly readable via CSV export.
    No credentials or service account required.
    """
    return await _online_test_connection(url)


# ── Root-level /get-source-config (backward compat with old frontend calls) ───
import json as _json
from config import EXCEL_FILE as _EXCEL_FILE, BASE_DIR as _BASE_DIR, load_source_config as _load_src_cfg

@app.get("/get-source-config", tags=["Online Source"])
async def root_get_source_config():
    """
    Backward-compatible alias.  Returns merged source config:
    - Online config (from online_config.json) if connected
    - Local source config otherwise
    """
    online_cfg_path = os.path.join(_BASE_DIR, "online_config.json")
    if os.path.exists(online_cfg_path):
        try:
            with open(online_cfg_path) as f:
                ocfg = _json.load(f)
            if ocfg.get("connected"):
                return {
                    "source_type":        "google_sheets_live",
                    "url":                ocfg.get("sheet_url"),
                    "sheet_name":         ocfg.get("active_worksheet"),
                    "label":              ocfg.get("label", "Google Sheets"),
                    "set_at":             ocfg.get("connected_at"),
                    "local_file_exists":  os.path.exists(_EXCEL_FILE),
                    "excel_format":       "calendar",
                    "connected":          True,
                    "active_worksheet":   ocfg.get("active_worksheet"),
                    "worksheets":         ocfg.get("worksheets", []),
                    "write_enabled":      bool(ocfg.get("script_url")),
                }
        except Exception:
            pass

    cfg = _load_src_cfg()
    return {
        "source_type":       cfg.get("source_type", "local"),
        "url":               cfg.get("url"),
        "sheet_name":        cfg.get("active_sheet"),
        "label":             cfg.get("label", "Local Excel File"),
        "set_at":            cfg.get("set_at"),
        "local_file_exists": os.path.exists(_EXCEL_FILE),
        "excel_format":      cfg.get("excel_format", "unknown"),
        "connected":         False,
        "active_worksheet":  cfg.get("active_sheet"),
        "worksheets":        [],
        "write_enabled":     False,
    }


# ── Health check ───────────────────────────────────────────────────────────────
from config      import EXCEL_FILE, load_source_config
from excel_utils import get_all_sheet_names

@app.get("/", tags=["Health"])
async def root():
    """API health check — returns file status and active sheet."""
    config = load_source_config()
    sheets = get_all_sheet_names(EXCEL_FILE) if os.path.exists(EXCEL_FILE) else []
    return {
        "message":      "PM Checklist System API v8.0 ✅",
        "local_file":   os.path.exists(EXCEL_FILE),
        "active_sheet": config.get("active_sheet"),
        "total_sheets": len(sheets),
        "excel_format": config.get("excel_format", "unknown"),
        "modules": {
            "config":          "config.py",
            "models":          "models.py",
            "excel_utils":     "excel_utils.py",
            "calendar_parser": "calendar_parser.py",
            "excel_writer":    "excel_writer.py",
            "task_fetcher":    "task_fetcher.py",
            "scheduler":       "scheduler.py",
            "routes": [
                "routes/upload.py",
                "routes/tasks.py",
                "routes/history.py",
                "routes/schedule.py",
            ],
        },
    }
