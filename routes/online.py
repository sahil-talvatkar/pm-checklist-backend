"""
routes/online.py
----------------
Online Google Sheets source — zero service-account approach.

HOW IT WORKS
────────────
READ  : Public Google Sheets → CSV export URL (no auth, no credentials needed).
        Works for any sheet shared as "Anyone with the link can view".

WRITE : Google Apps Script Web App deployed from the same sheet.
        The user deploys a tiny Apps Script (code provided in the UI),
        copies the Web App URL, and pastes it here.
        Every PM completion POST is forwarded to that Apps Script URL
        which writes the value directly into the sheet.

ENDPOINTS
─────────
POST /online/set-config          – save sheet URL + (optional) script URL
GET  /online/get-config          – return saved config
GET  /online/test-connection     – test reading the sheet via CSV export
POST /online/select-worksheet    – choose which worksheet (tab) by name/index
GET  /online/read                – fetch + parse calendar data live from sheet
POST /online/update-pm           – forward ACT update to Apps Script Web App
DELETE /online/disconnect        – clear online config, revert to local
GET  /online/status              – combined status (read + write capability)
"""

import io
import json
import logging
import re
import urllib.parse
from datetime import date, datetime
from typing import Any, Dict, List, Optional

import requests
from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

from config import BASE_DIR, load_source_config, save_source_config
from calendar_parser import parse_calendar_from_rows, build_calendar_matrix
import os

logger = logging.getLogger(__name__)
router = APIRouter(prefix="/online", tags=["Online Source"])

ONLINE_CONFIG_PATH = os.path.join(BASE_DIR, "online_config.json")

# ══════════════════════════════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _load_cfg() -> Dict[str, Any]:
    if os.path.exists(ONLINE_CONFIG_PATH):
        try:
            with open(ONLINE_CONFIG_PATH, "r") as f:
                return json.load(f)
        except Exception:
            pass
    return {
        "connected": False,
        "sheet_url": None,
        "spreadsheet_id": None,
        "csv_export_url": None,
        "script_url": None,
        "active_worksheet": None,
        "active_worksheet_gid": "0",
        "worksheets": [],
        "spreadsheet_title": None,
        "label": None,
        "connected_at": None,
    }


def _save_cfg(cfg: Dict[str, Any]) -> None:
    cfg["updated_at"] = datetime.now().isoformat()
    with open(ONLINE_CONFIG_PATH, "w") as f:
        json.dump(cfg, f, indent=2)


def _extract_spreadsheet_id(url: str) -> Optional[str]:
    """Extract Google Sheets spreadsheet ID from any share URL."""
    patterns = [
        r"/spreadsheets/d/([a-zA-Z0-9_-]{20,})",
        r"id=([a-zA-Z0-9_-]{20,})",
    ]
    for pat in patterns:
        m = re.search(pat, url)
        if m:
            return m.group(1)
    return None


def _make_csv_url(spreadsheet_id: str, gid: str = "0") -> str:
    """Build a CSV export URL for a public Google Sheet."""
    return (
        f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}"
        f"/export?format=csv&gid={gid}"
    )


def _make_json_url(spreadsheet_id: str) -> str:
    """Build the JSON feed URL to list all sheets (tabs)."""
    return (
        f"https://spreadsheets.google.com/feeds/worksheets"
        f"/{spreadsheet_id}/public/full?alt=json"
    )


def _fetch_csv(csv_url: str, timeout: int = 15) -> List[List[str]]:
    """
    Fetch a CSV export URL and return as list-of-lists.
    Handles Google's login redirect (sheet not public) with a clear error.
    """
    try:
        resp = requests.get(csv_url, timeout=timeout, allow_redirects=True)
    except requests.exceptions.ConnectionError:
        raise HTTPException(status_code=503, detail={
            "error": "network_error",
            "message": "Cannot reach Google Servers. Check your internet connection."
        })
    except requests.exceptions.Timeout:
        raise HTTPException(status_code=504, detail={
            "error": "timeout",
            "message": "Request to Google Sheets timed out. Try again."
        })

    # Google redirects to login page when sheet is not public
    if resp.status_code == 302 or "accounts.google.com" in resp.url:
        raise HTTPException(status_code=403, detail={
            "error": "not_public",
            "message": (
                "Google Sheet is not publicly accessible. "
                "Please go to File → Share → Anyone with the link → Viewer, "
                "then try again."
            )
        })

    if resp.status_code != 200:
        raise HTTPException(status_code=resp.status_code, detail={
            "error": "fetch_failed",
            "message": f"Google returned HTTP {resp.status_code}. "
                       "Make sure the sheet is shared publicly (Anyone with link → Viewer)."
        })

    # Check if response looks like HTML (login redirect with 200)
    content_type = resp.headers.get("content-type", "")
    text = resp.text
    if "text/html" in content_type or text.strip().startswith("<!DOCTYPE"):
        raise HTTPException(status_code=403, detail={
            "error": "not_public",
            "message": (
                "Google returned an HTML page instead of CSV data. "
                "The sheet must be shared as 'Anyone with the link → Viewer'. "
                "Go to File → Share → Change to Anyone with link."
            )
        })

    # Parse CSV manually (avoid pandas dependency for simple case)
    import csv
    reader = csv.reader(io.StringIO(text))
    rows = [row for row in reader]
    return rows


def _list_worksheets_public(spreadsheet_id: str) -> List[Dict[str, Any]]:
    """
    List worksheets of a PUBLIC Google Sheet using the Sheets JSON feed.
    Returns list of {title, gid, index}.
    """
    url = _make_json_url(spreadsheet_id)
    try:
        resp = requests.get(url, timeout=10)
    except Exception as e:
        logger.warning(f"Could not list worksheets via JSON feed: {e}")
        return []

    if resp.status_code != 200:
        logger.warning(f"JSON feed returned {resp.status_code}")
        return []

    try:
        data = resp.json()
        entries = data.get("feed", {}).get("entry", [])
        sheets = []
        for i, entry in enumerate(entries):
            title = entry.get("title", {}).get("$t", f"Sheet{i+1}")
            # gid is in the 'id' link
            link = entry.get("id", {}).get("$t", "")
            gid_match = re.search(r"/(\d+)$", link)
            gid = gid_match.group(1) if gid_match else str(i)
            sheets.append({"title": title, "gid": gid, "index": i})
        return sheets
    except Exception as e:
        logger.warning(f"Could not parse worksheet JSON feed: {e}")
        return []


def _rows_to_tasks(matrix: Dict[str, Any], worksheet: str) -> List[Dict[str, Any]]:
    """
    Convert calendar matrix (returned by build_calendar_matrix) to flat task list.
    The matrix has a 'calendar_matrix' key containing a list of equipment dicts,
    each with: equipment, sl_no, crane_no, location, days=[{day,plan,act,is_planned,status}]
    """
    today_day   = date.today().day
    today_month = date.today().month
    today_year  = date.today().year
    tasks = []

    # build_calendar_matrix returns {"calendar_matrix": [...], "equipment_list": [...strings...], ...}
    # The actual equipment data (with crane_no, location, days) is in "calendar_matrix"
    equip_rows = matrix.get("calendar_matrix", [])
    if not equip_rows:
        # Fallback: try legacy key
        equip_rows = matrix.get("equipment_list", [])

    for eq in equip_rows:
        if not isinstance(eq, dict):
            continue  # skip bare strings (legacy equipment_list)

        crane_no  = eq.get("crane_no",  "") or ""
        location  = eq.get("location",  "") or ""
        sl_no     = eq.get("sl_no",     "") or ""
        equipment = eq.get("equipment", crane_no or location or sl_no or "Unknown")

        for cell in eq.get("days", []):
            if not cell.get("is_planned"):
                continue
            d   = cell.get("day", 0)
            act = cell.get("act", "") or ""
            status = cell.get("status", "Pending")
            # Ensure past planned+empty = Overdue
            if not act and d < today_day:
                status = "Overdue"

            identifier = crane_no or location or sl_no or equipment
            pm_id = f"PM-{re.sub(r'[^A-Za-z0-9-]', '-', identifier)[:15]}-{today_year}{today_month:02d}{d:02d}"

            tasks.append({
                "PM_ID":          pm_id,
                "Equipment_Name": equipment,
                "Crane_No":       crane_no,
                "Location":       location,
                "SL_NO":          sl_no,
                "Due_Date":       f"{today_year}-{today_month:02d}-{d:02d}",
                "Status":         status,
                "Plan":           cell.get("plan", "√"),
                "Act":            act,
                "Day":            d,
                "Completed_By":   "",
                "Completed_On":   "",
                "Comment":        "",
            })
    return tasks


# ══════════════════════════════════════════════════════════════════════════════
# PYDANTIC MODELS
# ══════════════════════════════════════════════════════════════════════════════

class SetConfigRequest(BaseModel):
    sheet_url:   str
    script_url:  Optional[str] = None   # Google Apps Script Web App URL (for writes)
    label:       Optional[str] = None

class SelectWorksheetRequest(BaseModel):
    worksheet_title: Optional[str] = None
    gid:             Optional[str] = None

class OnlineUpdateRequest(BaseModel):
    equipment_name: str
    crane_no:       Optional[str] = None
    location:       Optional[str] = None
    day:            int
    act_value:      str = "√"
    completed_by:   str = ""
    comment:        str = ""
    row_index:      Optional[int] = None   # 1-based sheet row (if known)
    col_index:      Optional[int] = None   # 1-based sheet col (if known)


# ══════════════════════════════════════════════════════════════════════════════
# POST /online/set-config
# ══════════════════════════════════════════════════════════════════════════════

@router.post("/set-config")
async def set_config(req: SetConfigRequest):
    """
    Save the Google Sheets URL and optional Apps Script Web App URL.
    Validates read access immediately (CSV export test).
    """
    sid = _extract_spreadsheet_id(req.sheet_url)
    if not sid:
        raise HTTPException(status_code=400, detail={
            "error": "invalid_url",
            "message": "Could not extract a valid Google Sheets spreadsheet ID from the URL. "
                       "Make sure you paste the full share URL from Google Sheets."
        })

    # Try to list worksheets (public JSON feed)
    worksheets = _list_worksheets_public(sid)

    # Default to first sheet (gid=0)
    default_gid = worksheets[0]["gid"] if worksheets else "0"
    default_title = worksheets[0]["title"] if worksheets else "Sheet1"

    # Validate read access via CSV export
    csv_url = _make_csv_url(sid, default_gid)
    rows = _fetch_csv(csv_url)   # raises HTTPException on failure

    # Try to parse calendar format
    try:
        cal    = parse_calendar_from_rows(rows)
        matrix = build_calendar_matrix(cal)
        equip_rows = matrix.get("calendar_matrix", [])
        equipment_count = len(equip_rows)
        today_day  = date.today().day
        today_tasks  = sum(
            1 for eq in equip_rows if isinstance(eq, dict)
            for cell in eq.get("days", [])
            if cell.get("is_planned") and cell.get("day") == today_day and not cell.get("act")
        )
        overdue_tasks = sum(
            1 for eq in equip_rows if isinstance(eq, dict)
            for cell in eq.get("days", [])
            if cell.get("is_planned") and cell.get("day", 0) < today_day and not cell.get("act")
        )
    except Exception as e:
        logger.warning(f"Calendar parse failed: {e}")
        equipment_count = 0
        today_tasks = 0
        overdue_tasks = 0

    # Save config
    cfg = _load_cfg()
    cfg.update({
        "connected":               True,
        "sheet_url":               req.sheet_url,
        "spreadsheet_id":          sid,
        "csv_export_url":          csv_url,
        "script_url":              req.script_url.strip() if req.script_url else None,
        "active_worksheet":        default_title,
        "active_worksheet_gid":    default_gid,
        "worksheets":              worksheets,
        "label":                   req.label or "Google Sheets",
        "connected_at":            datetime.now().isoformat(),
        "spreadsheet_title":       req.label or sid,
    })
    _save_cfg(cfg)

    # Also update main source config so /get-todays-pm uses online path
    src = load_source_config()
    src["source_type"]  = "google_sheets_live"
    src["url"]          = req.sheet_url
    src["label"]        = req.label or "Google Sheets"
    src["active_sheet"] = default_title
    save_source_config(src)

    logger.info(f"Online config saved: id={sid} worksheets={len(worksheets)} script={'yes' if req.script_url else 'no'}")

    return {
        "message":          f"✅ Connected to Google Sheets! Found {len(worksheets)} worksheet(s).",
        "spreadsheet_id":   sid,
        "worksheets":       worksheets,
        "active_worksheet": default_title,
        "today_tasks":      today_tasks,
        "overdue_tasks":    overdue_tasks,
        "equipment_count":  equipment_count,
        "write_enabled":    bool(req.script_url),
        "total_rows":       len(rows),
    }


# ══════════════════════════════════════════════════════════════════════════════
# GET /online/get-config
# ══════════════════════════════════════════════════════════════════════════════

@router.get("/get-config")
async def get_config():
    """Return the saved online config (without exposing full script URL)."""
    cfg = _load_cfg()
    script = cfg.get("script_url")
    return {
        "connected":             cfg.get("connected", False),
        "sheet_url":             cfg.get("sheet_url"),
        "spreadsheet_id":        cfg.get("spreadsheet_id"),
        "active_worksheet":      cfg.get("active_worksheet"),
        "active_worksheet_gid":  cfg.get("active_worksheet_gid", "0"),
        "worksheets":            cfg.get("worksheets", []),
        "label":                 cfg.get("label"),
        "connected_at":          cfg.get("connected_at"),
        "write_enabled":         bool(script),
        "script_url_set":        bool(script),
        # Redact script URL — only show first 40 chars for confirmation
        "script_url_preview":    (script[:40] + "…") if script else None,
    }


# ══════════════════════════════════════════════════════════════════════════════
# GET /online/test-connection   ← THIS IS WHAT WAS MISSING
# ══════════════════════════════════════════════════════════════════════════════

@router.get("/test-connection")
async def test_connection(url: str):
    """
    Test if a Google Sheets URL is publicly readable.
    Also returns worksheet list and data preview.
    Does NOT save any config.
    """
    sid = _extract_spreadsheet_id(url)
    if not sid:
        return {
            "success": False,
            "message": "Could not extract a spreadsheet ID from the URL. "
                       "Please paste the full Google Sheets share URL.",
            "total_rows": 0,
            "today_tasks": 0,
            "columns_found": [],
            "missing_columns": [],
            "columns_valid": False,
        }

    # Try to list worksheets
    worksheets = _list_worksheets_public(sid)
    default_gid = worksheets[0]["gid"] if worksheets else "0"

    # Fetch CSV
    try:
        csv_url = _make_csv_url(sid, default_gid)
        rows = _fetch_csv(csv_url)
    except HTTPException as e:
        detail = e.detail if isinstance(e.detail, dict) else {"message": str(e.detail)}
        return {
            "success": False,
            "message": detail.get("message", "Connection failed."),
            "error":   detail.get("error", "fetch_failed"),
            "total_rows": 0,
            "today_tasks": 0,
            "columns_found": [],
            "missing_columns": [],
            "columns_valid": False,
            "fix": (
                "1. Open your Google Sheet\n"
                "2. Click File → Share → Share with others\n"
                "3. Under 'General access', choose 'Anyone with the link'\n"
                "4. Set role to 'Viewer'\n"
                "5. Click Done, then copy the link and paste it here"
            ),
        }

    # Try calendar parse
    try:
        cal        = parse_calendar_from_rows(rows)
        matrix     = build_calendar_matrix(cal)
        equip_rows = matrix.get("calendar_matrix", [])  # list of dicts, not strings
        equipment_count = len(equip_rows)
        today_day  = date.today().day
        today_tasks = sum(
            1 for eq in equip_rows if isinstance(eq, dict)
            for cell in eq.get("days", [])
            if cell.get("is_planned") and cell.get("day") == today_day and not cell.get("act")
        )
        overdue_count = sum(
            1 for eq in equip_rows if isinstance(eq, dict)
            for cell in eq.get("days", [])
            if cell.get("is_planned") and cell.get("day", 0) < today_day and not cell.get("act")
        )
        # Build a small preview (first 5 cranes)
        preview_rows = []
        for eq in equip_rows[:5]:
            if isinstance(eq, dict):
                preview_rows.append({
                    "sl_no":    eq.get("sl_no",    ""),
                    "crane_no": eq.get("crane_no", ""),
                    "location": eq.get("location", ""),
                })
        return {
            "success":         True,
            "message":         (
                f"✅ Sheet is publicly readable! "
                f"Found {equipment_count} crane(s), "
                f"{today_tasks} task(s) today, "
                f"{overdue_count} overdue, "
                f"across {len(worksheets)} worksheet(s)."
            ),
            "spreadsheet_id":  sid,
            "worksheets":      worksheets,
            "total_rows":      len(rows),
            "today_tasks":     today_tasks,
            "overdue_tasks":   overdue_count,
            "equipment_count": equipment_count,
            "columns_found":   ["SL.NO", "CRANE NO", "LOCATION", "DAY"],
            "missing_columns": [],
            "columns_valid":   True,
            "format":          "calendar",
            "preview":         preview_rows,
        }
    except Exception as e:
        logger.error(f"Calendar parse error in test_connection: {e}", exc_info=True)
        return {
            "success":         False,
            "message":         (
                f"Sheet is readable ({len(rows)} rows fetched) but could not be parsed "
                f"as a PM calendar sheet. "
                f"Error: {e}. "
                f"Make sure your sheet has: SL.NO | CRANE NO | LOCATION | DAY columns, "
                f"and a DATE row with day numbers 1–31."
            ),
            "total_rows":      len(rows),
            "today_tasks":     0,
            "columns_found":   [],
            "missing_columns": ["SL.NO", "CRANE NO", "LOCATION", "DAY"],
            "columns_valid":   False,
            "fix": (
                "1. Ensure Row 1 has these headers: SL.NO | CRANE NO | LOCATION | DAY | (day columns)\n"
                "2. Ensure Row 2 has: (empty) | (empty) | (empty) | DATE | 1 | 2 | 3 ... 28/31\n"
                "3. Each equipment must have a PLAN row and an ACT row under the DAY column\n"
                "4. The sheet must be shared as 'Anyone with the link → Viewer'"
            ),
        }


# ══════════════════════════════════════════════════════════════════════════════
# GET /online/test-connection (also available at root for backward compat)
# ══════════════════════════════════════════════════════════════════════════════
# Also register at root level — see main.py direct route below


# ══════════════════════════════════════════════════════════════════════════════
# POST /online/select-worksheet
# ══════════════════════════════════════════════════════════════════════════════

@router.post("/select-worksheet")
async def select_worksheet(req: SelectWorksheetRequest):
    """Switch to a different worksheet (tab) by title or gid."""
    cfg = _load_cfg()
    if not cfg.get("connected"):
        raise HTTPException(status_code=400, detail="Not connected to any Google Sheet.")

    sid        = cfg["spreadsheet_id"]
    worksheets = cfg.get("worksheets", [])

    # Find the worksheet
    matched = None
    if req.gid:
        matched = next((w for w in worksheets if str(w.get("gid")) == str(req.gid)), None)
    if not matched and req.worksheet_title:
        matched = next((w for w in worksheets if w.get("title") == req.worksheet_title), None)
    if not matched and worksheets:
        matched = worksheets[0]

    if not matched:
        raise HTTPException(status_code=404, detail=f"Worksheet '{req.worksheet_title}' not found.")

    gid   = matched["gid"]
    title = matched["title"]

    # Fetch and parse to get counts
    csv_url = _make_csv_url(sid, gid)
    try:
        rows = _fetch_csv(csv_url)
    except HTTPException as e:
        raise e

    today_tasks = overdue_tasks = 0
    try:
        cal        = parse_calendar_from_rows(rows)
        matrix     = build_calendar_matrix(cal)
        equip_rows = matrix.get("calendar_matrix", [])
        today_day  = date.today().day
        today_tasks  = sum(
            1 for eq in equip_rows if isinstance(eq, dict)
            for cell in eq.get("days", [])
            if cell.get("is_planned") and cell.get("day") == today_day and not cell.get("act")
        )
        overdue_tasks = sum(
            1 for eq in equip_rows if isinstance(eq, dict)
            for cell in eq.get("days", [])
            if cell.get("is_planned") and cell.get("day", 0) < today_day and not cell.get("act")
        )
    except Exception as e:
        logger.warning(f"Parse error for worksheet '{title}': {e}")

    cfg["active_worksheet"]     = title
    cfg["active_worksheet_gid"] = gid
    cfg["csv_export_url"]       = csv_url
    _save_cfg(cfg)

    src = load_source_config()
    src["active_sheet"] = title
    save_source_config(src)

    return {
        "message":       f"✅ Now using worksheet '{title}'.",
        "worksheet":     title,
        "gid":           gid,
        "today_tasks":   today_tasks,
        "overdue_tasks": overdue_tasks,
    }


# ══════════════════════════════════════════════════════════════════════════════
# GET /online/read
# ══════════════════════════════════════════════════════════════════════════════

@router.get("/read")
async def read_online():
    """Fetch the active worksheet live from Google Sheets and parse as calendar."""
    cfg = _load_cfg()
    if not cfg.get("connected"):
        raise HTTPException(status_code=400, detail={
            "error": "not_connected",
            "message": "Not connected to any Google Sheet. Go to Upload → Online Source tab to connect."
        })

    sid = cfg["spreadsheet_id"]
    gid = cfg.get("active_worksheet_gid", "0")
    csv_url = _make_csv_url(sid, gid)

    rows = _fetch_csv(csv_url)

    try:
        cal    = parse_calendar_from_rows(rows)
        matrix = build_calendar_matrix(cal)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to parse calendar data: {e}")

    tasks    = _rows_to_tasks(matrix, cfg.get("active_worksheet", ""))
    has_data = len(tasks) > 0

    return {
        "data":              tasks,
        "total":             len(tasks),
        "date":              date.today().isoformat(),
        "message":           (
            f"Loaded {len(tasks)} tasks from Google Sheets (live)."
            if has_data else
            "No PM tasks found in this worksheet for today."
        ),
        "has_data":          has_data,
        "source_type":       "google_sheets_live",
        "excel_format":      "calendar",
        "calendar_data":     matrix,
        "active_sheet":      cfg.get("active_worksheet"),
        "spreadsheet_title": cfg.get("spreadsheet_title"),
        "all_sheets":        [w["title"] for w in cfg.get("worksheets", [])],
        "write_enabled":     bool(cfg.get("script_url")),
    }


# ══════════════════════════════════════════════════════════════════════════════
# POST /online/update-pm
# ══════════════════════════════════════════════════════════════════════════════

@router.post("/update-pm")
async def online_update_pm(req: OnlineUpdateRequest):
    """
    Write an ACT value to Google Sheets via the Apps Script Web App.
    The Apps Script receives: crane_no, day, act_value, completed_by, comment, row, col.
    It then writes to the exact ACT cell and applies colour formatting.
    """
    cfg = _load_cfg()
    if not cfg.get("connected"):
        raise HTTPException(status_code=400, detail={
            "error": "not_connected",
            "message": "Not connected to any Google Sheet."
        })

    script_url = cfg.get("script_url")
    if not script_url:
        raise HTTPException(status_code=400, detail={
            "error": "no_script_url",
            "message": (
                "Apps Script Web App URL not configured. "
                "To enable write-back, deploy the Google Apps Script from your sheet "
                "and paste the Web App URL in the Online Source settings."
            )
        })

    sid = cfg["spreadsheet_id"]
    gid = cfg.get("active_worksheet_gid", "0")

    # If we don't know the row/col, we must find it by reading the sheet
    row_index = req.row_index
    col_index = req.col_index

    if not row_index or not col_index:
        try:
            csv_url = _make_csv_url(sid, gid)
            rows    = _fetch_csv(csv_url)
            cal     = parse_calendar_from_rows(rows)

            act_rows    = cal.get("act_rows", {})
            day_col_map = cal.get("day_col_map", {})

            # Find matching ACT row
            matched_key = None
            for key, info in act_rows.items():
                crane = str(info.get("crane_no", "")).strip().lower()
                loc   = str(info.get("location", "")).strip().lower()
                equip = str(info.get("equipment_name", key)).strip().lower()
                req_crane = str(req.crane_no or "").strip().lower()
                req_loc   = str(req.location or "").strip().lower()
                req_equip = str(req.equipment_name or "").strip().lower()

                if (req_crane and crane == req_crane) \
                   or (req_loc and loc == req_loc) \
                   or (req_equip and (req_equip in equip or equip in req_equip)):
                    matched_key = key
                    break

            if not matched_key:
                raise HTTPException(status_code=404, detail={
                    "error": "row_not_found",
                    "message": f"ACT row not found for crane '{req.crane_no or req.equipment_name}'. "
                               "Check that the crane number matches exactly."
                })

            act_row_idx = act_rows[matched_key].get("row_index", -1)
            day_col_idx = day_col_map.get(req.day, -1)

            if act_row_idx < 0 or day_col_idx < 0:
                raise HTTPException(status_code=404, detail={
                    "error": "cell_not_found",
                    "message": f"Could not locate cell for crane '{req.crane_no}' day {req.day}."
                })

            # Convert 0-based to 1-based for Google Sheets
            row_index = act_row_idx + 1
            col_index = day_col_idx + 1

        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Failed to locate cell: {e}")

    # Build payload for Apps Script
    note = f"Code: {req.act_value}\nCompleted by: {req.completed_by}\nDate: {date.today().isoformat()}"
    if req.comment:
        note += f"\nComment: {req.comment}"

    script_payload = {
        "action":       "updateCell",
        "spreadsheet_id": sid,
        "gid":          gid,
        "row":          row_index,        # 1-based
        "col":          col_index,        # 1-based
        "value":        req.act_value,
        "act_value":    req.act_value,
        "note":         note,
        "crane_no":     req.crane_no or "",
        "location":     req.location or "",
        "completed_by": req.completed_by,
        "comment":      req.comment,
        "day":          req.day,
        "completed_on": date.today().isoformat(),
    }

    try:
        resp = requests.post(
            script_url,
            json=script_payload,
            timeout=20,
            headers={"Content-Type": "application/json"},
        )
        if resp.status_code not in (200, 201, 302):
            raise HTTPException(status_code=502, detail={
                "error": "script_error",
                "message": f"Apps Script returned HTTP {resp.status_code}: {resp.text[:300]}"
            })
        # Apps Script with doPost may return 302 redirect — that's OK
        try:
            result = resp.json()
        except Exception:
            result = {"raw": resp.text[:200]}

    except HTTPException:
        raise
    except requests.exceptions.ConnectionError:
        raise HTTPException(status_code=503, detail={
            "error": "script_unreachable",
            "message": "Could not reach the Apps Script Web App. Make sure the deployment is active."
        })
    except requests.exceptions.Timeout:
        raise HTTPException(status_code=504, detail={
            "error": "script_timeout",
            "message": "Apps Script request timed out. Check that the script is deployed correctly."
        })

    logger.info(
        f"Online update: crane='{req.crane_no}' day={req.day} "
        f"R{row_index}C{col_index}='{req.act_value}' by '{req.completed_by}'"
    )

    return {
        "message":       f"✅ '{req.crane_no}' Day {req.day} updated to '{req.act_value}' in Google Sheets.",
        "crane_no":      req.crane_no,
        "day":           req.day,
        "act_value":     req.act_value,
        "row":           row_index,
        "col":           col_index,
        "completed_by":  req.completed_by,
        "comment":       req.comment,
        "updated_at":    datetime.now().isoformat(),
        "source":        "google_sheets_live",
        "script_result": result,
    }


# ══════════════════════════════════════════════════════════════════════════════
# DELETE /online/disconnect
# ══════════════════════════════════════════════════════════════════════════════

@router.delete("/disconnect")
async def disconnect():
    """Clear online config and revert to local Excel source."""
    cfg = _load_cfg()
    cfg.update({
        "connected":            False,
        "sheet_url":            None,
        "spreadsheet_id":       None,
        "csv_export_url":       None,
        "script_url":           None,
        "active_worksheet":     None,
        "active_worksheet_gid": "0",
        "worksheets":           [],
    })
    _save_cfg(cfg)

    src = load_source_config()
    src["source_type"] = "local"
    src["label"]       = "Local Excel File"
    src["url"]         = None
    save_source_config(src)

    return {"message": "✅ Disconnected from Google Sheets. Now using local Excel file."}


# ══════════════════════════════════════════════════════════════════════════════
# GET /online/status
# ══════════════════════════════════════════════════════════════════════════════

@router.get("/status")
async def online_status():
    """Return full online connection status."""
    cfg = _load_cfg()
    return {
        "connected":            cfg.get("connected", False),
        "sheet_url":            cfg.get("sheet_url"),
        "spreadsheet_id":       cfg.get("spreadsheet_id"),
        "active_worksheet":     cfg.get("active_worksheet"),
        "active_worksheet_gid": cfg.get("active_worksheet_gid", "0"),
        "worksheets":           cfg.get("worksheets", []),
        "label":                cfg.get("label"),
        "connected_at":         cfg.get("connected_at"),
        "write_enabled":        bool(cfg.get("script_url")),
        "script_url_set":       bool(cfg.get("script_url")),
        "approach":             "csv_export_plus_apps_script",
    }
