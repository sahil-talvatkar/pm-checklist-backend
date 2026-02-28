"""
routes/tasks.py
---------------
Endpoints for reading today's / calendar PM tasks and updating them.

  GET  /get-todays-pm     – today's pending + overdue tasks
  GET  /get-calendar-data – full monthly calendar matrix
  POST /update-pm         – mark a task complete, write back to Excel / Google Sheets

ONLINE SOURCE SUPPORT
─────────────────────
If /online/online_config.json exists and has connected=True, the system reads
live data from Google Sheets (via CSV export) instead of the local Excel file.
Writes still go through the Apps Script Web App (if configured) OR update the
local cached Excel (write-through fallback).
"""

import io
import os
import json
import logging
import re
from datetime import datetime, date

import requests
from fastapi import APIRouter, HTTPException

from config          import EXCEL_FILE, BASE_DIR, load_source_config
from excel_utils     import get_all_sheet_names, get_active_sheet, detect_excel_format
from task_fetcher    import get_tasks_smart
from calendar_parser import parse_calendar_excel, parse_calendar_from_rows, build_calendar_matrix
from excel_writer    import update_calendar_excel, get_act_colors
from models          import UpdatePMRequest

import openpyxl

logger = logging.getLogger(__name__)
router = APIRouter()

# ── Online config helpers (mirrors routes/online.py, no circular import) ──────
ONLINE_CFG_PATH = os.path.join(BASE_DIR, "online_config.json")


def _load_online_cfg() -> dict:
    if os.path.exists(ONLINE_CFG_PATH):
        try:
            with open(ONLINE_CFG_PATH) as f:
                return json.load(f)
        except Exception:
            pass
    return {"connected": False}


def _fetch_csv_rows(csv_url: str) -> list:
    """Fetch a public Google Sheets CSV export and return as list-of-lists."""
    import csv as _csv
    try:
        resp = requests.get(csv_url, timeout=15, allow_redirects=True)
    except requests.exceptions.ConnectionError:
        raise HTTPException(status_code=503, detail="Cannot reach Google Sheets. Check internet connection.")
    except requests.exceptions.Timeout:
        raise HTTPException(status_code=504, detail="Google Sheets request timed out.")

    if resp.status_code != 200:
        raise HTTPException(status_code=resp.status_code, detail="Failed to fetch Google Sheets CSV.")

    ct = resp.headers.get("content-type", "")
    if "text/html" in ct or resp.text.strip().startswith("<!DOCTYPE"):
        raise HTTPException(status_code=403, detail=(
            "Google returned an HTML page. Make sure the sheet is shared "
            "as 'Anyone with the link → Viewer'."
        ))

    reader = _csv.reader(io.StringIO(resp.text))
    return [row for row in reader]


def _make_csv_url(spreadsheet_id: str, gid: str = "0") -> str:
    return (
        f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}"
        f"/export?format=csv&gid={gid}"
    )


# ── GET /get-todays-pm ────────────────────────────────────────────────────────
@router.get("/get-todays-pm")
async def get_todays_pm():
    """
    Return today's pending + overdue PM tasks.

    Priority:
    1. If online Google Sheets config is active → read from Google Sheets live.
    2. Otherwise → read from local Excel file.
    """
    online_cfg = _load_online_cfg()

    # ── ONLINE PATH ──────────────────────────────────────────────────────────
    if online_cfg.get("connected") and online_cfg.get("spreadsheet_id"):
        sid = online_cfg["spreadsheet_id"]
        gid = online_cfg.get("active_worksheet_gid", "0")
        active_ws = online_cfg.get("active_worksheet", "Sheet1")
        all_ws = [w["title"] for w in online_cfg.get("worksheets", [])]

        logger.info(f"GET /get-todays-pm → ONLINE | spreadsheet={sid} | ws='{active_ws}'")

        try:
            csv_url = _make_csv_url(sid, gid)
            rows = _fetch_csv_rows(csv_url)

            cal = parse_calendar_from_rows(rows)
            matrix = build_calendar_matrix(cal)
            equip_rows = matrix.get("calendar_matrix", [])

            today_d = date.today().day

            # Build task list for today
            tasks = []
            for eq in equip_rows:
                if not isinstance(eq, dict):
                    continue
                crane_no  = eq.get("crane_no", "")
                location  = eq.get("location", "")
                sl_no     = eq.get("sl_no", "")
                equipment = eq.get("equipment", crane_no or location or "Unknown")

                for cell in eq.get("days", []):
                    if not cell.get("is_planned"):
                        continue
                    d   = cell.get("day", 0)
                    act = cell.get("act", "") or ""
                    status = cell.get("status", "Pending")
                    if not act and d < today_d:
                        status = "Overdue"

                    identifier = crane_no or location or sl_no or equipment
                    pm_id = (
                        f"PM-{re.sub(r'[^A-Za-z0-9-]', '-', identifier)[:15]}-"
                        f"{date.today().year}{date.today().month:02d}{d:02d}"
                    )

                    tasks.append({
                        "PM_ID":          pm_id,
                        "Equipment_Name": equipment,
                        "Crane_No":       crane_no,
                        "Location":       location,
                        "SL_NO":          sl_no,
                        "Due_Date":       f"{date.today().year}-{date.today().month:02d}-{d:02d}",
                        "Status":         status,
                        "Plan":           cell.get("plan", "√"),
                        "Act":            act,
                        "Day":            d,
                        "Month":          date.today().month,
                        "Year":           date.today().year,
                        "Completed_By":   "",
                        "Completed_On":   "",
                        "Comment":        "",
                    })

            has_data = len(tasks) > 0

            return {
                "data":          tasks,
                "total":         len(tasks),
                "date":          date.today().isoformat(),
                "message":       (
                    f"Loaded {len(tasks)} tasks from Google Sheets (live) — sheet '{active_ws}'."
                    if has_data else
                    f"No PM tasks found in Google Sheets worksheet '{active_ws}' for today."
                ),
                "has_data":      has_data,
                "source_type":   "google_sheets_live",
                "excel_format":  "calendar",
                "calendar_data": matrix,
                "active_sheet":  active_ws,
                "all_sheets":    all_ws,
            }

        except HTTPException:
            raise
        except Exception as e:
            logger.error(f"Online fetch error in get_todays_pm: {e}", exc_info=True)
            # Fall through to local file if online fails
            logger.warning("Falling back to local Excel file.")

    # ── LOCAL FILE PATH ──────────────────────────────────────────────────────
    if not os.path.exists(EXCEL_FILE):
        raise HTTPException(status_code=404, detail={
            "error":   "no_file",
            "message": (
                "No data source connected. "
                "Please upload your PM Excel sheet or connect a Google Sheet from the Upload tab."
            ),
        })

    config = load_source_config()
    sheets = get_all_sheet_names(EXCEL_FILE)
    active = get_active_sheet(config, sheets)

    result = get_tasks_smart(EXCEL_FILE, active)
    logger.info(
        f"GET /get-todays-pm → LOCAL | {len(result['tasks'])} tasks | "
        f"sheet='{active}' | format={result['format']}"
    )

    calendar_matrix_data = None
    if result["format"] == "calendar" and result.get("calendar_data"):
        calendar_matrix_data = build_calendar_matrix(result["calendar_data"])

    return {
        "data":          result["tasks"],
        "total":         len(result["tasks"]),
        "date":          date.today().isoformat(),
        "message":       result["message"],
        "has_data":      result["has_data"],
        "source_type":   config.get("source_type", "local"),
        "excel_format":  result["format"],
        "calendar_data": calendar_matrix_data,
        "active_sheet":  active,
        "all_sheets":    sheets,
    }


# ── GET /get-calendar-data ────────────────────────────────────────────────────
@router.get("/get-calendar-data")
async def get_calendar_data():
    """Return the full monthly calendar matrix — online or local."""
    online_cfg = _load_online_cfg()

    # Online path
    if online_cfg.get("connected") and online_cfg.get("spreadsheet_id"):
        sid = online_cfg["spreadsheet_id"]
        gid = online_cfg.get("active_worksheet_gid", "0")
        try:
            csv_url = _make_csv_url(sid, gid)
            rows = _fetch_csv_rows(csv_url)
            cal = parse_calendar_from_rows(rows)
            return build_calendar_matrix(cal)
        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Error parsing Google Sheets calendar: {e}")

    # Local path
    if not os.path.exists(EXCEL_FILE):
        raise HTTPException(status_code=404, detail="No Excel file uploaded.")

    config = load_source_config()
    sheets = get_all_sheet_names(EXCEL_FILE)
    active = get_active_sheet(config, sheets)

    try:
        cal = parse_calendar_excel(EXCEL_FILE, active)
        return build_calendar_matrix(cal)
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Error parsing calendar sheet '{active}': {e}",
        )


# ── POST /update-pm ───────────────────────────────────────────────────────────
@router.post("/update-pm")
async def update_pm(request: UpdatePMRequest):
    """
    Mark a PM task complete and write result back.

    - If online mode with Apps Script → forward to Google Sheets via script.
    - If online mode without script → update local cache only (Excel).
    - If local mode → update local Excel directly.
    Only the active/selected sheet is modified.
    """
    online_cfg  = _load_online_cfg()
    is_online   = online_cfg.get("connected") and online_cfg.get("spreadsheet_id")
    script_url  = online_cfg.get("script_url") if is_online else None
    chosen_act  = (request.act_value or "√").strip() or "√"

    # ── ONLINE + Apps Script → write directly to Google Sheets ───────────────
    if is_online and script_url:
        sid = online_cfg["spreadsheet_id"]
        gid = online_cfg.get("active_worksheet_gid", "0")

        # Locate the exact ACT row & day column by re-fetching CSV
        try:
            csv_url = _make_csv_url(sid, gid)
            rows    = _fetch_csv_rows(csv_url)
            cal     = parse_calendar_from_rows(rows)

            act_rows    = cal.get("act_rows", {})
            day_col_map = cal.get("day_col_map", {})

            equipment_name = request.equipment_name or ""
            day = request.day
            if not day:
                try:
                    day = int(request.pm_id.split("-")[-1][6:8])
                except Exception:
                    pass

            # Match equipment to ACT row
            matched_key = None
            for key, row in act_rows.items():
                crane = str(row.get("crane_no", "")).strip().lower()
                loc   = str(row.get("location", "")).strip().lower()
                req_crane = str(request.crane_no or "").strip().lower()
                req_loc   = str(request.location or "").strip().lower()
                req_equip = str(equipment_name).strip().lower()

                if (req_crane and crane == req_crane) \
                   or (req_loc and loc == req_loc) \
                   or (req_equip and (req_equip in key.lower() or key.lower() in req_equip)):
                    matched_key = key
                    break

            if not matched_key or day not in day_col_map:
                raise HTTPException(status_code=404, detail=(
                    f"ACT row not found for '{equipment_name}' crane '{request.crane_no}' "
                    f"or day {day} not found in Google Sheet."
                ))

            row_1based = act_rows[matched_key].get("row_index", -1) + 1
            col_1based = day_col_map[day] + 1

        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Failed to locate cell in Google Sheets: {e}")

        # Build note for the cell
        note = (
            f"Code: {chosen_act}\n"
            f"Completed by: {request.completed_by}\n"
            f"Date: {date.today().isoformat()}"
        )
        if request.comment:
            note += f"\nComment: {request.comment}"

        payload = {
            "action":           "updateCell",
            "spreadsheet_id":   sid,
            "gid":              gid,
            "row":              row_1based,
            "col":              col_1based,
            "value":            chosen_act,
            "act_value":        chosen_act,
            "note":             note,
            "crane_no":         request.crane_no or "",
            "location":         request.location or "",
            "completed_by":     request.completed_by,
            "comment":          request.comment,
            "day":              day,
            "completed_on":     date.today().isoformat(),
        }

        try:
            resp = requests.post(
                script_url,
                json=payload,
                timeout=20,
                headers={"Content-Type": "application/json"},
            )
        except requests.exceptions.ConnectionError:
            raise HTTPException(status_code=503, detail="Cannot reach Apps Script Web App.")
        except requests.exceptions.Timeout:
            raise HTTPException(status_code=504, detail="Apps Script request timed out.")

        try:
            script_result = resp.json()
        except Exception:
            script_result = {"raw": resp.text[:200]}

        fill_hex, font_hex = get_act_colors(chosen_act)
        logger.info(
            f"✅ ONLINE UPDATE: crane='{request.crane_no}' day={day} "
            f"R{row_1based}C{col_1based}='{chosen_act}' via Apps Script"
        )

        return {
            "message":        f"✅ {request.crane_no or equipment_name} Day {day} updated to '{chosen_act}' in Google Sheets.",
            "pm_id":          request.pm_id,
            "source":         "google_sheets_live",
            "day":            day,
            "act_value":      chosen_act,
            "excel_fill":     f"#{fill_hex}",
            "excel_font":     f"#{font_hex}",
            "row":            row_1based,
            "col":            col_1based,
            "completed_by":   request.completed_by,
            "comment":        request.comment,
            "updated_at":     datetime.now().isoformat(),
            "script_result":  script_result,
        }

    # ── LOCAL EXCEL (or online without script) ────────────────────────────────
    if not os.path.exists(EXCEL_FILE):
        if is_online:
            raise HTTPException(status_code=400, detail=(
                "Connected to Google Sheets but no Apps Script URL is configured. "
                "To save completions back to Google Sheets, please deploy the Apps Script "
                "and paste the Web App URL in Upload → Online Source → Step 3."
            ))
        raise HTTPException(status_code=404, detail="No Excel file found.")

    config       = load_source_config()
    sheets       = get_all_sheet_names(EXCEL_FILE)
    active       = get_active_sheet(config, sheets)

    # If online but no script → use the online worksheet name as active sheet
    if is_online and not script_url:
        ws_title = online_cfg.get("active_worksheet")
        if ws_title and ws_title in sheets:
            active = ws_title
        logger.warning(
            "Online source active but no Apps Script URL — "
            "writing to local cache only."
        )

    excel_format = detect_excel_format(EXCEL_FILE, active)

    logger.info(
        f"update_pm: pm_id={request.pm_id}, "
        f"sheet='{active}', format={excel_format}, online={is_online}"
    )

    try:
        # ── Calendar format ────────────────────────────────────────────────────
        if excel_format == "calendar":
            cal      = parse_calendar_excel(EXCEL_FILE, active)
            act_rows = cal.get("act_rows", {})

            equipment_name = request.equipment_name or ""
            day            = request.day

            if not day:
                try:
                    day = int(request.pm_id.split("-")[-1][6:8])
                except Exception:
                    pass

            if not day:
                raise HTTPException(
                    status_code=400,
                    detail="Could not determine day from request.",
                )

            matched_key = None
            if equipment_name in act_rows:
                matched_key = equipment_name
            else:
                for key, row in act_rows.items():
                    if (
                        equipment_name.lower() in key.lower()
                        or key.lower() in equipment_name.lower()
                        or (
                            request.crane_no
                            and row.get("crane_no", "").lower()
                               == request.crane_no.lower()
                        )
                        or (
                            request.location
                            and row.get("location", "").lower()
                               == request.location.lower()
                        )
                    ):
                        matched_key = key
                        break

            if not matched_key:
                raise HTTPException(
                    status_code=404,
                    detail=(
                        f"ACT row not found for '{equipment_name}' in "
                        f"sheet '{active}'. Available: {list(act_rows.keys())}"
                    ),
                )

            act_row     = act_rows[matched_key]
            act_ri      = act_row.get("row_index", -1)
            day_col_idx = cal["day_col_map"].get(day, -1)

            if act_ri < 0:
                raise HTTPException(status_code=404, detail="ACT row index not found.")
            if day_col_idx < 0:
                raise HTTPException(
                    status_code=404,
                    detail=f"Day {day} column not found in sheet '{active}'.",
                )

            update_calendar_excel(
                file_path=EXCEL_FILE,
                act_row_index=act_ri,
                day_col_index=day_col_idx,
                act_value=chosen_act,
                completed_by=request.completed_by,
                comment=request.comment,
                sheet_name=active,
            )

            fill_hex, font_hex = get_act_colors(chosen_act)
            logger.info(
                f"✅ UPDATED (local calendar): sheet='{active}' | equip='{matched_key}' | "
                f"day={day} | row={act_ri+1} | col={day_col_idx+1} | "
                f"code='{chosen_act}' | by={request.completed_by}"
            )

            src_label = "Google Sheets (local cache)" if is_online else f"Excel sheet '{active}'"
            return {
                "message":        f"✅ PM for {matched_key} (Day {day}) updated with '{chosen_act}' in {src_label}.",
                "pm_id":          request.pm_id,
                "equipment_name": matched_key,
                "sheet_name":     active,
                "day":            day,
                "act_value":      chosen_act,
                "excel_fill":     f"#{fill_hex}",
                "excel_font":     f"#{font_hex}",
                "status":         "Completed",
                "completed_on":   request.completed_on,
                "completed_by":   request.completed_by,
                "comment":        request.comment,
                "updated_at":     datetime.now().isoformat(),
                "excel_format":   "calendar",
                "act_row":        act_ri + 1,
                "day_col":        day_col_idx + 1,
                "note":           "Apps Script not configured — update saved to local cache only." if is_online else None,
            }

        # ── Standard format ────────────────────────────────────────────────────
        else:
            import pandas as pd
            from typing import Dict, Any

            kw: Dict[str, Any] = dict(dtype=str, engine="openpyxl")
            if active:
                kw["sheet_name"] = active

            from task_fetcher import clean_df
            df   = pd.read_excel(EXCEL_FILE, **kw)
            df   = clean_df(df)
            mask = df["PM_ID"].str.strip() == request.pm_id.strip()

            if not mask.any():
                raise HTTPException(
                    status_code=404,
                    detail=f"PM_ID '{request.pm_id}' not found in sheet '{active}'.",
                )

            wb = openpyxl.load_workbook(EXCEL_FILE)
            ws = (
                wb[active]
                if active and active in wb.sheetnames
                else wb.active
            )

            headers     = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
            headers     = [str(h).strip() if h else "" for h in headers]
            col_map_std = {name: idx + 1 for idx, name in enumerate(headers)}
            pm_id_col   = col_map_std.get("PM_ID", 1)

            target_row = None
            for r in range(2, ws.max_row + 1):
                if (
                    str(ws.cell(row=r, column=pm_id_col).value or "").strip()
                    == request.pm_id.strip()
                ):
                    target_row = r
                    break

            if target_row:
                for col_name, value in [
                    ("Status",       "Completed"),
                    ("Completed_On", request.completed_on),
                    ("Comment",      request.comment),
                    ("Completed_By", request.completed_by),
                ]:
                    if col_name in col_map_std:
                        ws.cell(
                            row=target_row, column=col_map_std[col_name]
                        ).value = value

            wb.save(EXCEL_FILE)

            return {
                "message":      f"✅ PM {request.pm_id} updated in sheet '{active}'.",
                "pm_id":        request.pm_id,
                "sheet_name":   active,
                "status":       "Completed",
                "completed_on": request.completed_on,
                "completed_by": request.completed_by,
                "comment":      request.comment,
                "updated_at":   datetime.now().isoformat(),
                "excel_format": "standard",
            }

    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"update_pm error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Server error: {str(e)}")
