"""
routes/schedule.py
------------------
Auto PM schedule generator endpoint.

  POST /generate-schedule  – generate or apply a monthly PM schedule
  GET  /download-excel     – download the current Excel file as-is
  GET  /download-scheduled – download the schedule-applied Excel (after apply=True)

Supports BOTH:
  • Local Excel file  (pm_data.xlsx on disk)
  • Google Sheets live (online_config.json present + connected=true)

Online mode apply flow:
  1. Fetch live CSV from Google Sheets
  2. Build a proper openpyxl workbook preserving all rows/values
  3. Write √ marks into PLAN rows at exact row+col positions
  4. Save as pm_scheduled.xlsx (separate from pm_data.xlsx)
  5. /download-scheduled serves this file
  6. /download-excel always serves the ORIGINAL source (pm_data.xlsx or live Google Sheets)
"""

import io
import os
import json
import calendar as cal_mod
import logging
import requests
import csv as csv_mod

import openpyxl
from openpyxl.styles import PatternFill, Font

from fastapi           import APIRouter, HTTPException
from fastapi.responses import FileResponse, StreamingResponse

from config          import EXCEL_FILE, BASE_DIR, load_source_config
from excel_utils     import get_all_sheet_names, get_active_sheet
from calendar_parser import parse_calendar_excel, parse_calendar_from_rows
from scheduler       import generate_pm_schedule, validate_schedule, get_month_days
from excel_writer    import write_schedule_to_excel
from models          import GenerateScheduleRequest

logger = logging.getLogger(__name__)
router = APIRouter()

ONLINE_CONFIG_PATH  = os.path.join(BASE_DIR, "online_config.json")
SCHEDULED_FILE      = os.path.join(BASE_DIR, "pm_scheduled.xlsx")   # output after apply


# ══════════════════════════════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _load_online_cfg() -> dict:
    if os.path.exists(ONLINE_CONFIG_PATH):
        try:
            with open(ONLINE_CONFIG_PATH) as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def _is_online() -> bool:
    return bool(_load_online_cfg().get("connected"))


def _make_csv_url(spreadsheet_id: str, gid: str = "0") -> str:
    return (
        f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}"
        f"/export?format=csv&gid={gid}"
    )


def _fetch_online_rows(cfg: dict, worksheet_title: str | None = None) -> tuple[list, str, str]:
    """
    Fetch rows from Google Sheets for a given worksheet.
    Returns (rows, active_title, gid).
    """
    sid        = cfg.get("spreadsheet_id", "")
    worksheets = cfg.get("worksheets", [])

    matched = None
    if worksheet_title:
        matched = next((w for w in worksheets if w.get("title") == worksheet_title), None)

    if not matched:
        active_gid   = cfg.get("active_worksheet_gid", "0")
        active_title = cfg.get("active_worksheet", "Sheet1")
        matched = {"title": active_title, "gid": active_gid}

    gid   = matched.get("gid", "0")
    title = matched.get("title", "Sheet1")

    csv_url = _make_csv_url(sid, gid)
    try:
        resp = requests.get(csv_url, timeout=20, allow_redirects=True)
    except requests.exceptions.Timeout:
        raise HTTPException(status_code=504, detail="Google Sheets request timed out.")
    except requests.exceptions.ConnectionError:
        raise HTTPException(status_code=503, detail="Cannot reach Google Sheets. Check internet connection.")

    content_type = resp.headers.get("content-type", "")
    if resp.status_code != 200 or "text/html" in content_type or resp.text.strip().startswith("<!DOCTYPE"):
        raise HTTPException(
            status_code=403,
            detail=(
                "Google Sheet is not publicly accessible. "
                "Go to File → Share → Anyone with the link → Viewer."
            )
        )

    reader = csv_mod.reader(io.StringIO(resp.text))
    rows   = [row for row in reader]
    return rows, title, gid


def _get_all_online_worksheets(cfg: dict) -> list[str]:
    return [w.get("title", "") for w in cfg.get("worksheets", [])]


def _rows_to_openpyxl_workbook(rows: list, sheet_title: str) -> openpyxl.Workbook:
    """
    Build a proper openpyxl Workbook from list-of-lists.
    Preserves all cell values exactly as they appear in the CSV.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title

    for row_data in rows:
        row_values = []
        for v in row_data:
            # Try to convert numeric-looking strings to numbers
            sv = str(v).strip()
            if sv == "":
                row_values.append(None)
            else:
                try:
                    row_values.append(int(sv))
                except ValueError:
                    try:
                        row_values.append(float(sv))
                    except ValueError:
                        row_values.append(sv)
        ws.append(row_values)

    return wb


def _apply_schedule_ticks_to_workbook(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    schedule: dict,
    day_col_map: dict,
    plan_rows: dict,
) -> int:
    """
    Write √ marks directly into an openpyxl worksheet object.
    Returns number of cells written.
    """
    TICK      = "√"
    FILL_HEX  = "C6EFCE"   # light green fill (normal PM done)
    FONT_HEX  = "276221"   # dark green font

    cells_written = 0
    for crane_key, days in schedule.items():
        if crane_key not in plan_rows:
            logger.warning(f"PLAN row not found for '{crane_key}' — skipping")
            continue

        plan_row_info = plan_rows[crane_key]
        ri            = plan_row_info.get("row_index", -1)
        if ri < 0:
            continue

        excel_row = ri + 1   # 0-based → 1-based openpyxl

        for day in sorted(days):
            if day not in day_col_map:
                logger.warning(f"Day {day} column not found — skipping")
                continue

            ci        = day_col_map[day]
            excel_col = ci + 1   # 0-based → 1-based

            cell       = ws.cell(row=excel_row, column=excel_col)
            cell.value = TICK
            cell.fill  = PatternFill(start_color=FILL_HEX, end_color=FILL_HEX, fill_type="solid")
            cell.font  = Font(bold=True, color=FONT_HEX)

            cells_written += 1
            logger.info(f"  √ PLAN: crane='{crane_key}' day={day} R{excel_row}C{excel_col}")

    return cells_written


def _write_schedule_online_apps_script(
    cfg:      dict,
    schedule: dict,
    cal:      dict,
    gid:      str,
) -> int:
    """
    Write √ marks to PLAN rows via Google Apps Script Web App.
    Returns number of cells written (0 if script not configured).
    """
    script_url = cfg.get("script_url")
    if not script_url:
        logger.warning("No Apps Script URL — cannot write to Google Sheets.")
        return 0

    sid         = cfg.get("spreadsheet_id", "")
    plan_rows   = cal.get("plan_rows", {})
    day_col_map = cal.get("day_col_map", {})

    cells_written = 0
    for crane_key, days in schedule.items():
        plan_row = plan_rows.get(crane_key)
        if not plan_row:
            continue
        row_idx = plan_row.get("row_index", -1)
        if row_idx < 0:
            continue
        for day_num in days:
            col_idx = day_col_map.get(day_num, -1)
            if col_idx < 0:
                continue
            gs_row = row_idx + 1
            gs_col = col_idx + 1
            payload = {
                "action":         "updateCell",
                "spreadsheet_id": sid,
                "gid":            gid,
                "row":            gs_row,
                "col":            gs_col,
                "value":          "√",
                "act_value":      "√",
                "note":           f"Scheduled PM\nCrane: {crane_key}",
                "completed_by":   "Auto-Scheduler",
                "comment":        "PM Schedule auto-generated",
                "day":            day_num,
                "completed_on":   "",
            }
            try:
                resp = requests.post(script_url, json=payload, timeout=15)
                if resp.status_code in (200, 201, 302):
                    cells_written += 1
                else:
                    logger.warning(f"Apps Script {resp.status_code} for {crane_key} day {day_num}")
            except Exception as e:
                logger.error(f"Apps Script error for {crane_key} day {day_num}: {e}")

    return cells_written


# ══════════════════════════════════════════════════════════════════════════════
# POST /generate-schedule
# ══════════════════════════════════════════════════════════════════════════════

@router.post("/generate-schedule")
async def generate_schedule_endpoint(request: GenerateScheduleRequest):
    """
    Auto-generate (or apply) a monthly PM schedule.

    apply=False → preview only (nothing written).
    apply=True  → writes √ into PLAN rows only.

    Local mode  : writes directly to pm_data.xlsx and saves pm_scheduled.xlsx.
    Online mode : if Apps Script configured → writes to Google Sheets.
                  otherwise → writes to pm_scheduled.xlsx (downloadable).
    """
    online_cfg = _load_online_cfg()
    online     = bool(online_cfg.get("connected"))

    rows: list = []

    # ── Determine data source ─────────────────────────────────────────────────
    if online:
        logger.info("generate_schedule: ONLINE source (Google Sheets)")
        target_sheet   = request.sheet_name
        all_worksheets = _get_all_online_worksheets(online_cfg)
        if not all_worksheets:
            all_worksheets = [online_cfg.get("active_worksheet", "Sheet1")]

        if target_sheet and target_sheet not in all_worksheets:
            raise HTTPException(
                status_code=400,
                detail=f"Worksheet '{target_sheet}' not found. Available: {all_worksheets}",
            )

        try:
            rows, active_title, gid = _fetch_online_rows(online_cfg, target_sheet)
        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(status_code=503, detail=f"Failed to fetch Google Sheets data: {e}")

        target_sheet = active_title
        sheets       = all_worksheets

        try:
            cal = parse_calendar_from_rows(rows, sheet_name=target_sheet)
        except Exception as e:
            raise HTTPException(status_code=422, detail=f"Cannot parse Google Sheets as PM calendar: {e}")

    else:
        # ── LOCAL ─────────────────────────────────────────────────────────────
        if not os.path.exists(EXCEL_FILE):
            raise HTTPException(
                status_code=404,
                detail=(
                    "No Excel file uploaded yet. "
                    "Upload a PM Excel file via the Upload tab, "
                    "or connect a Google Sheets source via the Online Source tab."
                ),
            )

        config       = load_source_config()
        sheets       = get_all_sheet_names(EXCEL_FILE)
        target_sheet = request.sheet_name or get_active_sheet(config, sheets)

        if not target_sheet or target_sheet not in sheets:
            raise HTTPException(
                status_code=400,
                detail=f"Sheet '{target_sheet}' not found. Available: {sheets}",
            )

        try:
            cal = parse_calendar_excel(EXCEL_FILE, target_sheet)
        except Exception as e:
            raise HTTPException(status_code=422, detail=f"Cannot parse sheet '{target_sheet}': {e}")

        gid = "0"

    # ── Common: extract crane list ────────────────────────────────────────────
    plan_rows   = cal.get("plan_rows", {})
    day_col_map = cal.get("day_col_map", {})
    month       = cal["month"]
    year        = cal["year"]
    month_days  = get_month_days(year, month)

    crane_keys = list(plan_rows.keys())
    if not crane_keys:
        raise HTTPException(
            status_code=422,
            detail=f"No PLAN rows found in '{target_sheet}'. Ensure the sheet has PLAN rows.",
        )

    logger.info(
        f"generate_schedule: sheet='{target_sheet}', {month}/{year}, "
        f"days={month_days}, cranes={len(crane_keys)}, apply={request.apply}, "
        f"source={'online' if online else 'local'}"
    )

    # ── Classify cranes ───────────────────────────────────────────────────────
    critical_set    = set(request.custom_critical or crane_keys[: request.critical_count])
    critical_cranes = [c for c in crane_keys if c in critical_set]
    normal_cranes   = [c for c in crane_keys if c not in critical_set]

    # ── Generate schedule ─────────────────────────────────────────────────────
    schedule = generate_pm_schedule(
        crane_list         = crane_keys,
        month_days         = month_days,
        critical_count     = request.critical_count,
        critical_freq      = request.critical_freq,
        normal_freq        = request.normal_freq,
        max_cranes_per_day = request.max_cranes_per_day,
        custom_critical    = request.custom_critical,
    )

    # ── Validate ──────────────────────────────────────────────────────────────
    validation = validate_schedule(
        schedule         = schedule,
        critical_cranes  = critical_cranes,
        critical_freq    = request.critical_freq,
        normal_freq      = request.normal_freq,
        month_days       = month_days,
    )

    # ── Day-by-day summary ────────────────────────────────────────────────────
    day_summary = [
        {
            "day":             day_num,
            "cranes":          [c for c, days in schedule.items() if day_num in days],
            "count":           sum(1 for days in schedule.values() if day_num in days),
            "is_critical_day": any(
                c in critical_set for c, days in schedule.items() if day_num in days
            ),
        }
        for day_num in sorted(day_col_map.keys())
        if any(day_num in days for days in schedule.values())
    ]

    # ── Per-crane detail ──────────────────────────────────────────────────────
    crane_preview = [
        {
            "crane":          crane,
            "type":           "CRITICAL" if crane in critical_set else "NORMAL",
            "frequency":      request.critical_freq if crane in critical_set else request.normal_freq,
            "scheduled_days": schedule.get(crane, []),
            "sl_no":          plan_rows[crane].get("sl_no",    ""),
            "crane_no":       plan_rows[crane].get("crane_no", ""),
            "location":       plan_rows[crane].get("location", ""),
        }
        for crane in crane_keys
    ]

    # ─────────────────────────────────────────────────────────────────────────
    # APPLY (write back)
    # ─────────────────────────────────────────────────────────────────────────
    cells_written  = 0
    has_script     = bool(online_cfg.get("script_url")) if online else False
    download_ready = False
    apps_script_used = False

    if request.apply:
        hard_errors = [i for i in validation["issues"] if i.startswith("❌")]
        if hard_errors:
            raise HTTPException(
                status_code=422,
                detail={"message": "Schedule validation failed.", "issues": hard_errors},
            )

        if online and has_script:
            # ── Write via Apps Script → live to Google Sheets ────────────────
            cells_written = _write_schedule_online_apps_script(
                cfg=online_cfg, schedule=schedule, cal=cal, gid=gid,
            )
            apps_script_used = True
            download_ready   = False
            logger.info(f"✅ Apps Script: {cells_written} cells written to Google Sheets")

        else:
            # ── Build workbook in memory and write √ marks ───────────────────
            # This works for BOTH:
            #   • Online-no-script  → rows came from Google Sheets CSV
            #   • Local             → re-read from EXCEL_FILE

            if online:
                # rows already fetched above from Google Sheets CSV
                logger.info(
                    f"Online (no Apps Script) — building workbook from "
                    f"{len(rows)} CSV rows for sheet '{target_sheet}'"
                )
                wb = _rows_to_openpyxl_workbook(rows, target_sheet)
                ws = wb[target_sheet] if target_sheet in wb.sheetnames else wb.active
            else:
                # Local — open existing Excel file to preserve ALL sheets + formatting
                logger.info(f"Local — opening {EXCEL_FILE} to write schedule")
                wb = openpyxl.load_workbook(EXCEL_FILE)
                ws = wb[target_sheet] if target_sheet in wb.sheetnames else wb.active

            # Write √ marks into the PLAN rows
            cells_written = _apply_schedule_ticks_to_workbook(
                ws=ws, schedule=schedule, day_col_map=day_col_map, plan_rows=plan_rows,
            )

            # Save to SCHEDULED_FILE (always), and also to EXCEL_FILE for local mode
            wb.save(SCHEDULED_FILE)
            logger.info(f"✅ Saved schedule to {SCHEDULED_FILE} ({cells_written} √ marks)")

            if not online:
                # Also update the primary local file so future reads see the plan
                wb.save(EXCEL_FILE)
                logger.info(f"✅ Also saved to {EXCEL_FILE} (local source)")

            download_ready = True

    # ── Build human-readable message ──────────────────────────────────────────
    month_name = cal_mod.month_name[month]

    if request.apply and online and has_script:
        apply_message = (
            f"✅ {cells_written} √ marks written directly to Google Sheets "
            f"(worksheet '{target_sheet}') via Apps Script. "
            f"Teammates can see the updated plan immediately."
        )
    elif request.apply and online and not has_script:
        apply_message = (
            f"✅ {cells_written} √ marks written to pm_scheduled.xlsx. "
            f"Download the file and upload it to Google Sheets to apply the schedule. "
            f"(Configure Apps Script to write directly to Google Sheets.)"
        )
    elif request.apply:
        apply_message = (
            f"✅ {cells_written} √ marks written to PLAN rows of "
            f"sheet '{target_sheet}'. ACT rows and formatting untouched."
        )
    else:
        source_label = (
            f"Google Sheets — worksheet '{target_sheet}'"
            if online else f"Local Excel — sheet '{target_sheet}'"
        )
        apply_message = f"Preview generated for {source_label}, {month_name} {year}"

    return {
        "message":               apply_message,
        "sheet_name":            target_sheet,
        "month":                 month,
        "year":                  year,
        "month_name":            month_name,
        "month_days":            month_days,
        "total_cranes":          len(crane_keys),
        "critical_cranes":       critical_cranes,
        "normal_cranes":         normal_cranes,
        "critical_count":        request.critical_count,
        "critical_freq":         request.critical_freq,
        "normal_freq":           request.normal_freq,
        "max_cranes_per_day":    request.max_cranes_per_day,
        "schedule":              schedule,
        "crane_preview":         crane_preview,
        "day_summary":           day_summary,
        "validation":            validation,
        "applied":               request.apply,
        "cells_written":         cells_written,
        "total_pm_events":       validation["total_pm_events"],
        "days_covered":          validation.get("days_covered",         month_days),
        "days_with_critical":    validation.get("days_with_critical",   0),
        "coverage_pct":          validation.get("coverage_pct",         100),
        "critical_coverage_pct": validation.get("critical_coverage_pct", 0),
        "source":                "google_sheets_live" if online else "local",
        "online":                online,
        "write_enabled":         has_script if online else True,
        "download_ready":        download_ready,
        "apps_script_used":      apps_script_used,
        "all_sheets":            sheets,
    }


# ══════════════════════════════════════════════════════════════════════════════
# GET /download-scheduled   — the Excel file with √ marks applied
# ══════════════════════════════════════════════════════════════════════════════


# ══════════════════════════════════════════════════════════════════════════════
# POST /download-schedule-preview
# Generate schedule in memory and return as Excel download — NO disk writes
# ══════════════════════════════════════════════════════════════════════════════

@router.post("/download-schedule-preview")
async def download_schedule_preview(request: GenerateScheduleRequest):
    """
    Generate the PM schedule and return the Excel file immediately as a download.

    • Does NOT modify pm_data.xlsx or pm_scheduled.xlsx on disk.
    • Works for BOTH local and Google Sheets (online) sources.
    • Preserves all original cell data; only adds √ marks to PLAN rows.
    • Returns a .xlsx file with filename  pm_schedule_<MONTH>_<YEAR>.xlsx
    """
    online_cfg = _load_online_cfg()
    online     = bool(online_cfg.get("connected"))

    rows: list = []

    # ── Determine source ──────────────────────────────────────────────────────
    if online:
        logger.info("download_schedule_preview: ONLINE source")
        target_sheet   = request.sheet_name
        all_worksheets = _get_all_online_worksheets(online_cfg)
        if not all_worksheets:
            all_worksheets = [online_cfg.get("active_worksheet", "Sheet1")]

        try:
            rows, active_title, _gid = _fetch_online_rows(online_cfg, target_sheet)
        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(503, f"Failed to fetch from Google Sheets: {e}")

        target_sheet = active_title
        try:
            cal = parse_calendar_from_rows(rows, sheet_name=target_sheet)
        except Exception as e:
            raise HTTPException(422, f"Cannot parse Google Sheets as PM calendar: {e}")

    else:
        if not os.path.exists(EXCEL_FILE):
            raise HTTPException(
                404,
                "No Excel file uploaded yet. "
                "Upload via the Upload tab or connect Google Sheets.",
            )
        config       = load_source_config()
        sheets       = get_all_sheet_names(EXCEL_FILE)
        target_sheet = request.sheet_name or get_active_sheet(config, sheets)
        if not target_sheet or target_sheet not in sheets:
            raise HTTPException(400, f"Sheet '{target_sheet}' not found. Available: {sheets}")
        try:
            cal = parse_calendar_excel(EXCEL_FILE, target_sheet)
        except Exception as e:
            raise HTTPException(422, f"Cannot parse sheet '{target_sheet}': {e}")
        # Read raw rows for workbook building
        import openpyxl as _opxl
        _wb_src = _opxl.load_workbook(EXCEL_FILE)
        _ws_src = _wb_src[target_sheet] if target_sheet in _wb_src.sheetnames else _wb_src.active
        rows = [[cell.value for cell in row] for row in _ws_src.iter_rows()]

    # ── Extract meta ──────────────────────────────────────────────────────────
    plan_rows   = cal.get("plan_rows", {})
    day_col_map = cal.get("day_col_map", {})
    month       = cal["month"]
    year        = cal["year"]
    month_days  = get_month_days(year, month)

    crane_keys = list(plan_rows.keys())
    if not crane_keys:
        raise HTTPException(422, f"No PLAN rows found in '{target_sheet}'.")

    # ── Generate schedule ─────────────────────────────────────────────────────
    schedule = generate_pm_schedule(
        crane_list         = crane_keys,
        month_days         = month_days,
        critical_count     = request.critical_count,
        critical_freq      = request.critical_freq,
        normal_freq        = request.normal_freq,
        max_cranes_per_day = request.max_cranes_per_day,
        custom_critical    = request.custom_critical,
    )

    # ── Build workbook in memory from source rows ─────────────────────────────
    wb = _rows_to_openpyxl_workbook(rows, target_sheet)
    ws = wb[target_sheet] if target_sheet in wb.sheetnames else wb.active

    # ── Apply √ ticks to PLAN rows ────────────────────────────────────────────
    cells_written = _apply_schedule_ticks_to_workbook(
        ws=ws, schedule=schedule, day_col_map=day_col_map, plan_rows=plan_rows,
    )
    logger.info(
        f"download_schedule_preview: {cells_written} √ ticks written "
        f"(sheet='{target_sheet}', {month}/{year})"
    )

    # ── Stream back as .xlsx ──────────────────────────────────────────────────
    import calendar as _cal_mod
    month_name = _cal_mod.month_name[month]
    filename   = f"pm_schedule_{month_name}_{year}.xlsx"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@router.get("/download-scheduled")

async def download_scheduled():
    """
    Download the last schedule-applied Excel file (pm_scheduled.xlsx).
    Created after a successful apply=True call to /generate-schedule.
    """
    if not os.path.exists(SCHEDULED_FILE):
        raise HTTPException(
            status_code=404,
            detail=(
                "No scheduled Excel file found. "
                "Generate and apply a schedule first via the Scheduler tab."
            ),
        )
    return FileResponse(
        path=SCHEDULED_FILE,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="pm_scheduled.xlsx",
        headers={"Content-Disposition": "attachment; filename=pm_scheduled.xlsx"},
    )


# ══════════════════════════════════════════════════════════════════════════════
# GET /download-excel   — the ORIGINAL source file (unmodified by scheduler)
# ══════════════════════════════════════════════════════════════════════════════

@router.get("/download-excel")
async def download_excel():
    """
    Download the original PM Excel file exactly as uploaded / connected.

    • Local mode  : serves pm_data.xlsx from disk.
    • Online mode : fetches active worksheet CSV from Google Sheets → .xlsx.
    """
    online_cfg = _load_online_cfg()
    online     = bool(online_cfg.get("connected"))

    if online:
        try:
            rows, active_title, _ = _fetch_online_rows(online_cfg)
        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(status_code=503, detail=f"Failed to fetch from Google Sheets: {e}")

        wb    = _rows_to_openpyxl_workbook(rows, active_title)
        buf   = io.BytesIO()
        wb.save(buf)
        buf.seek(0)

        label    = online_cfg.get("label", "google_sheets").replace(" ", "_")
        filename = f"{label}_{active_title}.xlsx"

        return StreamingResponse(
            buf,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"},
        )

    # Local
    if not os.path.exists(EXCEL_FILE):
        raise HTTPException(status_code=404, detail="No Excel file found on server.")

    config   = load_source_config()
    filename = config.get("label", "pm_data").replace("Local: ", "").strip()
    if not filename.lower().endswith(".xlsx"):
        filename = "pm_data.xlsx"

    return FileResponse(
        path=EXCEL_FILE,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=filename,
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )
