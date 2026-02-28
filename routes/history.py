"""
routes/history.py
-----------------
Endpoint that returns ALL PM records (Completed, Pending, Overdue) from the
active sheet so that History tab shows the full audit picture.

  GET /get-history

Record fields returned:
  id, PM_ID, Equipment_Name, SL_NO, Crane_No, Location,
  PM_Task, Due_Date, Completed_On, Completed_By, Comment,
  Status, Act_Value, Sheet_Name, action, timestamp, Day, Month, Year
"""

import os
import logging
import openpyxl

from fastapi   import APIRouter, HTTPException
from datetime  import datetime, date
from typing    import Dict, Tuple

from config          import EXCEL_FILE, load_source_config
from excel_utils     import get_all_sheet_names, get_active_sheet, detect_excel_format
from calendar_parser import parse_calendar_excel, classify_act_value, make_pm_id
from task_fetcher    import clean_df, parse_due_dates

logger = logging.getLogger(__name__)
router = APIRouter()


# ── Helpers ────────────────────────────────────────────────────────────────────

def _parse_cell_comment(raw: str) -> Dict[str, str]:
    """
    Extract completed_by, completed_on, comment from an openpyxl cell note.
    The note format written by update_calendar_excel:
        Code: √
        Completed by: John
        Date: 2025-06-01
        Comment: Checked all filters
    """
    meta: Dict[str, str] = {"completed_by": "", "completed_on": "", "comment": ""}
    for line in (raw or "").splitlines():
        ll = line.lower().strip()
        if ll.startswith("completed by:"):
            meta["completed_by"] = line.split(":", 1)[1].strip()
        elif ll.startswith("date:"):
            meta["completed_on"] = line.split(":", 1)[1].strip()
        elif ll.startswith("comment:"):
            meta["comment"] = line.split(":", 1)[1].strip()
    return meta


def _status_for_day(act_val: str, day_num: int, today_day: int) -> str:
    """
    Derive the display status for a PLAN row that has been read.
    - If ACT value is a completion code → Completed
    - If day is in the past (< today) → Overdue
    - Otherwise → Pending
    """
    raw = classify_act_value(act_val)
    if raw == "Completed":
        return "Completed"
    if day_num < today_day:
        return "Overdue"
    return "Pending"


# ── Route ──────────────────────────────────────────────────────────────────────

@router.get("/get-history")
async def get_history():
    """
    Return ALL PM records (Completed + Pending + Overdue) from the active sheet.

    For calendar format
    -------------------
    - Iterates every equipment's PLAN row.
    - For each day that has a PLAN value, yields one record regardless of ACT.
    - Status is derived from ACT value + day vs today comparison.
    - Reads openpyxl cell comment to recover Completed_By, Completed_On, Comment.

    For standard format
    -------------------
    - Returns ALL rows (not just Completed).
    """
    if not os.path.exists(EXCEL_FILE):
        raise HTTPException(status_code=404, detail="No Excel file found.")

    config       = load_source_config()
    sheets       = get_all_sheet_names(EXCEL_FILE)
    active       = get_active_sheet(config, sheets)
    excel_format = detect_excel_format(EXCEL_FILE, active)

    records = []
    idx     = 0

    today_day = date.today().day        # e.g. 15
    today_str = date.today().isoformat()  # e.g. "2025-06-15"

    # ── Calendar format ────────────────────────────────────────────────────────
    if excel_format == "calendar":
        try:
            cal         = parse_calendar_excel(EXCEL_FILE, active)
            plan_rows   = cal.get("plan_rows",  {})
            act_rows    = cal.get("act_rows",   {})
            day_cols    = sorted(cal.get("day_columns", []))
            month       = cal["month"]
            year        = cal["year"]
            day_col_map = cal.get("day_col_map", {})

            # ── Read ALL cell comments from ACT rows via openpyxl ─────────────
            # key: (excel_row_1based, excel_col_1based) → parsed meta dict
            cell_meta: Dict[Tuple[int, int], Dict[str, str]] = {}

            try:
                wb_read = openpyxl.load_workbook(
                    EXCEL_FILE, read_only=False, data_only=False
                )
                ws_read = (
                    wb_read[active]
                    if active and active in wb_read.sheetnames
                    else wb_read.active
                )

                for equip_key_m, act_row_m in act_rows.items():
                    act_ri = act_row_m.get("row_index", -1)
                    if act_ri < 0:
                        continue
                    excel_row_m = act_ri + 1          # 1-based

                    for day_num_m, col_idx_m in day_col_map.items():
                        excel_col_m = col_idx_m + 1   # 1-based
                        cell_obj    = ws_read.cell(
                            row=excel_row_m, column=excel_col_m
                        )
                        if cell_obj.comment and cell_obj.comment.text:
                            parsed = _parse_cell_comment(cell_obj.comment.text)
                            cell_meta[(excel_row_m, excel_col_m)] = parsed

                wb_read.close()
            except Exception as ce:
                logger.warning(f"Could not read cell comments: {ce}")

            # ── Build one record per (equipment, planned-day) ─────────────────
            for equip_key in cal.get("equipment_list", []):
                plan_row = plan_rows.get(equip_key, {})
                act_row  = act_rows.get(equip_key,  {})

                crane_no = plan_row.get("crane_no", "") if plan_row else ""
                location = plan_row.get("location", "") if plan_row else ""
                sl_no    = plan_row.get("sl_no",    "") if plan_row else ""

                for day_num in day_cols:
                    plan_val = (
                        plan_row.get("days", {}).get(day_num, "")
                        if plan_row else ""
                    )
                    # Only emit rows that have a PLAN value
                    if not str(plan_val).strip():
                        continue

                    act_val  = (
                        act_row.get("days", {}).get(day_num, "")
                        if act_row else ""
                    )

                    # ── Status ────────────────────────────────────────────────
                    status = _status_for_day(act_val, day_num, today_day)

                    # ── Cell comment meta (completed_by / completed_on / comment)
                    act_ri      = act_row.get("row_index", -1) if act_row else -1
                    day_col_idx = day_col_map.get(day_num, -1)
                    excel_row   = act_ri + 1
                    excel_col   = day_col_idx + 1
                    meta        = cell_meta.get((excel_row, excel_col), {})

                    completed_by  = meta.get("completed_by",  "")
                    completed_on  = meta.get("completed_on",  "")
                    user_comment  = meta.get("comment",        "")

                    # If no comment date found but status is Completed, fall back
                    # to today's date (edge case where comment wasn't written)
                    if status == "Completed" and not completed_on:
                        completed_on = today_str

                    due_date_str = (
                        f"{year}-{month:02d}-{day_num:02d}"
                    )
                    pm_id = make_pm_id(crane_no or equip_key, year, month, day_num)

                    records.append({
                        "id":             f"H-{idx}",
                        "PM_ID":          pm_id,
                        "Equipment_Name": equip_key,
                        "SL_NO":          str(sl_no)   if sl_no   else "",
                        "Crane_No":       str(crane_no) if crane_no else "",
                        "Location":       str(location) if location else "",
                        "PM_Task":        f"Preventive Maintenance — {crane_no or equip_key}",
                        "Due_Date":       due_date_str,
                        "Completed_On":   completed_on,
                        "Completed_By":   completed_by,
                        "Comment":        user_comment,
                        "Status":         status,
                        "Act_Value":      str(act_val).strip() if act_val else "",
                        "Sheet_Name":     active or "",
                        "action":         (
                            "Task Completed"  if status == "Completed" else
                            "Task Overdue"    if status == "Overdue"   else
                            "Task Pending"
                        ),
                        "timestamp": (
                            f"{completed_on}T00:00:00"
                            if completed_on else
                            f"{due_date_str}T00:00:00"
                        ),
                        "Day":   day_num,
                        "Month": month,
                        "Year":  year,
                    })
                    idx += 1

        except Exception as e:
            logger.error(f"History parse error (calendar): {e}", exc_info=True)

    # ── Standard format ────────────────────────────────────────────────────────
    else:
        import pandas as pd
        from typing import Any

        kw: Dict[str, Any] = dict(dtype=str, engine="openpyxl")
        if active:
            kw["sheet_name"] = active

        try:
            df = pd.read_excel(EXCEL_FILE, **kw)
            df = clean_df(df)
            df = parse_due_dates(df)

            for i, row in df.iterrows():
                status   = str(row.get("Status", "Pending")).strip()
                due_date = str(row.get("Due_Date", "")).strip()
                comp_on  = str(row.get("Completed_On", "")).strip()

                # Re-compute overdue for standard rows
                if status.lower() == "pending":
                    try:
                        due_dt = datetime.strptime(due_date, "%Y-%m-%d").date()
                        if due_dt < date.today():
                            status = "Overdue"
                    except Exception:
                        pass

                records.append({
                    "id":             f"H-{i}",
                    "PM_ID":          str(row.get("PM_ID",          "")),
                    "Equipment_Name": str(row.get("Equipment_Name", "")),
                    "SL_NO":          "",
                    "Crane_No":       str(row.get("Equipment_Name", "")),
                    "Location":       "",
                    "PM_Task":        str(row.get("PM_Task",        "")),
                    "Due_Date":       due_date,
                    "Completed_On":   comp_on if comp_on not in ("", "nan", "NaT") else "",
                    "Completed_By":   str(row.get("Completed_By",   "")),
                    "Comment":        str(row.get("Comment",        "")),
                    "Status":         status,
                    "Act_Value":      "",
                    "Sheet_Name":     active or "",
                    "action":         (
                        "Task Completed" if status == "Completed" else
                        "Task Overdue"   if status == "Overdue"   else
                        "Task Pending"
                    ),
                    "timestamp": (
                        f"{comp_on}T00:00:00"
                        if comp_on and comp_on not in ("nan", "NaT", "")
                        else f"{due_date}T00:00:00"
                        if due_date else
                        datetime.now().isoformat()
                    ),
                })
        except Exception as e:
            logger.error(f"History parse error (standard): {e}", exc_info=True)

    # ── Sort: Completed first, then Overdue, then Pending; then by date desc ──
    status_order = {"Completed": 0, "Overdue": 1, "Pending": 2}
    records.sort(
        key=lambda r: (
            status_order.get(r["Status"], 3),
            r.get("Due_Date", ""),
        )
    )

    total_completed = sum(1 for r in records if r["Status"] == "Completed")
    total_overdue   = sum(1 for r in records if r["Status"] == "Overdue")
    total_pending   = sum(1 for r in records if r["Status"] == "Pending")

    return {
        "data":            records,
        "total":           len(records),
        "total_completed": total_completed,
        "total_overdue":   total_overdue,
        "total_pending":   total_pending,
        "has_data":        len(records) > 0,
        "sheet_name":      active,
    }
