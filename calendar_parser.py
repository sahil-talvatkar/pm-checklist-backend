"""
calendar_parser.py
------------------
Parses the calendar-style Excel sheet format:

  SL.NO | CRANE NO | LOCATION | DAY  | 1 | 2 | 3 | ... | 28/30/31
                               | DATE |                          <- date-number header row
  1     | BC-1     | Bay-A    | PLAN | √ |   | √ | ...          <- planned days
                               | ACT  |   | M |   | ...          <- actual completions

Exports:
  parse_calendar_excel()     – full parse returning plan/act rows + today/overdue tasks
  classify_act_value()       – maps ACT cell value → Pending / Completed / Overdue
  make_pm_id()               – builds a unique PM_ID string
  _build_calendar_matrix()   – reshapes parse result into the UI-friendly grid
"""

import io
import re
import logging
import pandas as pd
from datetime import date
from typing import Optional, List, Dict, Any

from config import COL_SL_NO, COL_CRANE_NO, COL_LOCATION, COL_DAY, COL_DATES_START

logger = logging.getLogger(__name__)


# ── ACT value classifier ───────────────────────────────────────────────────────

def classify_act_value(act_val: str) -> str:
    """
    Map a raw ACT cell value to one of three statuses:
      '√' or '√/N' → 'Completed'
      ''            → 'Pending'
      anything else → 'Overdue'  (M, L.N, W, BD, etc.)
    """
    v = act_val.strip() if act_val else ""
    if not v or v.lower() in ("nan", "none"):
        return "Pending"
    if v.startswith("√"):
        return "Completed"
    return "Overdue"


# ── PM ID builder ──────────────────────────────────────────────────────────────

def make_pm_id(identifier: str, year: int, month: int, day: int) -> str:
    """Build a unique PM identifier string from equipment name + date."""
    clean = re.sub(r"[^A-Za-z0-9\-]", "-", identifier)[:20].strip("-")
    return f"PM-{clean}-{year}{month:02d}{day:02d}"


# ── Main calendar parser ───────────────────────────────────────────────────────

def parse_calendar_excel(
    source, sheet_name: Optional[str] = None
) -> Dict[str, Any]:
    """
    Parse the calendar-style Excel sheet.

    Parameters
    ----------
    source     : file path (str) or BytesIO / bytes buffer
    sheet_name : name of the sheet to parse (None = first sheet)

    Returns
    -------
    A dict containing:
      format, equipment_list, day_columns, day_col_map,
      data_rows, plan_rows, act_rows,
      today_tasks, overdue_tasks, all_tasks,
      month, year, today_day, date_row_idx, day_col_idx, sheet_name
    """
    # ── Read raw DataFrame ──────────────────────────────────────────────────
    try:
        kwargs: Dict[str, Any] = dict(header=None, dtype=str, engine="openpyxl")
        if sheet_name:
            kwargs["sheet_name"] = sheet_name

        if isinstance(source, (bytes, bytearray, io.BytesIO)):
            buf = source if isinstance(source, io.BytesIO) else io.BytesIO(source)
            buf.seek(0)
            df = pd.read_excel(buf, **kwargs)
        else:
            df = pd.read_excel(source, **kwargs)
    except Exception as e:
        raise ValueError(f"Could not read sheet '{sheet_name}': {e}")

    df = df.fillna("").astype(str)
    total_rows, total_cols = df.shape
    logger.info(f"Calendar parse: sheet='{sheet_name}', {total_rows}R × {total_cols}C")

    # ── Locate the DAY column ───────────────────────────────────────────────
    day_col_idx = COL_DAY
    for ri in range(min(5, total_rows)):
        for ci in range(min(6, total_cols)):
            if df.iloc[ri, ci].strip().upper() == "DAY":
                day_col_idx = ci
                break

    # ── Locate the DATE row → build day-number → column-index map ──────────
    date_row_idx = None
    day_col_map: Dict[int, int] = {}

    for ri in range(min(5, total_rows)):
        if df.iloc[ri, day_col_idx].strip().upper() == "DATE":
            date_row_idx = ri
            for ci in range(day_col_idx + 1, total_cols):
                try:
                    n = int(float(df.iloc[ri, ci].strip()))
                    if 1 <= n <= 31:
                        day_col_map[n] = ci
                except (ValueError, TypeError):
                    pass
            break

    # Fallback: find the row with the most valid day numbers
    if not day_col_map:
        best_row, best_count = None, 0
        for ri in range(min(5, total_rows)):
            count, temp_map = 0, {}
            for ci in range(day_col_idx + 1, total_cols):
                try:
                    n = int(float(df.iloc[ri, ci].strip()))
                    if 1 <= n <= 31:
                        count += 1
                        temp_map[n] = ci
                except (ValueError, TypeError):
                    pass
            if count > best_count:
                best_count, best_row, day_col_map = count, ri, temp_map
        if best_row is not None:
            date_row_idx = best_row

    if not day_col_map:
        raise ValueError(
            f"Could not find day-number columns in sheet '{sheet_name}'. "
            "Expected a row with 'DATE' in the DAY column and numbers 1–28 after it."
        )

    # ── Parse PLAN / ACT rows ───────────────────────────────────────────────
    data_start = (date_row_idx + 1) if date_row_idx is not None else 2
    data_rows: List[Dict] = []
    current_sl_no = current_crane_no = current_location = ""

    for ri in range(data_start, total_rows):
        row = df.iloc[ri]

        def _cell(col_idx: int) -> str:
            val = str(row.iloc[col_idx]).strip() if total_cols > col_idx else ""
            return "" if val.lower() in ("nan", "none", "") else val

        sl_no_val    = _cell(COL_SL_NO)
        crane_no_val = _cell(COL_CRANE_NO)
        location_val = _cell(COL_LOCATION)
        day_type     = _cell(day_col_idx).upper()

        if not day_type or day_type in ("NAN", "NONE"):
            if sl_no_val or crane_no_val or location_val:
                current_sl_no    = sl_no_val    or current_sl_no
                current_crane_no = crane_no_val or current_crane_no
                current_location = location_val or current_location
            continue

        if sl_no_val:    current_sl_no    = sl_no_val
        if crane_no_val: current_crane_no = crane_no_val
        if location_val: current_location = location_val

        if day_type not in ("PLAN", "ACT"):
            continue

        day_values: Dict[int, str] = {}
        for day_num, ci in day_col_map.items():
            val = str(row.iloc[ci]).strip() if ci < total_cols else ""
            val = "" if val.lower() in ("nan", "none") else val
            day_values[day_num] = val

        data_rows.append({
            "sl_no":     current_sl_no,
            "crane_no":  current_crane_no,
            "location":  current_location,
            "type":      day_type,
            "days":      day_values,
            "row_index": ri,
        })

    logger.info(f"Parsed {len(data_rows)} PLAN/ACT rows from sheet '{sheet_name}'")

    # ── Build plan_rows / act_rows keyed by equipment name ─────────────────
    def _equip_key(row: dict) -> str:
        parts = []
        if row["crane_no"]: parts.append(row["crane_no"])
        if row["location"]: parts.append(row["location"])
        if not parts and row["sl_no"]: parts.append(f"SL-{row['sl_no']}")
        return " | ".join(parts) if parts else f"Row-{row['row_index']}"

    plan_rows: Dict[str, dict] = {}
    act_rows:  Dict[str, dict] = {}
    for row in data_rows:
        key = _equip_key(row)
        if row["type"] == "PLAN":
            plan_rows[key] = row
        else:
            act_rows[key] = row

    equipment_list = list(plan_rows.keys())

    # ── Build today's & overdue task lists ──────────────────────────────────
    today     = date.today()
    month     = today.month
    year      = today.year
    day_today = today.day

    today_tasks:   List[Dict] = []
    overdue_tasks: List[Dict] = []

    for equip_key, plan_row in plan_rows.items():
        act_row  = act_rows.get(equip_key, {})
        crane_no = plan_row.get("crane_no", "")
        location = plan_row.get("location", "")
        sl_no    = plan_row.get("sl_no", "")

        # ── Today's task ────────────────────────────────────────────────────
        plan_val_today = plan_row["days"].get(day_today, "")
        act_val_today  = act_row.get("days", {}).get(day_today, "") if act_row else ""
        is_planned_today = bool(
            plan_val_today.strip()
            and plan_val_today.lower() not in ("nan", "none")
        )

        if is_planned_today:
            status = classify_act_value(act_val_today)
            pm_id  = make_pm_id(crane_no or location or sl_no, year, month, day_today)
            today_tasks.append({
                "PM_ID":          pm_id,
                "Equipment_Name": equip_key,
                "SL_NO":          sl_no,
                "Crane_No":       crane_no,
                "Location":       location,
                "PM_Task":        f"Preventive Maintenance — {crane_no or equip_key}",
                "Due_Date":       f"{year}-{month:02d}-{day_today:02d}",
                "Status":         status,
                "Completed_By":   "",
                "Completed_On":   "",
                "Comment":        "",
                "Plan_Value":     plan_val_today,
                "Act_Value":      act_val_today,
                "Day":            day_today,
                "Month":          month,
                "Year":           year,
                "Row_Index":      plan_row["row_index"],
                "Act_Row_Index":  act_row.get("row_index", -1) if act_row else -1,
                "Day_Col_Index":  day_col_map.get(day_today, -1),
                "Sheet_Name":     sheet_name,
            })

        # ── Overdue tasks (past days, not completed) ────────────────────────
        for day_num in sorted(day_col_map.keys()):
            if day_num >= day_today:
                continue
            plan_val = plan_row["days"].get(day_num, "")
            if not plan_val.strip() or plan_val.lower() in ("nan", "none"):
                continue
            act_val = act_row.get("days", {}).get(day_num, "") if act_row else ""
            if classify_act_value(act_val) == "Completed":
                continue
            pm_id = make_pm_id(crane_no or location or sl_no, year, month, day_num)
            overdue_tasks.append({
                "PM_ID":          pm_id,
                "Equipment_Name": equip_key,
                "SL_NO":          sl_no,
                "Crane_No":       crane_no,
                "Location":       location,
                "PM_Task":        f"Preventive Maintenance — {crane_no or equip_key}",
                "Due_Date":       f"{year}-{month:02d}-{day_num:02d}",
                "Status":         "Overdue",
                "Completed_By":   "",
                "Completed_On":   "",
                "Comment":        "",
                "Plan_Value":     plan_val,
                "Act_Value":      act_val,
                "Day":            day_num,
                "Month":          month,
                "Year":           year,
                "Row_Index":      plan_row["row_index"],
                "Act_Row_Index":  act_row.get("row_index", -1) if act_row else -1,
                "Day_Col_Index":  day_col_map.get(day_num, -1),
                "Sheet_Name":     sheet_name,
            })

    return {
        "format":         "calendar",
        "equipment_list": equipment_list,
        "day_columns":    sorted(day_col_map.keys()),
        "day_col_map":    day_col_map,
        "data_rows":      data_rows,
        "plan_rows":      plan_rows,
        "act_rows":       act_rows,
        "today_tasks":    today_tasks,
        "overdue_tasks":  overdue_tasks,
        "all_tasks":      today_tasks + overdue_tasks,
        "month":          month,
        "year":           year,
        "today_day":      day_today,
        "date_row_idx":   date_row_idx,
        "day_col_idx":    day_col_idx,
        "sheet_name":     sheet_name,
    }


# ── Calendar matrix builder (used by the UI grid endpoint) ─────────────────────

def build_calendar_matrix(cal: dict) -> dict:
    """
    Reshape the raw parse result into the UI-friendly calendar grid.

    Each equipment gets a list of day-cells:
      { day, plan, act, is_planned, status }

    Past days that were planned but have no ACT value are marked 'Overdue'
    (not just 'Pending'), so overdue counters work correctly on the frontend.
    """
    plan_rows  = cal.get("plan_rows", {})
    act_rows   = cal.get("act_rows",  {})
    day_cols   = sorted(cal.get("day_columns", []))
    today_day  = cal.get("today_day", date.today().day)

    calendar_matrix = []
    for equip_key in cal.get("equipment_list", []):
        plan_row = plan_rows.get(equip_key, {})
        act_row  = act_rows.get(equip_key,  {})
        days_data = []

        for day_num in day_cols:
            plan_val = plan_row.get("days", {}).get(day_num, "") if plan_row else ""
            act_val  = act_row.get("days",  {}).get(day_num, "") if act_row  else ""
            is_planned = bool(
                plan_val.strip() and plan_val.lower() not in ("nan", "none")
            )

            if not is_planned:
                status = "N/A"
            else:
                raw_status = classify_act_value(act_val)
                # Past day + planned + no ACT → Overdue
                status = (
                    "Overdue"
                    if raw_status == "Pending" and day_num < today_day
                    else raw_status
                )

            days_data.append({
                "day":        day_num,
                "plan":       plan_val,
                "act":        act_val,
                "is_planned": is_planned,
                "status":     status,
            })

        calendar_matrix.append({
            "equipment": equip_key,
            "sl_no":     plan_row.get("sl_no",    "") if plan_row else "",
            "crane_no":  plan_row.get("crane_no", "") if plan_row else "",
            "location":  plan_row.get("location", "") if plan_row else "",
            "days":      days_data,
        })

    return {
        "calendar_matrix": calendar_matrix,
        "equipment_list":  cal.get("equipment_list", []),
        "day_columns":     day_cols,
        "month":           cal.get("month"),
        "year":            cal.get("year"),
        "today_day":       today_day,
        "has_data":        len(calendar_matrix) > 0,
        "sheet_name":      cal.get("sheet_name"),
    }


# ── Google Sheets rows parser (list-of-lists input) ────────────────────────────

def parse_calendar_from_rows(
    rows: List[List[Any]],
    sheet_name: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Parse a calendar-style PM sheet from a list-of-lists.

    This is the Google Sheets variant of parse_calendar_excel().
    Instead of reading from a file it accepts the raw rows returned by
    gspread's get_all_values() (list of string lists).

    Parameters
    ----------
    rows       : list of rows, each row is a list of cell values (strings)
    sheet_name : optional label for logging / result dict

    Returns
    -------
    Same dict structure as parse_calendar_excel().
    """
    if not rows:
        raise ValueError("Google Sheets returned 0 rows — the worksheet appears to be empty.")

    # Normalise: ensure every row is padded to the same length and all strings
    total_cols = max(len(r) for r in rows)
    norm: List[List[str]] = []
    for r in rows:
        padded = list(r) + [""] * (total_cols - len(r))
        norm.append([str(v).strip() if v is not None else "" for v in padded])

    total_rows = len(norm)

    def _cell(ri: int, ci: int) -> str:
        try:
            v = norm[ri][ci]
            return "" if v.lower() in ("nan", "none") else v
        except IndexError:
            return ""

    # ── Locate DAY column ───────────────────────────────────────────────────
    day_col_idx = COL_DAY
    for ri in range(min(5, total_rows)):
        for ci in range(min(6, total_cols)):
            if _cell(ri, ci).upper() == "DAY":
                day_col_idx = ci
                break

    # ── Locate DATE row → day_col_map ──────────────────────────────────────
    date_row_idx = None
    day_col_map: Dict[int, int] = {}

    for ri in range(min(5, total_rows)):
        if _cell(ri, day_col_idx).upper() == "DATE":
            date_row_idx = ri
            for ci in range(day_col_idx + 1, total_cols):
                try:
                    v = _cell(ri, ci)
                    n = int(float(v)) if v else 0
                    if 1 <= n <= 31:
                        day_col_map[n] = ci
                except (ValueError, TypeError):
                    pass
            break

    if not day_col_map:
        # fallback: find row with most day numbers
        best_row, best_count = None, 0
        for ri in range(min(5, total_rows)):
            count, temp_map = 0, {}
            for ci in range(day_col_idx + 1, total_cols):
                try:
                    v = _cell(ri, ci)
                    n = int(float(v)) if v else 0
                    if 1 <= n <= 31:
                        count += 1
                        temp_map[n] = ci
                except (ValueError, TypeError):
                    pass
            if count > best_count:
                best_count, best_row, day_col_map = count, ri, temp_map
        if best_row is not None:
            date_row_idx = best_row

    if not day_col_map:
        raise ValueError(
            "Could not locate day-number columns. "
            "Expected a row with 'DATE' in the DAY column and numbers 1–31 after it."
        )

    # ── Parse PLAN / ACT rows ───────────────────────────────────────────────
    data_start = (date_row_idx + 1) if date_row_idx is not None else 2
    data_rows: List[Dict] = []
    current_sl_no = current_crane_no = current_location = ""

    for ri in range(data_start, total_rows):
        sl_no_val    = _cell(ri, COL_SL_NO)
        crane_no_val = _cell(ri, COL_CRANE_NO)
        location_val = _cell(ri, COL_LOCATION)
        day_type     = _cell(ri, day_col_idx).upper()

        if not day_type or day_type in ("NAN", "NONE"):
            if sl_no_val or crane_no_val or location_val:
                current_sl_no    = sl_no_val    or current_sl_no
                current_crane_no = crane_no_val or current_crane_no
                current_location = location_val or current_location
            continue

        if sl_no_val:    current_sl_no    = sl_no_val
        if crane_no_val: current_crane_no = crane_no_val
        if location_val: current_location = location_val

        if day_type not in ("PLAN", "ACT"):
            continue

        day_values: Dict[int, str] = {}
        for day_num, ci in day_col_map.items():
            v = _cell(ri, ci)
            day_values[day_num] = v

        data_rows.append({
            "sl_no":     current_sl_no,
            "crane_no":  current_crane_no,
            "location":  current_location,
            "type":      day_type,
            "days":      day_values,
            "row_index": ri,
        })

    logger.info(
        f"parse_calendar_from_rows: {len(data_rows)} PLAN/ACT rows "
        f"from '{sheet_name}' ({total_rows} raw rows)"
    )

    # ── Build plan_rows / act_rows ──────────────────────────────────────────
    def _equip_key(row: dict) -> str:
        parts = []
        if row["crane_no"]: parts.append(row["crane_no"])
        if row["location"]: parts.append(row["location"])
        if not parts and row["sl_no"]: parts.append(f"SL-{row['sl_no']}")
        return " | ".join(parts) if parts else f"Row-{row['row_index']}"

    plan_rows: Dict[str, dict] = {}
    act_rows:  Dict[str, dict] = {}
    for row in data_rows:
        key = _equip_key(row)
        if row["type"] == "PLAN":
            plan_rows[key] = row
        else:
            act_rows[key] = row

    equipment_list = list(plan_rows.keys())

    today     = date.today()
    month     = today.month
    year      = today.year
    day_today = today.day

    today_tasks:   List[Dict] = []
    overdue_tasks: List[Dict] = []

    for equip_key, plan_row in plan_rows.items():
        act_row  = act_rows.get(equip_key, {})
        crane_no = plan_row.get("crane_no", "")
        location = plan_row.get("location", "")
        sl_no    = plan_row.get("sl_no", "")

        plan_val_today = plan_row["days"].get(day_today, "")
        act_val_today  = act_row.get("days", {}).get(day_today, "") if act_row else ""
        is_planned_today = bool(plan_val_today.strip() and plan_val_today.lower() not in ("nan", "none"))

        if is_planned_today:
            status = classify_act_value(act_val_today)
            pm_id  = make_pm_id(crane_no or location or sl_no, year, month, day_today)
            today_tasks.append({
                "PM_ID":          pm_id,
                "Equipment_Name": equip_key,
                "SL_NO":          sl_no,
                "Crane_No":       crane_no,
                "Location":       location,
                "PM_Task":        f"Preventive Maintenance — {crane_no or equip_key}",
                "Due_Date":       f"{year}-{month:02d}-{day_today:02d}",
                "Status":         status,
                "Completed_By":   "",
                "Completed_On":   "",
                "Comment":        "",
                "Plan_Value":     plan_val_today,
                "Act_Value":      act_val_today,
                "Day":            day_today,
                "Month":          month,
                "Year":           year,
                "Row_Index":      plan_row["row_index"],
                "Act_Row_Index":  act_row.get("row_index", -1) if act_row else -1,
                "Day_Col_Index":  day_col_map.get(day_today, -1),
                "Sheet_Name":     sheet_name,
            })

        for day_num in sorted(day_col_map.keys()):
            if day_num >= day_today:
                continue
            plan_val = plan_row["days"].get(day_num, "")
            if not plan_val.strip() or plan_val.lower() in ("nan", "none"):
                continue
            act_val = act_row.get("days", {}).get(day_num, "") if act_row else ""
            if classify_act_value(act_val) == "Completed":
                continue
            pm_id = make_pm_id(crane_no or location or sl_no, year, month, day_num)
            overdue_tasks.append({
                "PM_ID":          pm_id,
                "Equipment_Name": equip_key,
                "SL_NO":          sl_no,
                "Crane_No":       crane_no,
                "Location":       location,
                "PM_Task":        f"Preventive Maintenance — {crane_no or equip_key}",
                "Due_Date":       f"{year}-{month:02d}-{day_num:02d}",
                "Status":         "Overdue",
                "Completed_By":   "",
                "Completed_On":   "",
                "Comment":        "",
                "Plan_Value":     plan_val,
                "Act_Value":      act_val,
                "Day":            day_num,
                "Month":          month,
                "Year":           year,
                "Row_Index":      plan_row["row_index"],
                "Act_Row_Index":  act_row.get("row_index", -1) if act_row else -1,
                "Day_Col_Index":  day_col_map.get(day_num, -1),
                "Sheet_Name":     sheet_name,
            })

    return {
        "format":         "calendar",
        "equipment_list": equipment_list,
        "day_columns":    sorted(day_col_map.keys()),
        "day_col_map":    day_col_map,
        "data_rows":      data_rows,
        "plan_rows":      plan_rows,
        "act_rows":       act_rows,
        "today_tasks":    today_tasks,
        "overdue_tasks":  overdue_tasks,
        "all_tasks":      today_tasks + overdue_tasks,
        "month":          month,
        "year":           year,
        "today_day":      day_today,
        "date_row_idx":   date_row_idx,
        "day_col_idx":    day_col_idx,
        "sheet_name":     sheet_name,
    }
