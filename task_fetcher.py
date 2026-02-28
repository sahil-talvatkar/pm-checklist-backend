"""
task_fetcher.py
---------------
High-level task fetching layer.

  get_tasks_smart()  – auto-detects format and returns today's + overdue tasks
  clean_df()         – strips whitespace from a standard-format DataFrame
  parse_due_dates()  – normalises the Due_Date column to ISO-8601 strings
"""

import io
import logging
import pandas as pd
from datetime import date
from typing   import Optional, Dict, Any

from excel_utils      import detect_excel_format
from calendar_parser  import parse_calendar_excel

logger = logging.getLogger(__name__)


# ── Standard DataFrame helpers ─────────────────────────────────────────────────

def clean_df(df: pd.DataFrame) -> pd.DataFrame:
    """Fill NaN values and strip whitespace from column names."""
    df = df.fillna("")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def parse_due_dates(df: pd.DataFrame) -> pd.DataFrame:
    """Convert Due_Date column to 'YYYY-MM-DD' strings (errors → empty string)."""
    df = df.copy()
    df["Due_Date"] = (
        pd.to_datetime(df["Due_Date"], errors="coerce")
        .dt.strftime("%Y-%m-%d")
        .fillna("")
    )
    return df


# ── Smart task fetcher ─────────────────────────────────────────────────────────

def get_tasks_smart(
    source,
    sheet_name: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Detect the Excel format and return a unified task payload.

    Accepts
    -------
    source     : file path (str) or BytesIO / bytes
    sheet_name : sheet to read (None = first sheet)

    Returns
    -------
    {
      format        : 'calendar' | 'standard' | 'unknown'
      tasks         : list of task dicts (today + overdue)
      has_data      : bool
      message       : human-readable summary string
      calendar_data : full calendar parse result (calendar format only, else None)
    }
    """
    excel_format = detect_excel_format(source, sheet_name)
    logger.info(f"Format detected: '{excel_format}' for sheet '{sheet_name}'")

    # ── Calendar format ────────────────────────────────────────────────────────
    if excel_format == "calendar":
        try:
            cal = parse_calendar_excel(source, sheet_name)
        except Exception as e:
            return {
                "format":        "calendar",
                "tasks":         [],
                "has_data":      False,
                "message":       f"Error parsing calendar Excel: {e}",
                "calendar_data": None,
            }

        combined = cal["today_tasks"] + cal["overdue_tasks"]
        if not combined:
            return {
                "format":    "calendar",
                "tasks":     [],
                "has_data":  False,
                "message": (
                    f"No PM tasks found for today ({date.today().isoformat()}) "
                    f"in sheet '{sheet_name}'. "
                    f"Check that the PLAN row has a √ mark for today "
                    f"(day {date.today().day})."
                ),
                "calendar_data": cal,
            }

        return {
            "format":    "calendar",
            "tasks":     combined,
            "has_data":  True,
            "message": (
                f"Found {len(cal['today_tasks'])} task(s) today + "
                f"{len(cal['overdue_tasks'])} overdue."
            ),
            "calendar_data": cal,
        }

    # ── Standard format ────────────────────────────────────────────────────────
    if excel_format == "standard":
        kwargs: Dict[str, Any] = dict(dtype=str, engine="openpyxl")
        if sheet_name:
            kwargs["sheet_name"] = sheet_name

        if isinstance(source, (bytes, bytearray, io.BytesIO)):
            buf = source if isinstance(source, io.BytesIO) else io.BytesIO(source)
            buf.seek(0)
            df = pd.read_excel(buf, **kwargs)
        else:
            df = pd.read_excel(source, **kwargs)

        df    = clean_df(df)
        df    = parse_due_dates(df)
        today = date.today()

        today_mask   = pd.to_datetime(df["Due_Date"], errors="coerce").dt.date == today
        overdue_mask = (
            pd.to_datetime(df["Due_Date"], errors="coerce").dt.date < today
        ) & (df["Status"].str.strip().str.lower() != "completed")

        result = df[today_mask | overdue_mask].copy()
        result.loc[overdue_mask & ~today_mask, "Status"] = "Overdue"
        records = result.to_dict(orient="records")

        if not records:
            return {
                "format":        "standard",
                "tasks":         [],
                "has_data":      False,
                "message":       (
                    f"No PM tasks for today ({today.isoformat()}) "
                    f"in sheet '{sheet_name}'."
                ),
                "calendar_data": None,
            }

        return {
            "format":        "standard",
            "tasks":         records,
            "has_data":      True,
            "message":       f"Found {len(records)} PM tasks.",
            "calendar_data": None,
        }

    # ── Unknown format ─────────────────────────────────────────────────────────
    return {
        "format":        "unknown",
        "tasks":         [],
        "has_data":      False,
        "message": (
            f"Sheet '{sheet_name}' format not recognised.\n"
            "Expected columns: SL.NO | CRANE NO | LOCATION | DAY | (day numbers) "
            "with PLAN/ACT rows."
        ),
        "calendar_data": None,
    }
