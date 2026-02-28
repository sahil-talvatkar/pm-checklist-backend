"""
excel_utils.py
--------------
Low-level Excel helpers:
  - Open workbook from file path OR BytesIO (no extension check issues)
  - List all sheet names
  - Detect Excel format (calendar vs standard vs unknown)
  - Active-sheet resolver
"""

import io
import logging
import pandas as pd
import openpyxl
from typing import Optional, List, Dict, Any

from config import (
    STANDARD_COLUMNS,
    COL_DAY, COL_DATES_START,
)

logger = logging.getLogger(__name__)


# ── Workbook opener ────────────────────────────────────────────────────────────

def open_workbook(source, read_only: bool = False, data_only: bool = False):
    """
    Open an openpyxl workbook from either a file path (str) or a BytesIO/bytes.

    When source is BytesIO we always seek(0) first so it is re-readable.
    This avoids the classic 'openpyxl does not support .tmp' error that
    occurs when the OS temp file still has a non-.xlsx extension.
    """
    if isinstance(source, (bytes, bytearray, io.BytesIO)):
        buf = source if isinstance(source, io.BytesIO) else io.BytesIO(source)
        buf.seek(0)
        return openpyxl.load_workbook(buf, read_only=read_only, data_only=data_only)
    # File path string
    return openpyxl.load_workbook(source, read_only=read_only, data_only=data_only)


# ── Sheet name helpers ─────────────────────────────────────────────────────────

def get_all_sheet_names(source) -> List[str]:
    """Return all sheet names from an Excel file path or BytesIO buffer."""
    try:
        wb    = open_workbook(source, read_only=True, data_only=True)
        names = wb.sheetnames
        wb.close()
        return names
    except Exception as e:
        logger.error(f"get_all_sheet_names error: {e}")
        return []


def get_active_sheet(config: dict, available_sheets: List[str]) -> Optional[str]:
    """
    Return the currently configured active sheet name.
    Falls back to the first available sheet if the saved name is gone.
    """
    active = config.get("active_sheet")
    if active and active in available_sheets:
        return active
    if available_sheets:
        return available_sheets[0]
    return None


# ── Format detector ────────────────────────────────────────────────────────────

def _read_df_for_detection(
    source, sheet_name: Optional[str], nrows: int
) -> Optional[pd.DataFrame]:
    """
    Internal helper — read a small slice of the Excel into a DataFrame.
    Works with both file paths and BytesIO.
    """
    kwargs: Dict[str, Any] = dict(
        header=None, dtype=str, nrows=nrows, engine="openpyxl"
    )
    if sheet_name:
        kwargs["sheet_name"] = sheet_name

    try:
        if isinstance(source, (bytes, bytearray, io.BytesIO)):
            buf = source if isinstance(source, io.BytesIO) else io.BytesIO(source)
            buf.seek(0)
            return pd.read_excel(buf, **kwargs)
        return pd.read_excel(source, **kwargs)
    except Exception as e:
        logger.warning(f"_read_df_for_detection error: {e}")
        return None


def detect_excel_format(source, sheet_name: Optional[str] = None) -> str:
    """
    Determine whether the sheet is 'calendar', 'standard', or 'unknown'.

    Calendar format heuristics:
      - Column 3 (0-based) contains 'DAY' or 'DATE' in some row.
      - Column 3 also contains 'PLAN' or 'ACT' in another row.
      - Columns 4+ on the DATE row hold integers 1–31.

    Standard format heuristics:
      - Column headers contain the required STANDARD_COLUMNS set.
    """
    df = _read_df_for_detection(source, sheet_name, nrows=10)
    if df is None:
        return "unknown"

    df = df.fillna("").astype(str)

    # ── Calendar check ─────────────────────────────────────────────────────────
    if df.shape[1] > COL_DAY:
        col3_vals = df.iloc[:, COL_DAY].str.strip().str.upper().tolist()
        has_day_or_date = any(v in ("DAY", "DATE") for v in col3_vals)
        has_plan_act    = any(v in ("PLAN", "ACT")  for v in col3_vals)

        numeric_day_cols = 0
        if df.shape[1] > COL_DATES_START:
            for ri, col3val in enumerate(col3_vals):
                if col3val == "DATE":
                    for ci in range(COL_DATES_START, df.shape[1]):
                        try:
                            n = int(float(df.iloc[ri, ci]))
                            if 1 <= n <= 31:
                                numeric_day_cols += 1
                        except (ValueError, TypeError):
                            pass
                    break

        if (has_day_or_date and has_plan_act) or (
            has_plan_act and numeric_day_cols >= 5
        ):
            logger.info(f"Format → CALENDAR (sheet='{sheet_name}')")
            return "calendar"

    # ── Standard check ─────────────────────────────────────────────────────────
    df_hdr = _read_df_for_detection(source, sheet_name, nrows=3)
    if df_hdr is not None:
        try:
            # Re-read with auto header row
            kwargs: Dict[str, Any] = dict(dtype=str, nrows=3, engine="openpyxl")
            if sheet_name:
                kwargs["sheet_name"] = sheet_name
            if isinstance(source, (bytes, bytearray, io.BytesIO)):
                buf = source if isinstance(source, io.BytesIO) else io.BytesIO(source)
                buf.seek(0)
                df_std = pd.read_excel(buf, **kwargs)
            else:
                df_std = pd.read_excel(source, **kwargs)
            df_std.columns = [str(c).strip() for c in df_std.columns]
            missing = STANDARD_COLUMNS - set(df_std.columns)
            if len(missing) <= 2:
                logger.info(f"Format → STANDARD (sheet='{sheet_name}')")
                return "standard"
        except Exception:
            pass

    logger.info(f"Format → UNKNOWN (sheet='{sheet_name}')")
    return "unknown"
