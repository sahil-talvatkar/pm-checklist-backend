"""
excel_writer.py
---------------
All Excel write operations:
  - ACT code → Excel fill/font colour map
  - update_calendar_excel()  : write a single ACT cell with colour + cell comment
  - write_schedule_to_excel(): stamp √ marks into PLAN rows without touching formatting
"""

import logging
import openpyxl
from openpyxl.styles    import PatternFill, Font, Alignment
from openpyxl.comments  import Comment as OXLComment
from datetime           import date
from typing             import Optional, Dict

logger = logging.getLogger(__name__)


# ── ACT Code → Excel Colour Map ───────────────────────────────────────────────
# Format: act_code → (fill_hex_RRGGBB, font_hex_RRGGBB)

ACT_COLOR_MAP: Dict[str, tuple] = {
    "√":        ("C6EFCE", "276221"),   # Normal PM done          — green
    "SHUTDOWN": ("FFFF00", "7D6608"),   # Major shutdown          — yellow
    "√+S":      ("FFD700", "7D6608"),   # Shutdown & PM           — dark yellow
    "BD":       ("FF0000", "FFFFFF"),   # Breakdown               — red
    "√+BD":     ("FF6666", "7B0000"),   # Breakdown & PM          — light red
    "B.C":      ("BDD7EE", "1F4E79"),   # Barrel Coupling         — light blue
    "C":        ("D9D2E9", "20124D"),   # Compound                — light purple
    "W.R":      ("D9D9D9", "000000"),   # Wire Rope               — gray
    "T":        ("D9EAD3", "0C343D"),   # Tong                    — light green
    "W":        ("CFE2F3", "0D3349"),   # Wheel                   — sky blue
    "O":        ("FFF2CC", "7D4E00"),   # Oil                     — light yellow
    "F":        ("EAD1DC", "4A235A"),   # Floating Shaft          — pink
    "M":        ("FCE5CD", "7F4800"),   # Motor                   — light orange
    "L":        ("D9EAD3", "274E13"),   # Liner                   — dark green
    "L.N":      ("F4CCCC", "660000"),   # Lock Nut                — light red
}


def get_act_colors(act_value: str) -> tuple:
    """
    Return (fill_hex, font_hex) for the given ACT code.

    Falls back to:
      - The '√' green entry for any '√/N' variant.
      - Orange (#FCE5CD / #7F4800) for unknown codes.
    """
    v = act_value.strip() if act_value else "√"
    if v in ACT_COLOR_MAP:
        return ACT_COLOR_MAP[v]
    # '√/2', '√/5' etc.
    if v.startswith("√"):
        return ACT_COLOR_MAP["√"]
    # Unknown code
    return ("FCE5CD", "7F4800")


# ── ACT cell writer ────────────────────────────────────────────────────────────

def update_calendar_excel(
    file_path:     str,
    act_row_index: int,
    day_col_index: int,
    act_value:     str,
    completed_by:  str,
    comment:       str,
    sheet_name:    Optional[str] = None,
) -> None:
    """
    Write the chosen ACT code into a single cell of the ACT row.

    - Applies the correct Excel fill colour and bold font for the code.
    - Adds an openpyxl cell comment with completion metadata.
    - If a 'Comment'/'Remarks' column exists in the sheet, also writes
      the user comment text there.
    - Only the target sheet is modified; all other sheets are untouched.

    Parameters
    ----------
    file_path     : path to the saved Excel file on disk
    act_row_index : 0-based pandas row index of the ACT row
    day_col_index : 0-based pandas column index of the day column
    act_value     : ACT code to write (e.g. '√', 'M', 'BD')
    completed_by  : technician name (stored in cell comment)
    comment       : user remark (stored in cell comment + Comment column)
    sheet_name    : target sheet name (None = active sheet)
    """
    try:
        wb = openpyxl.load_workbook(file_path)

        # Select target sheet
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.active

        # Convert 0-based pandas indices → 1-based openpyxl indices
        excel_row = act_row_index + 1
        excel_col = day_col_index + 1

        logger.info(
            f"Writing ACT cell: sheet='{ws.title}', "
            f"row={excel_row}, col={excel_col}, value='{act_value}'"
        )

        if excel_row < 1 or excel_col < 1:
            raise ValueError(
                f"Invalid cell coordinates: row={excel_row}, col={excel_col}"
            )

        # Look up colour for this code
        fill_hex, font_hex = get_act_colors(act_value)

        cell = ws.cell(row=excel_row, column=excel_col)
        cell.value     = act_value
        cell.fill      = PatternFill(
            start_color=fill_hex, end_color=fill_hex, fill_type="solid"
        )
        cell.font      = Font(bold=True, color=font_hex)
        cell.alignment = Alignment(horizontal="center", vertical="center")

        # Build cell note with completion details
        note_lines = [
            f"Code: {act_value}",
            f"Completed by: {completed_by}",
            f"Date: {date.today().isoformat()}",
        ]
        if comment:
            note_lines.append(f"Comment: {comment}")
        cell.comment = OXLComment("\n".join(note_lines), "PM System")

        # ── Also write to a dedicated Comment/Remarks column if present ──────
        comment_col_idx = None
        for header_row in range(1, 4):
            for col_idx in range(1, ws.max_column + 1):
                hval = str(
                    ws.cell(row=header_row, column=col_idx).value or ""
                ).strip().upper()
                if hval in ("COMMENT", "COMMENTS", "REMARKS"):
                    comment_col_idx = col_idx
                    break
            if comment_col_idx:
                break

        if comment_col_idx and comment:
            comment_cell = ws.cell(row=excel_row, column=comment_col_idx)
            existing     = str(comment_cell.value or "").strip()
            comment_cell.value = (
                f"{existing} | {comment}" if existing else comment
            )
            logger.info(
                f"  → Comment written to col={comment_col_idx}, "
                f"row={excel_row}: '{comment_cell.value}'"
            )

        wb.save(file_path)
        logger.info(
            f"✅ Excel saved: sheet='{ws.title}', "
            f"R{excel_row}C{excel_col} = '{act_value}' "
            f"fill=#{fill_hex} font=#{font_hex}"
        )

    except Exception as e:
        logger.error(f"Excel write error: {e}")
        raise ValueError(f"Failed to update Excel: {e}")


# ── Schedule writer ────────────────────────────────────────────────────────────

def write_schedule_to_excel(
    file_path:    str,
    sheet_name:   str,
    schedule:     Dict[str, list],
    day_col_map:  Dict[int, int],
    plan_row_map: Dict[str, int],
) -> int:
    """
    Stamp '√' marks into PLAN rows only for the scheduled days.

    Rules
    -----
    - Only PLAN row cells are changed (ACT rows are never touched).
    - Only the cell VALUE is set — fill, font, border, merged cells and
      all other formatting are completely preserved.
    - Only the target sheet is modified; other sheets are untouched.

    Parameters
    ----------
    file_path    : path to Excel file on disk
    sheet_name   : name of the sheet that contains the PLAN rows
    schedule     : { crane_key: [day1, day2, ...] }
    day_col_map  : { day_number: pandas_col_index (0-based) }
    plan_row_map : { crane_key: pandas_row_index (0-based) }

    Returns
    -------
    Number of cells written.
    """
    wb = openpyxl.load_workbook(file_path)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found in workbook.")
    ws = wb[sheet_name]

    cells_written = 0
    TICK = "√"

    for crane_key, days in schedule.items():
        if crane_key not in plan_row_map:
            logger.warning(f"PLAN row not found for crane '{crane_key}' — skipping")
            continue

        excel_row = plan_row_map[crane_key] + 1   # 0-based → 1-based

        for day in days:
            if day not in day_col_map:
                logger.warning(f"Day {day} column not found — skipping")
                continue

            excel_col = day_col_map[day] + 1      # 0-based → 1-based
            cell      = ws.cell(row=excel_row, column=excel_col)
            # Set value ONLY — do not change any cell formatting
            cell.value = TICK
            cells_written += 1
            logger.info(
                f"  PLAN √: crane='{crane_key}' day={day} "
                f"R{excel_row}C{excel_col}"
            )

    wb.save(file_path)
    logger.info(
        f"Schedule written: {cells_written} cells in sheet '{sheet_name}'"
    )
    return cells_written
