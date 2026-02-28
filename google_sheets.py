"""
google_sheets.py
----------------
Google Sheets API integration using gspread + google-auth service account.

Responsibilities
----------------
- Authenticate with a service account JSON (uploaded by the user)
- Open any Google Spreadsheet by URL or ID
- List all worksheets (tabs) in the spreadsheet
- Read an entire worksheet as a list of rows (raw values)
- Write a single cell value + background/font colour
- Add a cell note (comment) to a single cell
- All operations are performed LIVE on Google Sheets — no local file used

Key design decisions
--------------------
- Credentials are stored as `credentials.json` in BASE_DIR and NEVER sent back
  to the frontend (only a redacted confirmation is returned).
- All network calls are wrapped in try/except — callers receive clean Python
  exceptions with human-readable messages.
- Colour values follow the Google Sheets API convention:
    { "red": 0-1, "green": 0-1, "blue": 0-1 }
"""

import os
import re
import json
import logging
from typing import Any, Dict, List, Optional, Tuple

logger = logging.getLogger(__name__)

# ── Optional imports (graceful if gspread not installed) ──────────────────────
try:
    import gspread
    from google.oauth2.service_account import Credentials as ServiceAccountCreds
    GSPREAD_AVAILABLE = True
except ImportError:
    GSPREAD_AVAILABLE = False
    logger.warning(
        "gspread / google-auth not installed. "
        "Run: pip install gspread google-auth"
    )

# ── Scopes ────────────────────────────────────────────────────────────────────
SCOPES = [
    "https://spreadsheets.google.com/feeds",
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.file",
    "https://www.googleapis.com/auth/drive",
]

# ── Hex → Google Sheets RGB (0-1 float) ───────────────────────────────────────
def hex_to_gs_color(hex_str: str) -> Dict[str, float]:
    """Convert RRGGBB hex string to Google Sheets color dict."""
    h = hex_str.lstrip("#")
    if len(h) != 6:
        return {"red": 1.0, "green": 1.0, "blue": 1.0}
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return {"red": round(r / 255, 4), "green": round(g / 255, 4), "blue": round(b / 255, 4)}


# ── ACT code → hex colours (same palette as excel_writer.py) ─────────────────
ACT_COLOR_MAP: Dict[str, Tuple[str, str]] = {
    "√":        ("C6EFCE", "276221"),
    "SHUTDOWN": ("FFFF00", "7D6608"),
    "√+S":      ("FFD700", "7D6608"),
    "BD":       ("FF0000", "FFFFFF"),
    "√+BD":     ("FF6666", "7B0000"),
    "B.C":      ("BDD7EE", "1F4E79"),
    "C":        ("D9D2E9", "20124D"),
    "W.R":      ("D9D9D9", "000000"),
    "T":        ("D9EAD3", "0C343D"),
    "W":        ("CFE2F3", "0D3349"),
    "O":        ("FFF2CC", "7D4E00"),
    "F":        ("EAD1DC", "4A235A"),
    "M":        ("FCE5CD", "7F4800"),
    "L":        ("D9EAD3", "274E13"),
    "L.N":      ("F4CCCC", "660000"),
}

def get_act_gs_colors(act_value: str) -> Tuple[Dict[str, float], Dict[str, float]]:
    """Return (bg_color, text_color) as Google Sheets RGB dicts."""
    v = (act_value or "√").strip()
    fill_hex, font_hex = ACT_COLOR_MAP.get(v, ACT_COLOR_MAP.get("√", ("C6EFCE", "276221")))
    if v.startswith("√") and v not in ACT_COLOR_MAP:
        fill_hex, font_hex = ACT_COLOR_MAP["√"]
    return hex_to_gs_color(fill_hex), hex_to_gs_color(font_hex)


# ── Spreadsheet ID extractor ──────────────────────────────────────────────────
def extract_spreadsheet_id(url_or_id: str) -> str:
    """
    Extract the spreadsheet ID from a full Google Sheets URL or return as-is
    if it looks like a bare ID already.
    """
    patterns = [
        r"/spreadsheets/d/([a-zA-Z0-9_-]{20,})",
        r"id=([a-zA-Z0-9_-]{20,})",
    ]
    for pat in patterns:
        m = re.search(pat, url_or_id)
        if m:
            return m.group(1)
    # Assume bare ID
    return url_or_id.strip()


# ── GoogleSheetsClient ────────────────────────────────────────────────────────

class GoogleSheetsClient:
    """
    Thin wrapper around gspread that provides the operations needed by the
    PM Checklist System.

    Usage
    -----
    client = GoogleSheetsClient(creds_path="/path/to/credentials.json")
    worksheets = client.list_worksheets(spreadsheet_id)
    rows       = client.read_worksheet(spreadsheet_id, worksheet_title)
    client.write_cell(spreadsheet_id, worksheet_title, row, col, value,
                      act_value=act_code, note="Completed by: John\\nComment: ok")
    """

    def __init__(self, creds_path: str):
        if not GSPREAD_AVAILABLE:
            raise RuntimeError(
                "gspread and google-auth are not installed. "
                "Run: pip install gspread google-auth"
            )
        if not os.path.exists(creds_path):
            raise FileNotFoundError(
                f"Service account credentials not found at: {creds_path}\n"
                "Please upload your credentials.json from the Upload → Online Source tab."
            )

        creds = ServiceAccountCreds.from_service_account_file(creds_path, scopes=SCOPES)
        self._gc = gspread.authorize(creds)
        self._creds_path = creds_path
        logger.info(f"GoogleSheetsClient authenticated with: {creds_path}")

    # ── Internal helpers ──────────────────────────────────────────────────────

    def _open(self, spreadsheet_id: str) -> "gspread.Spreadsheet":
        try:
            return self._gc.open_by_key(spreadsheet_id)
        except gspread.exceptions.SpreadsheetNotFound:
            raise ValueError(
                f"Spreadsheet '{spreadsheet_id}' not found. "
                "Make sure you shared it with the service account email."
            )
        except Exception as e:
            raise ValueError(f"Failed to open spreadsheet: {e}")

    def _get_ws(
        self, spreadsheet_id: str, worksheet_title: str
    ) -> "gspread.Worksheet":
        ss = self._open(spreadsheet_id)
        try:
            return ss.worksheet(worksheet_title)
        except gspread.exceptions.WorksheetNotFound:
            available = [w.title for w in ss.worksheets()]
            raise ValueError(
                f"Worksheet '{worksheet_title}' not found. "
                f"Available: {available}"
            )

    # ── Public API ────────────────────────────────────────────────────────────

    def list_worksheets(self, spreadsheet_id: str) -> List[Dict[str, Any]]:
        """Return list of {title, index, row_count, col_count}."""
        ss = self._open(spreadsheet_id)
        result = []
        for ws in ss.worksheets():
            result.append({
                "title":     ws.title,
                "index":     ws.index,
                "row_count": ws.row_count,
                "col_count": ws.col_count,
            })
        logger.info(f"Listed {len(result)} worksheets in '{spreadsheet_id}'")
        return result

    def read_worksheet(
        self,
        spreadsheet_id: str,
        worksheet_title: str,
        value_render: str = "FORMATTED_VALUE",
    ) -> List[List[Any]]:
        """
        Return all rows as a list-of-lists (raw cell values).
        Empty trailing rows/cols are included to preserve structure.
        """
        ws = self._get_ws(spreadsheet_id, worksheet_title)
        rows = ws.get_all_values()
        logger.info(
            f"Read {len(rows)} rows from '{worksheet_title}' "
            f"in '{spreadsheet_id}'"
        )
        return rows

    def write_cell(
        self,
        spreadsheet_id: str,
        worksheet_title: str,
        row: int,           # 1-based
        col: int,           # 1-based
        value: str,
        act_value: Optional[str] = None,
        note: Optional[str] = None,
    ) -> None:
        """
        Write a value to a single cell and optionally apply:
          - Background / font colour from the ACT code colour map
          - A cell note (comment)

        Parameters
        ----------
        row / col   : 1-based indices (same as openpyxl convention)
        act_value   : ACT code for colour lookup (falls back to 'value' if None)
        note        : Text to insert as a cell note/comment
        """
        ws = self._get_ws(spreadsheet_id, worksheet_title)

        # Write value
        ws.update_cell(row, col, value)
        logger.info(
            f"Wrote cell R{row}C{col} = '{value}' "
            f"in '{worksheet_title}'"
        )

        # Apply formatting via batchUpdate
        spreadsheet_id_resolved = extract_spreadsheet_id(spreadsheet_id)
        sheet_id = ws.id

        code = act_value or value
        bg_color, text_color = get_act_gs_colors(code)

        requests: List[Dict[str, Any]] = []

        # Cell format (background + bold text + centre alignment)
        requests.append({
            "repeatCell": {
                "range": {
                    "sheetId":          sheet_id,
                    "startRowIndex":    row - 1,
                    "endRowIndex":      row,
                    "startColumnIndex": col - 1,
                    "endColumnIndex":   col,
                },
                "cell": {
                    "userEnteredFormat": {
                        "backgroundColor": bg_color,
                        "textFormat": {
                            "bold":            True,
                            "foregroundColor": text_color,
                        },
                        "horizontalAlignment": "CENTER",
                        "verticalAlignment":   "MIDDLE",
                    }
                },
                "fields": (
                    "userEnteredFormat.backgroundColor,"
                    "userEnteredFormat.textFormat.bold,"
                    "userEnteredFormat.textFormat.foregroundColor,"
                    "userEnteredFormat.horizontalAlignment,"
                    "userEnteredFormat.verticalAlignment"
                ),
            }
        })

        # Cell note / comment
        if note:
            requests.append({
                "updateCells": {
                    "range": {
                        "sheetId":          sheet_id,
                        "startRowIndex":    row - 1,
                        "endRowIndex":      row,
                        "startColumnIndex": col - 1,
                        "endColumnIndex":   col,
                    },
                    "rows": [{"values": [{"note": note}]}],
                    "fields": "note",
                }
            })

        ws.spreadsheet.batch_update({"requests": requests})
        logger.info(
            f"Formatted R{row}C{col} with bg=#{list(bg_color.values())} "
            f"and {'note added' if note else 'no note'}"
        )

    def get_service_account_email(self) -> Optional[str]:
        """Return the service account email from the credentials file."""
        try:
            with open(self._creds_path, "r") as f:
                data = json.load(f)
            return data.get("client_email")
        except Exception:
            return None
