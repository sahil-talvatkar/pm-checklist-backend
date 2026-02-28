"""
config.py
---------
Constants, file paths, and source-config persistence helpers.
"""

import os
import json
import logging
from datetime import datetime
from typing import Dict, Any

logger = logging.getLogger(__name__)

# ── Paths ──────────────────────────────────────────────────────────────────────
BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE    = os.path.join(BASE_DIR, "pm_data.xlsx")
EXCEL_BACKUP  = os.path.join(BASE_DIR, "pm_data_backup.xlsx")
SOURCE_CONFIG = os.path.join(BASE_DIR, "source_config.json")

# ── Required columns for standard format ──────────────────────────────────────
STANDARD_COLUMNS = {
    "PM_ID", "Equipment_Name", "PM_Task",
    "Due_Date", "Status", "Completed_By", "Completed_On", "Comment"
}

# ── Calendar fixed column indices (0-based, pandas) ───────────────────────────
COL_SL_NO       = 0   # SL.NO
COL_CRANE_NO    = 1   # CRANE NO
COL_LOCATION    = 2   # LOCATION
COL_DAY         = 3   # DAY  (contains PLAN / ACT / DATE)
COL_DATES_START = 4   # First day-number column (1 → 28/30/31)


# ── Source Config Helpers ──────────────────────────────────────────────────────

def load_source_config() -> Dict[str, Any]:
    """Load source configuration from JSON file, returning defaults if missing."""
    if os.path.exists(SOURCE_CONFIG):
        try:
            with open(SOURCE_CONFIG, "r") as f:
                return json.load(f)
        except Exception:
            pass
    return {
        "source_type":      "local",
        "url":              None,
        "active_sheet":     None,
        "available_sheets": [],
        "label":            "Local Excel File",
        "set_at":           None,
        "excel_format":     "unknown",
    }


def save_source_config(config: Dict[str, Any]) -> None:
    """Persist source configuration to JSON file."""
    config["set_at"] = datetime.now().isoformat()
    with open(SOURCE_CONFIG, "w") as f:
        json.dump(config, f, indent=2)
    logger.info(
        f"Config saved: sheet='{config.get('active_sheet')}' "
        f"format='{config.get('excel_format')}'"
    )
