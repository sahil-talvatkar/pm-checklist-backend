"""
models.py
---------
All Pydantic request and response models used by FastAPI routes.
"""

from pydantic import BaseModel
from typing import Optional, List


class UpdatePMRequest(BaseModel):
    """Payload sent when a user marks a PM task complete."""
    pm_id:          str
    status:         str
    completed_on:   str
    comment:        str
    completed_by:   str            = "Technician"
    act_value:      Optional[str]  = None   # Selected ACT code from dropdown
    equipment_name: Optional[str]  = None
    crane_no:       Optional[str]  = None
    location:       Optional[str]  = None
    sl_no:          Optional[str]  = None
    day:            Optional[int]  = None
    month:          Optional[int]  = None
    year:           Optional[int]  = None


class SelectSheetRequest(BaseModel):
    """Payload to switch the active sheet."""
    sheet_name: str


class GenerateScheduleRequest(BaseModel):
    """Payload for the auto-schedule generator."""
    sheet_name:         Optional[str]        = None
    critical_count:     int                  = 6   # First N cranes = CRITICAL (3x/month)
    critical_freq:      int                  = 3   # PMs per month for critical cranes
    normal_freq:        int                  = 2   # PMs per month for normal cranes
    max_cranes_per_day: int                  = 2   # Soft cap per day
    apply:              bool                 = False  # False = preview; True = write to Excel
    custom_critical:    Optional[List[str]]  = None   # Override which cranes are critical
