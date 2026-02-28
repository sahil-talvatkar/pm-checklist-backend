"""
Run this script to generate a sample pm_data.xlsx file with proper columns and sample data.

Usage:
    cd backend
    python create_sample_excel.py
"""

import pandas as pd
from datetime import date, timedelta

today = date.today().isoformat()
yesterday = (date.today() - timedelta(days=1)).isoformat()
tomorrow = (date.today() + timedelta(days=1)).isoformat()

sample_data = [
    {
        "PM_ID": "PM-001",
        "Equipment_Name": "Air Compressor Unit A",
        "PM_Task": "Check and replace air filter, inspect belts and hoses, verify pressure levels",
        "Due_Date": today,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
    {
        "PM_ID": "PM-002",
        "Equipment_Name": "CNC Machine #3",
        "PM_Task": "Lubricate all moving parts, inspect spindle, clean coolant reservoir",
        "Due_Date": today,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
    {
        "PM_ID": "PM-003",
        "Equipment_Name": "Hydraulic Press Station",
        "PM_Task": "Check hydraulic fluid level, inspect seals and connections, test pressure relief valve",
        "Due_Date": today,
        "Status": "Completed",
        "Completed_By": "John Smith",
        "Completed_On": today,
        "Comment": "All checks passed. Fluid topped up to max level."
    },
    {
        "PM_ID": "PM-004",
        "Equipment_Name": "Industrial HVAC Unit",
        "PM_Task": "Clean/replace filters, inspect condenser coils, check refrigerant levels",
        "Due_Date": today,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
    {
        "PM_ID": "PM-005",
        "Equipment_Name": "Conveyor Belt System",
        "PM_Task": "Inspect belt tension and alignment, lubricate rollers, check drive motor",
        "Due_Date": yesterday,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
    {
        "PM_ID": "PM-006",
        "Equipment_Name": "Electrical Panel Room",
        "PM_Task": "Inspect breakers, check thermal imaging, tighten connections, update log",
        "Due_Date": today,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
    {
        "PM_ID": "PM-007",
        "Equipment_Name": "Water Cooling Tower",
        "PM_Task": "Test water chemistry, clean fill media, inspect fan blades and motor",
        "Due_Date": yesterday,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
    {
        "PM_ID": "PM-008",
        "Equipment_Name": "Diesel Generator Set",
        "PM_Task": "Check fuel level, test start sequence, inspect exhaust system, check battery",
        "Due_Date": today,
        "Status": "Completed",
        "Completed_By": "Maria Garcia",
        "Completed_On": today,
        "Comment": "Generator tested successfully. Battery voltage normal at 13.8V."
    },
    {
        "PM_ID": "PM-009",
        "Equipment_Name": "Boiler Unit B",
        "PM_Task": "Check steam pressure, inspect burner assembly, test safety valves",
        "Due_Date": today,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
    {
        "PM_ID": "PM-010",
        "Equipment_Name": "Robotic Welding Cell",
        "PM_Task": "Inspect wire feeder, clean welding torch, calibrate robot arm positions",
        "Due_Date": today,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
    {
        "PM_ID": "PM-011",
        "Equipment_Name": "Vacuum Pump System",
        "PM_Task": "Inspect pump seals, check oil level, verify vacuum gauge readings",
        "Due_Date": tomorrow,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
    {
        "PM_ID": "PM-012",
        "Equipment_Name": "Overhead Crane #2",
        "PM_Task": "Lubricate crane rails, inspect hook and chain, test limit switches",
        "Due_Date": tomorrow,
        "Status": "Pending",
        "Completed_By": "",
        "Completed_On": "",
        "Comment": ""
    },
]

df = pd.DataFrame(sample_data)

# Save as Excel
output_file = "pm_data.xlsx"
df.to_excel(output_file, index=False, engine="openpyxl")

print(f"✅ Sample Excel file created: {output_file}")
print(f"   Total rows: {len(df)}")
print(f"   Today's tasks: {sum(1 for r in sample_data if r['Due_Date'] == today)}")
print(f"   Columns: {list(df.columns)}")
print("\nYou can now:")
print("  1. Start the FastAPI server: uvicorn main:app --reload --port 8000")
print("  2. Upload the Excel via the Upload tab in the frontend, OR")
print("  3. The server will auto-use pm_data.xlsx from the backend folder.")
