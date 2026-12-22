"""Downloadable Excel (.xlsx) report generator for Plant Care Reminders & Remedies."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import re

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.config import EXPORTS_DIR
from app.models import CarePlanResponse
from app.services.excel_db_service import sanitize_excel_cell

THIN_BORDER = Border(
    left=Side(style="thin", color="D1D5DB"),
    right=Side(style="thin", color="D1D5DB"),
    top=Side(style="thin", color="D1D5DB"),
    bottom=Side(style="thin", color="D1D5DB"),
)

PRIORITY_FILLS = {
    "CRITICAL": PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
    "HIGH": PatternFill(start_color="FFEDD5", end_color="FFEDD5", fill_type="solid"),
    "MEDIUM": PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid"),
    "LOW": PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"),
}


def _style_table_sheet(ws: openpyxl.worksheet.worksheet.Worksheet, header_hex: str) -> None:
    ws.freeze_panes = "A2"
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions
    header_fill = PatternFill(start_color=header_hex, end_color=header_hex, fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="111827")

    for col in range(1, ws.max_column + 1):
        c = ws.cell(1, col)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = THIN_BORDER
    ws.row_dimensions[1].height = 24

    for r in range(2, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            c = ws.cell(r, col)
            c.font = body_font
            c.alignment = Alignment(vertical="top", wrap_text=True)
            c.border = THIN_BORDER

    for col in range(1, ws.max_column + 1):
        max_len = len(str(ws.cell(1, col).value or ""))
        for r in range(2, min(ws.max_row, 150) + 1):
            val = ws.cell(r, col).value
            if val is not None:
                max_len = max(max_len, min(len(str(val)), 55))
        ws.column_dimensions[get_column_letter(col)].width = min(max(max_len + 4, 14), 52)


def export_care_plan_to_excel(plan: CarePlanResponse) -> Path:
    """Create a multi-sheet styled Excel workbook for the generated plant care plan."""
    EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
    safe_crop = re.sub(r"[^A-Za-z0-9_-]+", "_", plan.canonical_crop).strip("_") or "plant"
    safe_country = re.sub(r"[^A-Za-z0-9_-]+", "_", plan.location.country or "global").strip("_")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = EXPORTS_DIR / f"plant_care_plan_{safe_crop}_{safe_country}_{stamp}.xlsx"

    wb = openpyxl.Workbook()

    # Sheet 1: Timely_Notifications
    ws2 = wb.active
    ws2.title = "Timely_Notifications"
    ws2.append([
        "Notification ID", "Category", "Priority", "Status",
        "Title", "Message", "Due Date", "Days Until Due",
        "Interval (Days)", "Recommended Action", "Dataset Basis",
    ])
    for n in plan.notifications:
        ws2.append([
            sanitize_excel_cell(n.notification_id, 64), sanitize_excel_cell(n.category, 64), n.priority, n.status,
            sanitize_excel_cell(n.title, 240), sanitize_excel_cell(n.message, 500), n.due_date, n.days_until_due,
            n.interval_days if n.interval_days is not None else "N/A",
            sanitize_excel_cell(n.recommended_action, 500), sanitize_excel_cell(n.dataset_basis, 300),
        ])
    _style_table_sheet(ws2, "0D47A1")
    for r in range(2, ws2.max_row + 1):
        prio = str(ws2.cell(r, 3).value or "")
        fill = PRIORITY_FILLS.get(prio)
        if fill:
            for col in range(1, ws2.max_column + 1):
                ws2.cell(r, col).fill = fill

    # Sheet 3: Care_Schedule_Calendar
    ws3 = wb.create_sheet("Care_Schedule_Calendar")
    ws3.append(["Date", "Category", "Priority", "Task", "Recommended Action"])
    for ev in plan.schedule_calendar:
        ws3.append([ev["date"], ev["category"], ev["priority"], ev["task"], ev["action"]])
    _style_table_sheet(ws3, "00695C")

    # Sheet 4: Remedies_and_IPM
    ws4 = wb.create_sheet("Remedies_and_IPM")
    ws4.append([
        "Issue Type", "Issue Name", "Severity", "Symptoms",
        "Organic Remedy", "Chemical / IPM Remedy", "Preventive Care", "Dataset Source",
    ])
    for rem in plan.remedies:
        ws4.append([
            rem.issue_type, rem.issue_name, rem.severity, rem.symptoms,
            rem.organic_remedy, rem.chemical_or_ipm_remedy, rem.preventive_care, rem.dataset_source,
        ])
    _style_table_sheet(ws4, "B71C1C")

    # Sheet 5: Other_Countries_Comparison
    ws5 = wb.create_sheet("Other_Countries_Comparison")
    ws5.append([
        "Country", "Region", "Your Location?", "Crop Name", "Records",
        "Avg Temp (C)", "Avg Humidity (%)", "Avg Rainfall (mm)", "Avg Soil Moisture (%)",
        "Avg Soil pH", "Irrigation Method", "Watering Freq (Days)", "Fertilizer Type",
        "Pruning Guidance", "Disease / Pest Risk", "Avg Yield (kg/ha)", "Notes / Suppose You Are From", "Data Source",
    ])
    highlight_fill = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")
    for c in plan.other_countries_comparison:
        ws5.append([
            c.country, c.region, "YES (Your Location)" if c.is_user_country else "Other Country Comparison",
            c.crop_name, c.record_count, c.avg_temperature_c, c.avg_humidity_pct,
            c.avg_rainfall_mm, c.avg_soil_moisture_pct, c.avg_soil_ph, c.irrigation_method,
            c.watering_frequency_days, c.fertilizer_type, c.pruning_guidance,
            c.disease_or_pest_risk, c.avg_yield_kg_per_ha, c.notes, c.data_source,
        ])
    _style_table_sheet(ws5, "E65100")
    for r in range(2, ws5.max_row + 1):
        if "YES" in str(ws5.cell(r, 3).value or ""):
            for col in range(1, ws5.max_column + 1):
                ws5.cell(r, col).fill = highlight_fill

    # Sheet 6: Crop_Maintenance_Checklist
    if plan.maintenance_checklist:
        ws_chk = wb.create_sheet("Crop_Maintenance_Checklist")
        ws_chk.append(["Task ID", "Category", "Priority", "Task", "Details", "Frequency", "Dataset Source"])
        for t in plan.maintenance_checklist:
            ws_chk.append([
                sanitize_excel_cell(t.task_id, 80), sanitize_excel_cell(t.category, 80), t.priority,
                sanitize_excel_cell(t.title, 240), sanitize_excel_cell(t.details, 500),
                sanitize_excel_cell(t.frequency, 120), sanitize_excel_cell(t.dataset_source, 200),
            ])
        _style_table_sheet(ws_chk, "1B5E20")

    # Sheet 7: Dataset_Records_Fetched
    ws6 = wb.create_sheet("Dataset_Records_Fetched")
    ws6.append(["Source Sheet", "Record Index", "Record Details (Fetched Directly From Excel DB)"])
    for sheet_name, rows in plan.dataset_sample_rows.items():
        for idx, rec in enumerate(rows, start=1):
            formatted = " | ".join(f"{k}: {v}" for k, v in rec.items() if v not in (None, ""))
            ws6.append([sheet_name, idx, formatted])
    _style_table_sheet(ws6, "4A148C")

    wb.save(out_path)
    return out_path
