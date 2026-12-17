"""Downloadable PDF (.pdf) report generator for Plant Care Reminders & Remedies."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import re
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from app.config import EXPORTS_DIR
from app.models import CarePlanResponse


def _p(text: str, style: ParagraphStyle) -> Paragraph:
    return Paragraph(escape(str(text or "")), style)


def export_care_plan_to_pdf(plan: CarePlanResponse) -> Path:
    """Create a formatted PDF report for the generated plant care plan."""
    EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
    safe_crop = re.sub(r"[^A-Za-z0-9_-]+", "_", plan.canonical_crop).strip("_") or "plant"
    safe_country = re.sub(r"[^A-Za-z0-9_-]+", "_", plan.location.country or "global").strip("_")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = EXPORTS_DIR / f"plant_care_plan_{safe_crop}_{safe_country}_{stamp}.pdf"

    doc = SimpleDocTemplate(
        str(out_path),
        pagesize=landscape(A4),
        leftMargin=1.2 * cm,
        rightMargin=1.2 * cm,
        topMargin=1.2 * cm,
        bottomMargin=1.2 * cm,
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitleCustom",
        parent=styles["Title"],
        fontSize=17,
        textColor=colors.HexColor("#1B5E20"),
        spaceAfter=6,
        alignment=0,
    )
    h2_style = ParagraphStyle(
        "H2Custom",
        parent=styles["Heading2"],
        fontSize=12,
        textColor=colors.HexColor("#0D47A1"),
        spaceBefore=10,
        spaceAfter=4,
    )
    cell_style = ParagraphStyle(
        "CellCustom",
        parent=styles["Normal"],
        fontSize=8,
        leading=10,
    )
    cell_bold = ParagraphStyle(
        "CellBold",
        parent=cell_style,
        fontName="Helvetica-Bold",
    )
    meta_style = ParagraphStyle(
        "MetaCustom",
        parent=styles["Normal"],
        fontSize=9.5,
        leading=13,
    )

    story = []
    story.append(Paragraph(f"Plant Care Reminder Report: {escape(plan.canonical_crop)}", title_style))
    story.append(
        Paragraph(
            f"<b>Location:</b> {escape(plan.location.country or 'N/A')} ({escape(plan.location.subregion or 'N/A')}) | "
            f"<b>Indian Subcontinent:</b> {'Yes' if plan.location.is_indian_subcontinent else 'No'} | "
            f"<b>Generated:</b> {escape(plan.generated_at)}<br/>"
            f"<b>Datasets Fetched:</b> {escape('; '.join(plan.datasets_fetched) or 'None')}",
            meta_style,
        )
    )
    story.append(Spacer(1, 8))

    # 1. Timely Notifications
    story.append(Paragraph("1. Timely Plant-Care Notifications (Watering, Fertilizing, Pruning & Other Care)", h2_style))
    notif_data = [[
        _p("Category", cell_bold),
        _p("Priority", cell_bold),
        _p("Status", cell_bold),
        _p("Due Date", cell_bold),
        _p("Interval", cell_bold),
        _p("Message & Recommended Action", cell_bold),
        _p("Dataset Basis", cell_bold),
    ]]
    for n in plan.notifications:
        notif_data.append([
            _p(n.category, cell_bold),
            _p(n.priority, cell_style),
            _p(n.status, cell_style),
            _p(f"{n.due_date} ({n.days_until_due}d)", cell_style),
            _p(f"{n.interval_days}d" if n.interval_days else "-", cell_style),
            _p(f"{n.message}\nAction: {n.recommended_action}", cell_style),
            _p(n.dataset_basis, cell_style),
        ])

    notif_table = Table(
        notif_data,
        colWidths=[2.5 * cm, 1.9 * cm, 2.3 * cm, 2.6 * cm, 1.6 * cm, 10.2 * cm, 5.8 * cm],
        repeatRows=1,
    )
    notif_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B5E20")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(notif_table)
    story.append(Spacer(1, 8))

    # 2. Remedies & IPM
    if plan.remedies:
        story.append(Paragraph("2. Remedies & Integrated Pest/Disease Management (From Excel DB)", h2_style))
        rem_data = [[
            _p("Issue Type", cell_bold),
            _p("Issue / Symptom", cell_bold),
            _p("Severity", cell_bold),
            _p("Organic Remedy", cell_bold),
            _p("Chemical / IPM Remedy", cell_bold),
            _p("Source", cell_bold),
        ]]
        for rem in plan.remedies:
            rem_data.append([
                _p(rem.issue_type, cell_style),
                _p(f"{rem.issue_name}: {rem.symptoms}", cell_style),
                _p(rem.severity, cell_style),
                _p(rem.organic_remedy, cell_style),
                _p(rem.chemical_or_ipm_remedy, cell_style),
                _p(rem.dataset_source, cell_style),
            ])
        rem_table = Table(
            rem_data,
            colWidths=[2.7 * cm, 5.2 * cm, 2.0 * cm, 6.5 * cm, 6.5 * cm, 4.0 * cm],
            repeatRows=1,
        )
        rem_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#B71C1C")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FEF2F2")]),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(rem_table)
        story.append(Spacer(1, 8))

    # 3. Suppose If You Are In Other Countries Comparison
    story.append(Paragraph("3. Cross-Country Comparison ('Suppose If You Are From Other Countries')", h2_style))
    story.append(Paragraph(escape(plan.other_countries_summary_text), meta_style))
    story.append(Spacer(1, 4))

    if plan.other_countries_comparison:
        comp_data = [[
            _p("Country / Region", cell_bold),
            _p("Yours?", cell_bold),
            _p("Avg Temp / Hum", cell_bold),
            _p("Moisture / pH", cell_bold),
            _p("Irrigation & Freq", cell_bold),
            _p("Fertilizer & Pruning", cell_bold),
            _p("Risk / Notes", cell_bold),
        ]]
        for c in plan.other_countries_comparison[:12]:
            comp_data.append([
                _p(f"{c.country} ({c.region})", cell_bold if c.is_user_country else cell_style),
                _p("YES" if c.is_user_country else "Other", cell_style),
                _p(f"{c.avg_temperature_c or '-'}°C / {c.avg_humidity_pct or '-'}%", cell_style),
                _p(f"{c.avg_soil_moisture_pct or '-'}% / pH {c.avg_soil_ph or '-'}", cell_style),
                _p(f"{c.irrigation_method or '-'} ({c.watering_frequency_days or '-'}d)", cell_style),
                _p(f"Fert: {c.fertilizer_type or '-'} | Prune: {c.pruning_guidance or 'N/A'}", cell_style),
                _p(f"{c.disease_or_pest_risk or '-'} | {c.notes}", cell_style),
            ])
        comp_table = Table(
            comp_data,
            colWidths=[3.5 * cm, 1.5 * cm, 2.7 * cm, 2.8 * cm, 3.8 * cm, 5.8 * cm, 6.8 * cm],
            repeatRows=1,
        )
        comp_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E65100")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FFF7ED")]),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(comp_table)
        story.append(Spacer(1, 8))

    # 4. 30-Day Care Schedule Calendar
    if plan.schedule_calendar:
        story.append(Paragraph("4. Upcoming 30-Day Care Schedule Calendar (First 20 Events)", h2_style))
        cal_data = [[
            _p("Date", cell_bold),
            _p("Category", cell_bold),
            _p("Priority", cell_bold),
            _p("Task", cell_bold),
            _p("Action", cell_bold),
        ]]
        for ev in plan.schedule_calendar[:20]:
            cal_data.append([
                _p(ev["date"], cell_style),
                _p(ev["category"], cell_style),
                _p(ev["priority"], cell_style),
                _p(ev["task"], cell_style),
                _p(ev["action"], cell_style),
            ])
        cal_table = Table(
            cal_data,
            colWidths=[2.5 * cm, 3.3 * cm, 2.0 * cm, 7.6 * cm, 11.5 * cm],
            repeatRows=1,
        )
        cal_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#00695C")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F0FDFA")]),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(cal_table)

    # 5. Crop-Specific Maintenance Field Checklist
    if plan.maintenance_checklist:
        story.append(Spacer(1, 8))
        story.append(Paragraph("5. Crop-Specific Maintenance Field Checklist", h2_style))
        chk_data = [[
            _p("Category", cell_bold),
            _p("Priority", cell_bold),
            _p("Frequency", cell_bold),
            _p("Task", cell_bold),
            _p("Details", cell_bold),
            _p("Dataset Source", cell_bold),
        ]]
        for t in plan.maintenance_checklist:
            chk_data.append([
                _p(t.category, cell_bold),
                _p(t.priority, cell_style),
                _p(t.frequency, cell_style),
                _p(t.title, cell_style),
                _p(t.details, cell_style),
                _p(t.dataset_source, cell_style),
            ])
        chk_table = Table(
            chk_data,
            colWidths=[3.0 * cm, 1.9 * cm, 3.0 * cm, 6.0 * cm, 8.8 * cm, 4.2 * cm],
            repeatRows=1,
        )
        chk_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B5E20")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F8E9")]),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(chk_table)

    doc.build(story)
    return out_path
