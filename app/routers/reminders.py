"""Reminders, subscriptions, and downloadable Excel / PDF export endpoints."""

from __future__ import annotations

from datetime import date
from typing import Optional
from fastapi import APIRouter, HTTPException, Query
from fastapi.responses import FileResponse

from app.models import CarePlanRequest, MaintenanceLogCreate, MarkCareDoneRequest, SubscriptionCreate
from app.services.excel_exporter import export_care_plan_to_excel
from app.services.pdf_exporter import export_care_plan_to_pdf
from app.services.reminder_engine import maintenance_store, reminder_engine, subscription_store

router = APIRouter(prefix="/api", tags=["Reminders & Exports"])


def _parse_date(val: Optional[str]) -> Optional[date]:
    if not val:
        return None
    try:
        return date.fromisoformat(str(val).strip())
    except ValueError:
        return None


@router.post("/export/excel")
def download_care_plan_excel(req: CarePlanRequest) -> FileResponse:
    """Generate and download the plant care reminder & remedies output as an Excel (.xlsx) workbook."""
    plan = reminder_engine.generate_care_plan(req)
    if plan.status == "location_required":
        raise HTTPException(status_code=400, detail=plan.location.prompt_message)
    out_path = export_care_plan_to_excel(plan)
    return FileResponse(
        path=out_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=out_path.name,
    )


@router.post("/export/pdf")
def download_care_plan_pdf(req: CarePlanRequest) -> FileResponse:
    """Generate and download the plant care reminder & remedies output as a PDF (.pdf) report."""
    plan = reminder_engine.generate_care_plan(req)
    if plan.status == "location_required":
        raise HTTPException(status_code=400, detail=plan.location.prompt_message)
    out_path = export_care_plan_to_pdf(plan)
    return FileResponse(
        path=out_path,
        media_type="application/pdf",
        filename=out_path.name,
    )


@router.post("/reminders/subscriptions")
def add_subscription(payload: SubscriptionCreate) -> dict:
    """Register a user's plant/crop in the Excel reminder database."""
    rec = subscription_store.add(payload.model_dump())
    return {"status": "created", "subscription": rec}


@router.get("/reminders/subscriptions")
def list_subscriptions(user_id: Optional[str] = Query(default=None)) -> dict:
    """List saved plant reminder subscriptions from the Excel database."""
    items = subscription_store.list_all(user_id=user_id)
    return {"count": len(items), "subscriptions": items}


@router.get("/reminders/due")
def get_due_reminders(
    user_id: Optional[str] = Query(default=None),
    reference_date: Optional[date] = Query(default=None),
) -> dict:
    """Evaluate all saved subscriptions and generate timely notifications."""
    items = subscription_store.list_all(user_id=user_id)
    ref = reference_date or date.today()
    alerts = []
    for item in items:
        plan = reminder_engine.generate_care_plan(
            CarePlanRequest(
                plant_or_crop=str(item["plant_or_crop"]),
                location=str(item["location"]),
                sowing_date=_parse_date(item.get("sowing_date")),
                last_watered_date=_parse_date(item.get("last_watered_date")),
                last_fertilized_date=_parse_date(item.get("last_fertilized_date")),
                last_pruned_date=_parse_date(item.get("last_pruned_date")),
                reference_date=ref,
                current_soil_moisture_pct=item.get("current_soil_moisture_pct"),
                observed_health_notes=item.get("observed_health_notes") or None,
                observed_pest=item.get("observed_pest") or None,
            )
        )
        alerts.append({
            "subscription_id": item["subscription_id"],
            "nickname": item.get("nickname"),
            "plant_or_crop": plan.canonical_crop,
            "location": plan.location.model_dump(),
            "notifications": [n.model_dump() for n in plan.notifications],
        })
    return {"reference_date": ref.isoformat(), "subscriptions_checked": len(alerts), "alerts": alerts}


@router.post("/reminders/subscriptions/{subscription_id}/complete")
def complete_care_activity(subscription_id: str, payload: MarkCareDoneRequest) -> dict:
    """Mark watering, fertilizing, or pruning as completed and update the Excel record."""
    completed_on = payload.completed_date or date.today()
    updated = subscription_store.mark_done(subscription_id, payload.activity, completed_on)
    if not updated:
        raise HTTPException(status_code=404, detail=f"Subscription '{subscription_id}' not found")
    maintenance_store.add_log({
        "user_id": updated.get("user_id") or "default_user",
        "subscription_id": subscription_id,
        "plant_or_crop": updated.get("plant_or_crop") or "Crop",
        "location": updated.get("location") or "",
        "activity_type": payload.activity,
        "task_id": f"activity-{payload.activity}",
        "task_title": f"Marked {payload.activity} completed",
        "completed_date": completed_on,
        "notes": "Updated via subscription tracker",
    })
    return {"status": "updated", "subscription": updated}


@router.get("/maintenance/logs")
def list_maintenance_logs(
    user_id: Optional[str] = Query(default=None),
    plant_or_crop: Optional[str] = Query(default=None),
    limit: int = Query(default=100, ge=1, le=500),
) -> dict:
    """List saved crop maintenance & checklist logs from the Excel Maintenance_History sheet."""
    logs = maintenance_store.list_logs(user_id=user_id, plant_or_crop=plant_or_crop, limit=limit)
    return {"count": len(logs), "logs": logs}


@router.post("/maintenance/logs")
def create_maintenance_log(payload: MaintenanceLogCreate) -> dict:
    """Log a completed field checklist task or care activity into the Excel Maintenance_History sheet."""
    completed_on = payload.completed_date or date.today()
    rec = maintenance_store.add_log({**payload.model_dump(), "completed_date": completed_on})
    if payload.subscription_id and payload.activity_type in ("watering", "fertilizing", "pruning"):
        subscription_store.mark_done(payload.subscription_id, payload.activity_type, completed_on)
    return {"status": "logged", "log": rec}


@router.delete("/maintenance/logs/{log_id}")
def delete_maintenance_log(log_id: str) -> dict:
    """Remove a maintenance log entry from Excel (e.g., undo/uncheck today's task)."""
    if not maintenance_store.delete_log(log_id):
        raise HTTPException(status_code=404, detail=f"Maintenance log '{log_id}' not found")
    return {"status": "deleted", "log_id": log_id}
