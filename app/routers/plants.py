"""Location, crop filtering, and care-plan endpoints."""

from __future__ import annotations

from typing import Optional
from fastapi import APIRouter, Query

from app.models import CarePlanRequest, CarePlanResponse, LocationInput, LocationResolution
from app.services.excel_db_service import db_service
from app.services.location_service import resolve_location
from app.services.reminder_engine import reminder_engine

router = APIRouter(prefix="/api", tags=["Plants & Care Plans"])


@router.post("/location/resolve", response_model=LocationResolution)
def resolve_user_location(payload: LocationInput) -> LocationResolution:
    """Ask/resolve user location to country & subregion for dataset crop filtering."""
    return resolve_location(payload)


@router.get("/plants/by-location")
def get_plants_by_location(
    location: Optional[str] = Query(default=None, description="City, state, or country e.g. 'Pune, India'"),
    country: Optional[str] = Query(default=None, description="Explicit country e.g. 'India', 'Pakistan', 'Bangladesh'"),
    region: Optional[str] = Query(default=None, description="Optional subregion e.g. 'North India', 'South India'"),
    latitude: Optional[float] = Query(default=None),
    longitude: Optional[float] = Query(default=None),
) -> dict:
    """Filter available crops and plants from the Excel database based on user's country/location."""
    loc = resolve_location(
        LocationInput(
            location=location,
            country=country,
            region=region,
            latitude=latitude,
            longitude=longitude,
        )
    )
    if loc.needs_location_prompt:
        return {
            "status": "location_required",
            "location": loc.model_dump(),
            "message": loc.prompt_message,
        }
    data = db_service.list_crops_by_location(loc)
    return {"status": "ok", **data}


@router.get("/plants/search")
def search_plants(
    q: str = Query(..., min_length=1, description="Plant or crop keyword"),
) -> dict:
    """Search matching plant/crop names across all 6 Excel datasets."""
    db_service.ensure_loaded()
    ql = q.strip().lower()
    canonical, aliases = db_service.resolve_crop_terms(q)
    matches: dict[str, list[str]] = {}

    sheet_cols = [
        ("Indoor_Plant_Health", ("Species", "Plant_ID")),
        ("Plant_Care_Guide", ("plant_name", "Plant Name")),
        ("Crop_Irrigation_Cycles", ("CropType",)),
        ("Smart_Farm_Sensors", ("crop_type",)),
        ("Indian_Subcontinent_Care", ("crop_name",)),
        ("Crop_NPK_Recommendations", ("label",)),
    ]
    for sheet, cols in sheet_cols:
        found_set: set[str] = set()
        for r in db_service.sheets.get(sheet, []):
            val = next((r.get(c) for c in cols if r.get(c)), None)
            if not val:
                continue
            sval = str(val).strip()
            if ql in sval.lower() or any(a.lower() in sval.lower() for a in aliases):
                found_set.add(sval)
        if found_set:
            matches[sheet] = sorted(found_set)

    return {
        "query": q,
        "canonical_crop": canonical,
        "aliases": aliases,
        "matches_by_sheet": matches,
    }


@router.post("/care-plan", response_model=CarePlanResponse)
def create_care_plan(req: CarePlanRequest) -> CarePlanResponse:
    """Generate full dataset-backed care plan, timely notifications, remedies, and other-countries comparison."""
    return reminder_engine.generate_care_plan(req)
