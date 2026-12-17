"""Dataset inspection and download endpoints (inbuilt + newly added Indian Subcontinent dataset)."""

from __future__ import annotations

from fastapi import APIRouter, HTTPException, Query
from fastapi.responses import FileResponse

from app.config import DATASET_FILES, RAW_DATASETS_DIR
from app.services.excel_db_service import db_service

router = APIRouter(prefix="/api/datasets", tags=["Datasets (Download & Review)"])

DATASET_DESCRIPTIONS = {
    "01_indoor_plant_health": "Inbuilt Dataset 1 (Cleaned): Indoor Plant Health & Monitoring (1000 rows, 19 cols, standardized Species/Humidity_pct/Soil_Moisture_pct and conflict flags).",
    "02_plant_care_guide": "Inbuilt Dataset 2 (Cleaned): General Plant Care Guide (592 deduplicated UTF-8 rows, snake_case cols, grouped watering + watering_original).",
    "03_crop_irrigation_cycles": "Inbuilt Dataset 3: Crop Irrigation Cycles (501 rows, 9 crops, CropDays/SoilMoisture/Irrigation triggers).",
    "04_smart_farm_sensors": "Inbuilt Dataset 4: Regional Smart Farm Sensors (500 rows across North India, South India, South USA, Central USA, East Africa).",
    "05_indian_subcontinent_supplement": (
        "NEWLY ADDED DATASET (Indian Subcontinent Only): ICAR / TNAU Agritech / KVK / FAO Crop Calendar data "
        "covering India (North, South, East, West, Central, Northeast), Pakistan, Bangladesh, Nepal, Sri Lanka, and Bhutan "
        "with watering, fertilizing, pruning schedules, and IPM remedies."
    ),
    "06_crop_npk_recommendations": (
        "NEWLY ADDED DATASET: Crop Soil NPK & Climate Recommendations (2200 rows across 22 crops: rice, maize, pulses, fruits, cotton, jute, coffee "
        "with N, P, K, temperature, humidity, pH, and rainfall targets)."
    ),
    "plant_care_master_database": "Unified Multi-Sheet Excel Master Database (all 6 datasets + Plant_Synonyms + Remedies_Lookup + Country_Agro_Zones).",
}


@router.get("")
def list_datasets() -> dict:
    """List all inbuilt Excel datasets and the newly added Indian Subcontinent dataset with download URLs."""
    db_service.ensure_loaded()
    sheet_row_counts = {name: len(rows) for name, rows in db_service.sheets.items()}
    items = []
    for key, path in DATASET_FILES.items():
        items.append({
            "dataset_id": key,
            "filename_xlsx": path.name,
            "exists": path.exists(),
            "size_bytes": path.stat().st_size if path.exists() else 0,
            "description": DATASET_DESCRIPTIONS.get(key, ""),
            "is_newly_added_indian_subcontinent_dataset": key == "05_indian_subcontinent_supplement",
            "download_xlsx_url": f"/api/datasets/download/{key}?format=xlsx",
            "download_csv_url": f"/api/datasets/download/{key}?format=csv" if key != "plant_care_master_database" else None,
        })
    return {
        "datasets": items,
        "master_sheet_row_counts": sheet_row_counts,
    }


@router.get("/download/{dataset_name}")
def download_dataset(
    dataset_name: str,
    format: str = Query(default="xlsx", pattern="^(xlsx|csv)$"),
) -> FileResponse:
    """Download any inbuilt or supplemental dataset in Excel (.xlsx) or CSV (.csv) format for review."""
    if dataset_name not in DATASET_FILES:
        raise HTTPException(
            status_code=404,
            detail=f"Dataset '{dataset_name}' not found. Available: {list(DATASET_FILES.keys())}",
        )
    if format == "csv":
        if dataset_name == "plant_care_master_database":
            raise HTTPException(status_code=400, detail="Master multi-sheet database is only available as .xlsx")
        csv_path = RAW_DATASETS_DIR / f"{dataset_name}.csv"
        if not csv_path.exists():
            raise HTTPException(status_code=404, detail=f"CSV file missing: {csv_path.name}")
        return FileResponse(path=csv_path, media_type="text/csv", filename=csv_path.name)

    xlsx_path = DATASET_FILES[dataset_name]
    if not xlsx_path.exists():
        raise HTTPException(status_code=404, detail=f"Excel file missing: {xlsx_path.name}")
    return FileResponse(
        path=xlsx_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=xlsx_path.name,
    )
