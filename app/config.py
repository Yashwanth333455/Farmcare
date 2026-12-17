"""Application configuration, directory paths, and country/region definitions."""

from __future__ import annotations

import base64
import os
from pathlib import Path

from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent.parent
load_dotenv(BASE_DIR / ".env")


def _derive_clerk_frontend_api(pk: str) -> str:
    if os.getenv("CLERK_FRONTEND_API"):
        return os.getenv("CLERK_FRONTEND_API", "").rstrip("/")
    if not pk or "_" not in pk:
        return ""
    try:
        encoded = pk.split("_", 2)[-1]
        pad = "=" * (-len(encoded) % 4)
        domain = base64.b64decode(encoded + pad).decode("utf-8").rstrip("$")
        return f"https://{domain}" if domain else ""
    except Exception:
        return ""


CLERK_PUBLISHABLE_KEY = os.getenv("NEXT_PUBLIC_CLERK_PUBLISHABLE_KEY") or os.getenv("CLERK_PUBLISHABLE_KEY", "")
CLERK_SECRET_KEY = os.getenv("CLERK_SECRET_KEY", "")
CLERK_FRONTEND_API = _derive_clerk_frontend_api(CLERK_PUBLISHABLE_KEY)
CLERK_JWKS_URL = os.getenv("CLERK_JWKS_URL") or (f"{CLERK_FRONTEND_API}/.well-known/jwks.json" if CLERK_FRONTEND_API else "")
DATASETS_DIR = BASE_DIR / "datasets"
RAW_DATASETS_DIR = DATASETS_DIR / "raw"
EXCEL_DB_DIR = DATASETS_DIR / "excel_db"
EXPORTS_DIR = BASE_DIR / "exports"
USER_DATA_DIR = BASE_DIR / "data"
FRONTEND_DIR = BASE_DIR / "frontend"

MASTER_EXCEL_DB = EXCEL_DB_DIR / "plant_care_master_database.xlsx"
SUPPLEMENT_EXCEL_DB = EXCEL_DB_DIR / "05_indian_subcontinent_supplement.xlsx"
USER_PLANTS_EXCEL_DB = USER_DATA_DIR / "user_plant_subscriptions.xlsx"
USERS_EXCEL_DB = USER_DATA_DIR / "users.xlsx"

DATASET_FILES = {
    "01_indoor_plant_health": EXCEL_DB_DIR / "01_indoor_plant_health.xlsx",
    "02_plant_care_guide": EXCEL_DB_DIR / "02_plant_care_guide.xlsx",
    "03_crop_irrigation_cycles": EXCEL_DB_DIR / "03_crop_irrigation_cycles.xlsx",
    "04_smart_farm_sensors": EXCEL_DB_DIR / "04_smart_farm_sensors.xlsx",
    "05_indian_subcontinent_supplement": EXCEL_DB_DIR / "05_indian_subcontinent_supplement.xlsx",
    "06_crop_npk_recommendations": EXCEL_DB_DIR / "06_crop_npk_recommendations.xlsx",
    "plant_care_master_database": MASTER_EXCEL_DB,
}

INDIAN_SUBCONTINENT_COUNTRIES = [
    "India",
    "Pakistan",
    "Bangladesh",
    "Nepal",
    "Sri Lanka",
    "Bhutan",
    "Maldives",
]

# Maps region labels in Dataset 4 and Dataset 5 to canonical Country & Subregion
REGION_TO_COUNTRY = {
    "north india": ("India", "North India"),
    "south india": ("India", "South India"),
    "east india": ("India", "East India"),
    "west india": ("India", "West India"),
    "central india": ("India", "Central India"),
    "northeast india": ("India", "Northeast India"),
    "india": ("India", "All India"),
    "pakistan": ("Pakistan", "Pakistan (Indus Basin)"),
    "bangladesh": ("Bangladesh", "Bangladesh (Bengal Delta)"),
    "nepal": ("Nepal", "Nepal (Terai & Mid-Hills)"),
    "sri lanka": ("Sri Lanka", "Sri Lanka (Wet & Dry Zones)"),
    "bhutan": ("Bhutan", "Bhutan (Himalayan Valleys)"),
    "maldives": ("Maldives", "Maldives (Atoll Islands)"),
    "south usa": ("USA", "South USA"),
    "central usa": ("USA", "Central USA"),
    "usa": ("USA", "USA"),
    "united states": ("USA", "USA"),
    "east africa": ("East Africa", "East Africa"),
}
