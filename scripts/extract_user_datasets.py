"""Copy and inspect raw CSV datasets into datasets/raw/ from a configurable source folder."""

from __future__ import annotations

import csv
import os
import shutil
from pathlib import Path

SOURCE_DIR = Path(os.getenv("FARMCARE_SOURCE_DIR", ".")).resolve()

UPLOAD_MAP = {
    "01_indoor_plant_health.csv": SOURCE_DIR / "indoor_plant_health_cleaned.csv",
    "02_plant_care_guide.csv": SOURCE_DIR / "plants_cleaned.csv",
    "03_crop_irrigation_cycles.csv": SOURCE_DIR / "datasets_-_datasets.csv",
    "04_smart_farm_sensors.csv": SOURCE_DIR / "Smart_Farming_Crop_Yield_2024.csv",
    "06_crop_npk_recommendations.csv": SOURCE_DIR / "crop_recommendation.csv",
}

RAW_DIR = Path(__file__).resolve().parent.parent / "datasets" / "raw"


def main() -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    for target_name, src in UPLOAD_MAP.items():
        dst = RAW_DIR / target_name
        shutil.copy2(src, dst)
        with dst.open("r", encoding="utf-8", errors="replace", newline="") as f:
            reader = list(csv.reader(f))
        header = reader[0] if reader else []
        rows = max(0, len(reader) - 1)
        print(f"{target_name}: {rows} rows | cols={header}")


if __name__ == "__main__":
    main()
