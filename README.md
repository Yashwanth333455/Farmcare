# FarmCare — Plant Care Reminder Application

Excel-backed Plant & Crop Care Reminder Application built with **FastAPI**, **OpenPyXL**, **ReportLab**, and a connected **Vanilla JS SPA** (`frontend/`) with Clerk authentication and GPS/district-state location resolution.

## Features

1. **Microsoft Excel Database (`datasets/excel_db/`)**:
   - Unified multi-sheet `plant_care_master_database.xlsx` (9 sheets) and standalone `.xlsx` workbooks built by `scripts/build_excel_database.py`:
     - `01_indoor_plant_health.xlsx` (1,000 rows, 19 columns, cleaned `Species`, `Humidity_pct`, `Soil_Moisture_pct`, and conflict flags)
     - `02_plant_care_guide.xlsx` (592 deduplicated UTF-8 rows, snake_case fields with `watering` & `watering_original`)
     - `03_crop_irrigation_cycles.xlsx` (501 rows, 9 crops, `CropDays` / `SoilMoisture` / `Irrigation`)
     - `04_smart_farm_sensors.xlsx` (500 rows across North India, South India, South USA, Central USA, East Africa)
     - `05_indian_subcontinent_supplement.xlsx` (52 rows strictly scoped to **India, Pakistan, Bangladesh, Nepal, Sri Lanka, and Bhutan**)
     - `06_crop_npk_recommendations.xlsx` (2,200 rows across 22 crops with `N`, `P`, `K`, `temperature`, `humidity`, `ph`, and `rainfall` targets)
   - Downloadable for review via `GET /api/datasets/download/{dataset_name}?format=xlsx` (or `format=csv`).

2. **Authentication & Location Resolution**:
   - Supports **Clerk** sign-in/signup (Google OAuth + SPA `/login/sso-callback` handler) as well as fallback local auth (`@gmail.com` / email / password).
   - Resolves city, district, state, or GPS coordinates to country/subregion (`South India` / `North India` dataset selection) and compares practices across other regions/countries (*"If You Are In Other Countries"*).
   - Per-user dashboard & history isolation (`Subscriptions` and `Maintenance_History` sheets stored locally in `data/`, excluded from version control).

3. **Timely Notification Engine & Dynamic Maintenance Checklist**:
   - Generates priority-ranked reminders (`CRITICAL`, `HIGH`, `MEDIUM`, `LOW`) for **Watering**, **Fertilizing**, **Pruning**, **Pest Control**, **Disease Care**, **Soil & Moisture**, **Sunlight & Microclimate**, and **Harvest & Stage**.
   - Auto-generates crop-specific maintenance checklist items from matched Excel datasets and syncs completed tasks and activity logs (`watering`, `fertilizing`, `pruning`, notes) back to the `Maintenance_History` Excel sheet.

4. **Downloadable Reports**:
   - **Excel (`.xlsx`)**: `POST /api/export/excel` (Timely Notifications, 30-Day Care Schedule Calendar, Remedies & IPM, Other Countries Comparison, Crop Maintenance Checklist, Dataset Records Fetched).
   - **PDF (`.pdf`)**: `POST /api/export/pdf` (multi-section landscape PDF report).

## Setup & Quick Start

```powershell
# 1. Create virtual environment & install dependencies
python -m venv .venv
.\.venv\Scripts\pip.exe install -r requirements.txt

# 2. Configure environment variables (optional for Clerk OAuth)
copy .env.example .env
# Edit .env with your own Clerk keys; never commit .env

# 3. Build/refresh Excel database files
.\.venv\Scripts\python.exe scripts\build_excel_database.py

# 4. Run the web application & API server
.\.venv\Scripts\uvicorn.exe app.main:app --host 127.0.0.1 --port 8000

# 5. Run the automated test suite
.\.venv\Scripts\python.exe -m pytest -v
```

Open the app at `http://127.0.0.1:8000` (Swagger API docs at `http://127.0.0.1:8000/docs`).
