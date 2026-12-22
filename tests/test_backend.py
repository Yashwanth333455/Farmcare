"""End-to-end tests for the Plant Care Reminder Backend API."""

from __future__ import annotations

from io import BytesIO
import openpyxl
from fastapi.testclient import TestClient

from app.config import INDIAN_SUBCONTINENT_COUNTRIES
from app.main import app


client = TestClient(app)


def test_health_and_excel_db_loaded() -> None:
    resp = client.get("/health")
    assert resp.status_code == 200
    data = resp.json()
    assert data["status"] == "healthy"
    assert data["excel_database_loaded"] is True
    assert data["sheets"]["Indoor_Plant_Health"] == 1000
    assert data["sheets"]["Plant_Care_Guide"] == 592
    assert data["sheets"]["Crop_Irrigation_Cycles"] == 501
    assert data["sheets"]["Smart_Farm_Sensors"] == 500
    assert data["sheets"]["Indian_Subcontinent_Care"] >= 30
    assert data["sheets"]["Crop_NPK_Recommendations"] == 2200


def test_missing_location_prompts_user() -> None:
    resp = client.post("/api/care-plan", json={"plant_or_crop": "Wheat"})
    assert resp.status_code == 200
    data = resp.json()
    assert data["status"] == "location_required"
    assert data["location"]["needs_location_prompt"] is True
    assert "location" in data["location"]["prompt_message"].lower()


def test_filter_crops_by_indian_subcontinent_countries() -> None:
    for loc_str, expected_country in [
        ("Ludhiana, India", "India"),
        ("Lahore, Pakistan", "Pakistan"),
        ("Dhaka, Bangladesh", "Bangladesh"),
        ("Kathmandu, Nepal", "Nepal"),
        ("Colombo, Sri Lanka", "Sri Lanka"),
        ("Thimphu, Bhutan", "Bhutan"),
    ]:
        resp = client.get("/api/plants/by-location", params={"location": loc_str})
        assert resp.status_code == 200
        data = resp.json()
        assert data["status"] == "ok"
        assert data["location"]["country"] == expected_country
        assert data["location"]["is_indian_subcontinent"] is True
        assert len(data["indian_subcontinent_filtered_crops"]) >= 2


def test_wheat_north_india_care_plan_and_other_countries_comparison() -> None:
    resp = client.post(
        "/api/care-plan",
        json={
            "plant_or_crop": "Wheat",
            "location": "Lucknow, India",
            "sowing_date": "2026-11-15",
            "last_watered_date": "2026-11-20",
            "last_fertilized_date": "2026-11-15",
            "reference_date": "2026-12-17",
            "current_soil_moisture_pct": 22.0,
            "crop_disease_status": "Moderate",
        },
    )
    assert resp.status_code == 200
    data = resp.json()
    assert data["status"] == "ok"
    assert data["location"]["country"] == "India"
    assert data["location"]["subregion"] == "North India"
    assert any("03_crop_irrigation_cycles.xlsx" in d for d in data["datasets_fetched"])
    assert any("04_smart_farm_sensors.xlsx" in d for d in data["datasets_fetched"])
    assert any("05_indian_subcontinent_supplement.xlsx" in d for d in data["datasets_fetched"])

    categories = {n["category"] for n in data["notifications"]}
    assert {"Watering", "Fertilizing", "Pruning", "Pest Control", "Disease Care", "Harvest & Stage"}.issubset(categories)

    # Check cross-country comparison ("Suppose if you are in other countries like...")
    other_countries = {c["country"] for c in data["other_countries_comparison"] if not c["is_user_country"]}
    assert "USA" in other_countries
    assert "East Africa" in other_countries
    assert "Pakistan" in other_countries
    assert len(data["remedies"]) >= 2


def test_synonym_resolution_money_plant_and_remedies() -> None:
    resp = client.post(
        "/api/care-plan",
        json={
            "plant_or_crop": "Money Plant",
            "location": "Bengaluru, India",
            "last_watered_date": "2026-12-10",
            "reference_date": "2026-12-17",
            "observed_health_notes": "Yellowing leaves",
            "observed_pest": "Fungus gnats",
            "pest_severity": "High",
        },
    )
    assert resp.status_code == 200
    data = resp.json()
    assert data["canonical_crop"] == "Epipremnum aureum"
    assert "indoor_plant_health" in data["dataset_summary"]
    assert "plant_care_guide" in data["dataset_summary"]
    remedy_names = {r["issue_name"] for r in data["remedies"]}
    assert "Yellowing leaves" in remedy_names
    assert "Fungus gnats" in remedy_names


def test_excel_and_pdf_exports() -> None:
    payload = {
        "plant_or_crop": "Tomato",
        "location": "Hyderabad, India",
        "sowing_date": "2026-10-15",
        "last_watered_date": "2026-12-12",
        "last_fertilized_date": "2026-11-25",
        "last_pruned_date": "2026-11-30",
        "reference_date": "2026-12-17",
        "observed_pest": "Whiteflies",
        "pest_severity": "Moderate",
    }
    xl_resp = client.post("/api/export/excel", json=payload)
    assert xl_resp.status_code == 200
    assert "spreadsheetml" in xl_resp.headers["content-type"]
    wb = openpyxl.load_workbook(BytesIO(xl_resp.content))
    assert set(wb.sheetnames) == {
        "Timely_Notifications",
        "Care_Schedule_Calendar",
        "Remedies_and_IPM",
        "Other_Countries_Comparison",
        "Crop_Maintenance_Checklist",
        "Dataset_Records_Fetched",
    }

    pdf_resp = client.post("/api/export/pdf", json=payload)
    assert pdf_resp.status_code == 200
    assert pdf_resp.headers["content-type"] == "application/pdf"
    assert pdf_resp.content.startswith(b"%PDF-")
    assert len(pdf_resp.content) > 2000


def test_datasets_download_and_indian_subcontinent_only_supplement() -> None:
    list_resp = client.get("/api/datasets")
    assert list_resp.status_code == 200
    ds_ids = {d["dataset_id"] for d in list_resp.json()["datasets"]}
    assert "05_indian_subcontinent_supplement" in ds_ids
    assert "06_crop_npk_recommendations" in ds_ids
    assert "plant_care_master_database" in ds_ids

    dl_npk = client.get("/api/datasets/download/06_crop_npk_recommendations", params={"format": "xlsx"})
    assert dl_npk.status_code == 200
    assert dl_npk.content.startswith(b"PK")

    dl_resp = client.get("/api/datasets/download/05_indian_subcontinent_supplement", params={"format": "xlsx"})
    assert dl_resp.status_code == 200
    wb = openpyxl.load_workbook(BytesIO(dl_resp.content))
    ws = wb.active
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    country_col = headers.index("country") + 1
    countries_in_supplement = {ws.cell(r, country_col).value for r in range(2, ws.max_row + 1)}
    assert countries_in_supplement.issubset(set(INDIAN_SUBCONTINENT_COUNTRIES))


def test_subscription_lifecycle(tmp_path, monkeypatch) -> None:
    from app.services import reminder_engine as re_mod

    test_sub_file = tmp_path / "test_subs.xlsx"
    monkeypatch.setattr(re_mod.subscription_store, "path", test_sub_file)

    create_resp = client.post(
        "/api/reminders/subscriptions",
        json={
            "user_id": "test_farmer",
            "plant_or_crop": "Rice",
            "nickname": "Kharif Plot A",
            "location": "Dhaka, Bangladesh",
            "last_watered_date": "2026-12-10",
        },
    )
    assert create_resp.status_code == 200
    sub_id = create_resp.json()["subscription"]["subscription_id"]

    due_resp = client.get("/api/reminders/due", params={"user_id": "test_farmer", "reference_date": "2026-12-17"})
    assert due_resp.status_code == 200
    assert due_resp.json()["subscriptions_checked"] >= 1

    done_resp = client.post(
        f"/api/reminders/subscriptions/{sub_id}/complete",
        json={"activity": "watering", "completed_date": "2026-12-17"},
    )
    assert done_resp.status_code == 200
    assert done_resp.json()["subscription"]["last_watered_date"] == "2026-12-17"


def test_pakistan_comparison_does_not_mark_india_as_user_country() -> None:
    resp = client.post(
        "/api/care-plan",
        json={"plant_or_crop": "Cotton", "location": "Lahore, Pakistan", "reference_date": "2026-12-17"},
    )
    assert resp.status_code == 200
    data = resp.json()
    assert data["location"]["country"] == "Pakistan"
    for row in data["other_countries_comparison"]:
        if row["country"] == "India":
            assert row["is_user_country"] is False
        if row["country"] == "Pakistan":
            assert row["is_user_country"] is True


def test_auth_signup_login_google_authenticator_gmail_and_location(tmp_path, monkeypatch) -> None:
    from app.services import auth_service as auth_mod

    monkeypatch.setattr(auth_mod.auth_service, "users_path", tmp_path / "test_users.xlsx")
    auth_mod.auth_service.sessions.clear()

    # 1. Signup without location -> prompts for location
    no_loc = client.post(
        "/api/auth/register",
        json={
            "name": "Ravi",
            "identity": "ravi@example.com",
            "password": "password123",
        },
    )
    assert no_loc.status_code == 200
    assert no_loc.json()["status"] == "location_required"
    assert no_loc.json()["needs_location_prompt"] is True

    # 2. Signup with location + Google Authenticator enabled
    reg = client.post(
        "/api/auth/register",
        json={
            "name": "Ravi",
            "identity": "ravi@example.com",
            "password": "password123",
            "location": "Pune, India",
            "enable_google_authenticator": True,
        },
    )
    assert reg.status_code == 200
    reg_data = reg.json()
    assert reg_data["status"] == "ok"
    assert reg_data["user"]["location"]["country"] == "India"
    assert reg_data["user"]["location"]["subregion"] == "West India"
    assert reg_data["totp_setup"]["secret"]
    secret = reg_data["totp_setup"]["secret"]
    assert reg_data["filtered_crops_preview"]["location"]["country"] == "India"

    # 3. Login without TOTP code -> requires Google Authenticator 6-digit code
    login_no_totp = client.post(
        "/api/auth/login",
        json={"identity": "ravi@example.com", "password": "password123"},
    )
    assert login_no_totp.status_code == 200
    assert login_no_totp.json()["status"] == "totp_required"
    assert login_no_totp.json()["requires_totp"] is True

    # 4. Login with valid Google Authenticator TOTP code + new location
    code = auth_mod.compute_totp(secret)
    login_ok = client.post(
        "/api/auth/login",
        json={
            "identity": "ravi@example.com",
            "password": "password123",
            "totp_code": code,
            "location": "Dhaka, Bangladesh",
        },
    )
    assert login_ok.status_code == 200
    ok_data = login_ok.json()
    assert ok_data["status"] == "ok"
    assert ok_data["user"]["location"]["country"] == "Bangladesh"
    assert ok_data["filtered_crops_preview"]["location"]["country"] == "Bangladesh"

    # 5. Gmail signup requires location if new, then succeeds with GPS/location + TOTP setup
    gmail_no_loc = client.post("/api/auth/gmail", json={"gmail": "asha.farm@gmail.com"})
    assert gmail_no_loc.status_code == 200
    assert gmail_no_loc.json()["needs_location_prompt"] is True

    gmail_ok = client.post(
        "/api/auth/gmail",
        json={"gmail": "asha.farm@gmail.com", "location": "Kathmandu, Nepal"},
    )
    assert gmail_ok.status_code == 200
    g_data = gmail_ok.json()
    assert g_data["status"] == "ok"
    assert g_data["user"]["auth_provider"] == "gmail"
    assert g_data["user"]["location"]["country"] == "Nepal"
    g_token = g_data["access_token"]

    # Enable Google Authenticator on Gmail account
    setup_res = client.post("/api/auth/totp/setup", headers={"Authorization": f"Bearer {g_token}"})
    assert setup_res.status_code == 200
    g_secret = setup_res.json()["secret"]
    g_code = auth_mod.compute_totp(g_secret)
    en_res = client.post(
        "/api/auth/totp/enable",
        json={"identity": "asha.farm@gmail.com", "totp_code": g_code},
        headers={"Authorization": f"Bearer {g_token}"},
    )
    assert en_res.status_code == 200
    assert en_res.json()["user"]["totp_enabled"] is True

    # Gmail login now enforces Google Authenticator code
    gmail_totp_req = client.post("/api/auth/gmail", json={"gmail": "asha.farm@gmail.com"})
    assert gmail_totp_req.json()["requires_totp"] is True

    gmail_totp_ok = client.post(
        "/api/auth/gmail",
        json={"gmail": "asha.farm@gmail.com", "totp_code": auth_mod.compute_totp(g_secret)},
    )
    assert gmail_totp_ok.json()["status"] == "ok"


def test_frontend_static_assets_served() -> None:
    for path in ["/", "/login", "/login/sso-callback", "/register", "/register/sso-callback", "/sso-callback", "/app.js", "/styles.css", "/icons/sprout.svg", "/icons/user-round.svg"]:
        resp = client.get(path)
        assert resp.status_code == 200
    js_text = client.get("/app.js").text
    assert "restoreUserDashboardState" in js_text
    assert "handleRedirectCallback" in js_text
    assert "@clerk/clerk-js@5" in js_text
    assert "ALLOWED_ICONS" in js_text
    assert "syncSessionFromCookie" in js_text
    assert "d.loc" not in js_text
    assert "setup-totp-btn" not in js_text
    assert "#mycrop" in js_text


def test_clerk_config_and_rs256_jwt_location_sync(tmp_path, monkeypatch) -> None:
    from types import SimpleNamespace
    import jwt
    from cryptography.hazmat.primitives.asymmetric import rsa
    from app.routers import auth as auth_router
    from app.services import auth_service as auth_mod
    from app.services import clerk_service as clerk_mod

    test_clerk_api = "https://clerk.example.test"
    monkeypatch.setattr(auth_router, "CLERK_PUBLISHABLE_KEY", "pk_test_demo_key")
    monkeypatch.setattr(auth_router, "CLERK_FRONTEND_API", test_clerk_api)
    monkeypatch.setattr(clerk_mod, "CLERK_FRONTEND_API", test_clerk_api)
    monkeypatch.setattr(auth_mod.auth_service, "users_path", tmp_path / "clerk_users.xlsx")
    auth_mod.auth_service.sessions.clear()

    cfg = client.get("/api/auth/clerk/config")
    assert cfg.status_code == 200
    assert cfg.json()["enabled"] is True
    assert cfg.json()["publishable_key"].startswith("pk_test_")
    assert cfg.json()["frontend_api"] == test_clerk_api

    # Generate an ephemeral RSA keypair to sign a real RS256 Clerk-shaped JWT offline
    priv_key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    pub_key = priv_key.public_key()
    token = jwt.encode(
        {"sub": "user_clerk_test_01", "iss": test_clerk_api, "email": "farmer.test@gmail.com"},
        priv_key,
        algorithm="RS256",
    )

    monkeypatch.setattr(
        clerk_mod.clerk_service,
        "_get_jwks_client",
        lambda: SimpleNamespace(get_signing_key_from_jwt=lambda _t: SimpleNamespace(key=pub_key)),
    )
    monkeypatch.setattr(clerk_mod.clerk_service, "fetch_clerk_user", lambda _uid: {})
    monkeypatch.setattr(clerk_mod.clerk_service, "push_location_metadata_to_clerk", lambda *_a: None)

    # First Clerk sync without location -> prompts for location
    r1 = client.post(
        "/api/auth/clerk/sync",
        json={"email": "farmer.test@gmail.com", "name": "Asha"},
        headers={"Authorization": f"Bearer {token}"},
    )
    assert r1.status_code == 200
    assert r1.json()["status"] == "location_required"
    assert r1.json()["needs_location_prompt"] is True

    # Second Clerk sync with location -> stores in Excel & returns country-filtered crops
    r2 = client.post(
        "/api/auth/clerk/sync",
        json={"email": "farmer.test@gmail.com", "name": "Asha", "location": "Hyderabad, India", "totp_enabled": True},
        headers={"Authorization": f"Bearer {token}"},
    )
    assert r2.status_code == 200
    d2 = r2.json()
    assert d2["status"] == "ok"
    assert d2["user"]["auth_provider"] == "clerk_gmail"
    assert d2["user"]["totp_enabled"] is True
    assert d2["user"]["location"]["country"] == "India"
    assert d2["user"]["location"]["subregion"] == "South India"
    assert d2["filtered_crops_preview"]["location"]["country"] == "India"

    # Subsequent Clerk login without passing location -> remembers saved location
    r3 = client.post(
        "/api/auth/clerk/sync",
        json={"email": "farmer.test@gmail.com"},
        headers={"Authorization": f"Bearer {token}"},
    )
    assert r3.status_code == 200
    assert r3.json()["status"] == "ok"
    assert r3.json()["user"]["location"]["subregion"] == "South India"


def test_gps_detect_exact_district_state_and_south_north_datasets(monkeypatch) -> None:
    from app.services import location_service as loc_mod

    # Mock South Indian state GPS (e.g., Telangana)
    monkeypatch.setattr(
        loc_mod,
        "reverse_geocode_coords",
        lambda _lat, _lon: {
            "locality": "Hyderabad",
            "district": "Ranga Reddy District",
            "state": "Telangana",
            "country": "India",
        },
    )
    south_res = client.post("/api/location/resolve", json={"latitude": 17.385, "longitude": 78.4867})
    assert south_res.status_code == 200
    sd = south_res.json()
    assert sd["district"] == "Ranga Reddy District"
    assert sd["state"] == "Telangana"
    assert sd["subregion"] == "South India"
    assert sd["matched_dataset_regions"] == ["South India"]
    assert "Ranga Reddy District" in sd["exact_location"]
    assert "Telangana" in sd["exact_location"]

    # Mock North Indian state GPS (e.g., Punjab)
    monkeypatch.setattr(
        loc_mod,
        "reverse_geocode_coords",
        lambda _lat, _lon: {
            "locality": "Ludhiana",
            "district": "Ludhiana District",
            "state": "Punjab",
            "country": "India",
        },
    )
    north_res = client.post("/api/location/resolve", json={"latitude": 30.901, "longitude": 75.8573})
    assert north_res.status_code == 200
    nd = north_res.json()
    assert nd["district"] == "Ludhiana District"
    assert nd["state"] == "Punjab"
    assert nd["subregion"] == "North India"
    assert nd["matched_dataset_regions"] == ["North India"]
    assert "Ludhiana District" in nd["exact_location"]
    assert "Punjab" in nd["exact_location"]


def test_care_plan_accepts_blank_optional_strings() -> None:
    resp = client.post(
        "/api/care-plan",
        json={
            "plant_or_crop": "Rice",
            "location": "Hyderabad, India",
            "sowing_date": "",
            "current_soil_moisture_pct": "",
            "last_watered_date": "",
        },
    )
    assert resp.status_code == 200


def test_crop_npk_recommendations_dataset_integration() -> None:
    resp = client.post(
        "/api/care-plan",
        json={
            "plant_or_crop": "Chickpea",
            "location": "Bhopal, India",
            "reference_date": "2026-12-17",
        },
    )
    assert resp.status_code == 200
    data = resp.json()
    assert data["status"] == "ok"
    assert any("06_crop_npk_recommendations.xlsx" in d for d in data["datasets_fetched"])
    npk = data["dataset_summary"]["crop_npk_recommendations"]
    assert npk["matched_rows"] == 100
    assert npk["labels"] == ["chickpea"]
    assert npk["avg_n"] is not None
    assert npk["avg_p"] is not None
    assert npk["avg_k"] is not None
    assert npk["avg_ph"] is not None
    fert_notif = next(n for n in data["notifications"] if n["category"] == "Fertilizing")
    assert "NPK" in fert_notif["dataset_basis"]
    assert any("NPK" in item["title"] or "NPK" in item["details"] for item in data["maintenance_checklist"])


def test_dynamic_maintenance_checklist_and_excel_history_sync(tmp_path, monkeypatch) -> None:
    from app.services import reminder_engine as re_mod

    test_sub_file = tmp_path / "test_maint_subs.xlsx"
    monkeypatch.setattr(re_mod.subscription_store, "path", test_sub_file)

    # 1. Dynamic crop-specific checklist generated for Rice in South India
    plan_resp = client.post(
        "/api/care-plan",
        json={"plant_or_crop": "Rice", "location": "Hyderabad, India", "reference_date": "2026-12-17"},
    )
    assert plan_resp.status_code == 200
    checklist = plan_resp.json()["maintenance_checklist"]
    assert len(checklist) >= 5
    task_ids = {t["task_id"] for t in checklist}
    assert {"moisture-watering-check", "regional-field-care", "npk-ph-check", "pest-leaf-scouting"}.issubset(task_ids)

    # 2. Log checklist task + custom note into Excel Maintenance_History sheet
    log_resp = client.post(
        "/api/maintenance/logs",
        json={
            "user_id": "farmer_maint_1",
            "plant_or_crop": "Rice",
            "location": "Hyderabad, India",
            "activity_type": "checklist",
            "task_id": checklist[0]["task_id"],
            "task_title": checklist[0]["title"],
            "completed_date": "2026-12-17",
            "notes": "Verified 2-inch soil moisture",
        },
    )
    assert log_resp.status_code == 200
    log_id = log_resp.json()["log"]["log_id"]

    # 3. Verify Maintenance_History sheet in Excel workbook & GET endpoint
    list_resp = client.get("/api/maintenance/logs", params={"user_id": "farmer_maint_1", "plant_or_crop": "Rice"})
    assert list_resp.status_code == 200
    assert list_resp.json()["count"] == 1
    assert list_resp.json()["logs"][0]["log_id"] == log_id

    wb = openpyxl.load_workbook(test_sub_file)
    assert "Maintenance_History" in wb.sheetnames
    assert wb["Maintenance_History"].max_row == 2
    wb.close()

    # 4. Delete/undo entry
    del_resp = client.delete(f"/api/maintenance/logs/{log_id}")
    assert del_resp.status_code == 200
    assert client.get("/api/maintenance/logs", params={"user_id": "farmer_maint_1"}).json()["count"] == 0

    # 5. Per-user subscription & maintenance log isolation
    client.post(
        "/api/reminders/subscriptions",
        json={"user_id": "user_A", "plant_or_crop": "Wheat", "location": "Lucknow, India"},
    )
    client.post(
        "/api/reminders/subscriptions",
        json={"user_id": "user_B", "plant_or_crop": "Banana", "location": "Coimbatore, India"},
    )
    subs_a = client.get("/api/reminders/subscriptions", params={"user_id": "user_A"}).json()["subscriptions"]
    subs_b = client.get("/api/reminders/subscriptions", params={"user_id": "user_B"}).json()["subscriptions"]
    assert len(subs_a) == 1 and subs_a[0]["plant_or_crop"] == "Wheat"
    assert len(subs_b) == 1 and subs_b[0]["plant_or_crop"] == "Banana"


def test_security_httponly_cookie_and_excel_formula_sanitization(tmp_path, monkeypatch) -> None:
    from app.services import auth_service as auth_mod
    from app.services import reminder_engine as re_mod

    monkeypatch.setattr(auth_mod.auth_service, "users_path", tmp_path / "sec_users.xlsx")
    monkeypatch.setattr(re_mod.subscription_store, "path", tmp_path / "sec_subs.xlsx")
    auth_mod.auth_service.sessions.clear()

    # 1. Login sets HttpOnly farmcare_session cookie and authenticates /api/auth/me without Authorization header
    login_res = client.post(
        "/api/auth/gmail",
        json={"gmail": "sec.farmer@gmail.com", "name": "Sec Farmer", "location": "Pune, India"},
    )
    assert login_res.status_code == 200
    assert "farmcare_session=" in (login_res.headers.get("set-cookie") or "")
    assert "httponly" in (login_res.headers.get("set-cookie") or "").lower()

    me_res = client.get("/api/auth/me")
    assert me_res.status_code == 200
    assert me_res.json()["user"]["identity"] == "sec.farmer@gmail.com"

    logout_res = client.post("/api/auth/logout")
    assert logout_res.status_code == 200
    assert client.get("/api/auth/me").status_code == 401

    # 2. Excel formula-injection payloads are neutralized before writing to .xlsx
    bad_log = client.post(
        "/api/maintenance/logs",
        json={
            "user_id": "sec_user",
            "plant_or_crop": "Rice",
            "location": "Hyderabad, India",
            "activity_type": "checklist",
            "task_title": "=CMD|'/C calc'!A0",
            "notes": "+1+1",
        },
    )
    assert bad_log.status_code == 200
    saved = bad_log.json()["log"]
    assert saved["task_title"].startswith("'=CMD")
    assert saved["notes"].startswith("'+1+1")

