"""Plant Care Reminder Engine: generates timely notifications and recurring schedules."""

from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Optional
import uuid

import openpyxl

from app.config import USER_DATA_DIR, USER_PLANTS_EXCEL_DB
from app.models import (
    CarePlanRequest,
    CarePlanResponse,
    LocationInput,
    LocationResolution,
    MaintenanceTaskItem,
    ReminderNotification,
)
from app.services.comparison_service import build_country_comparisons
from app.services.excel_db_service import ExcelDatabaseService, db_service, sanitize_excel_cell
from app.services.location_service import resolve_location


def _parse_watering_days_from_text(text: Optional[str]) -> int:
    t = (text or "").strip().lower()
    if not t:
        return 7
    if "consistently moist" in t or "evenly moist" in t or "keep soil moist" in t:
        return 3
    if "slightly moist" in t or "regular" in t:
        return 5
    if "weekly" in t:
        return 7
    if "when dry" in t or "dry between" in t or "soil is dry" in t or "feels dry" in t or "topsoil is dry" in t:
        return 10
    if "keep moist" in t:
        return 3
    return 7


def _status_for_delta(days_until_due: int) -> tuple[str, str]:
    if days_until_due < 0:
        return "OVERDUE", "CRITICAL"
    if days_until_due == 0:
        return "DUE_TODAY", "HIGH"
    if days_until_due <= 2:
        return "UPCOMING", "MEDIUM"
    return "UPCOMING", "LOW"


def _compute_due(last_done: Optional[date], interval_days: int, ref_date: date) -> tuple[date, int]:
    if last_done is None:
        return ref_date, 0
    due = last_done + timedelta(days=interval_days)
    return due, (due - ref_date).days


class ReminderEngine:
    """Generates dataset-backed timely notifications for watering, fertilizing, pruning, and other care."""

    def __init__(self, db: ExcelDatabaseService = db_service) -> None:
        self.db = db

    def generate_care_plan(self, req: CarePlanRequest) -> CarePlanResponse:
        loc = resolve_location(
            LocationInput(
                location=req.location,
                country=req.country,
                region=req.region,
                latitude=req.latitude,
                longitude=req.longitude,
            )
        )
        if loc.needs_location_prompt:
            return CarePlanResponse(
                status="location_required",
                location=loc,
                query_crop=req.plant_or_crop,
                canonical_crop=req.plant_or_crop,
                matched_synonyms=[],
                datasets_fetched=[],
                dataset_summary={},
                dataset_sample_rows={},
                notifications=[],
                schedule_calendar=[],
                remedies=[],
                other_countries_comparison=[],
                other_countries_summary_text=loc.prompt_message or "Please provide your location/country.",
                generated_at=datetime.now().isoformat(timespec="seconds"),
            )

        bundle = self.db.fetch_crop_bundle(req.plant_or_crop, loc)
        canonical = bundle["canonical_crop"]
        summary = bundle["summary"]
        raw_matches = bundle["raw_matches"]
        ref_date = req.reference_date or date.today()

        ds1_sum = summary.get("indoor_plant_health", {})
        ds2_sum = summary.get("plant_care_guide", {})
        ds3_sum = summary.get("crop_irrigation_cycles", {})
        ds4_sum = summary.get("smart_farm_sensors", {})
        ds5_sum = summary.get("indian_subcontinent_supplement", {})
        ds6_sum = summary.get("crop_npk_recommendations", {})
        supp_rec: Optional[dict[str, Any]] = ds5_sum.get("primary_record")

        notifications: list[ReminderNotification] = []

        # 1. WATERING REMINDER
        water_interval = None
        water_basis_parts: list[str] = []
        water_action_parts: list[str] = []

        if ds1_sum.get("avg_watering_frequency_days"):
            water_interval = max(1, round(ds1_sum["avg_watering_frequency_days"]))
            water_basis_parts.append(
                f"Dataset 1 avg frequency: {ds1_sum['avg_watering_frequency_days']} days, avg {ds1_sum.get('avg_watering_amount_ml')} ml"
            )
            water_action_parts.append(f"Water ~{ds1_sum.get('avg_watering_amount_ml')} ml")
        if supp_rec and supp_rec.get("watering_frequency_days"):
            supp_days = int(supp_rec["watering_frequency_days"])
            water_interval = water_interval or supp_days
            water_basis_parts.append(
                f"Dataset 5 ({supp_rec.get('country')}/{supp_rec.get('subregion')}): every {supp_days} days via {supp_rec.get('irrigation_method')}"
            )
            water_action_parts.append(
                f"{supp_rec.get('watering_amount_or_depth')} ({supp_rec.get('irrigation_method')})"
            )
        if ds2_sum.get("watering_guidance"):
            if water_interval is None:
                water_interval = _parse_watering_days_from_text(
                    ds2_sum.get("watering_original") or ds2_sum["watering_guidance"]
                )
            water_basis_parts.append(f"Dataset 2 guidance: '{ds2_sum['watering_guidance']}'")
            if not water_action_parts:
                water_action_parts.append(ds2_sum.get("watering_original") or ds2_sum["watering_guidance"])
        if ds3_sum.get("avg_soil_moisture_when_irrigating") is not None:
            water_basis_parts.append(
                f"Dataset 3 irrigation active avg moisture: {ds3_sum['avg_soil_moisture_when_irrigating']} (crop days {ds3_sum.get('crop_days_range')})"
            )
        if ds4_sum.get("avg_soil_moisture_pct") is not None:
            water_basis_parts.append(
                f"Dataset 4 ({', '.join(ds4_sum.get('regions', []))}) avg moisture: {ds4_sum['avg_soil_moisture_pct']}%, irrigation: {ds4_sum.get('common_irrigation_type')}"
            )

        if water_interval is None:
            water_interval = 7
            water_basis_parts.append("Fallback standard interval (no exact numeric frequency in matched sheets)")

        moisture_trigger = (
            float(supp_rec["soil_moisture_trigger_pct"])
            if supp_rec and supp_rec.get("soil_moisture_trigger_pct") is not None
            else ds4_sum.get("avg_soil_moisture_pct") or ds1_sum.get("avg_soil_moisture_pct")
        )

        w_due, w_delta = _compute_due(req.last_watered_date, water_interval, ref_date)
        w_status, w_priority = _status_for_delta(w_delta)

        # Override urgency if live soil moisture is below trigger
        moisture_note = ""
        if req.current_soil_moisture_pct is not None and moisture_trigger is not None:
            if req.current_soil_moisture_pct < moisture_trigger:
                w_due = ref_date
                w_delta = 0
                w_status = "DUE_TODAY"
                w_priority = "CRITICAL"
                moisture_note = (
                    f" URGENT: Current soil moisture ({req.current_soil_moisture_pct}%) is below dataset trigger ({moisture_trigger}%)."
                )
            elif req.current_soil_moisture_pct > moisture_trigger + 18 and _norm_name(canonical) != "rice":
                moisture_note = (
                    f" Note: Soil moisture ({req.current_soil_moisture_pct}%) is currently high; inspect drainage before watering."
                )

        notifications.append(
            ReminderNotification(
                notification_id=f"WATER-{uuid.uuid4().hex[:6].upper()}",
                category="Watering",
                priority=w_priority,
                status=w_status,
                title=f"Watering Reminder: {canonical}",
                message=(
                    f"Water {canonical} every {water_interval} day(s) for {loc.country} ({loc.subregion}). "
                    f"Next due: {w_due.isoformat()}.{moisture_note}"
                ),
                due_date=w_due.isoformat(),
                days_until_due=w_delta,
                interval_days=water_interval,
                recommended_action="; ".join(water_action_parts) if water_action_parts else f"Water every {water_interval} days",
                dataset_basis=" | ".join(water_basis_parts),
            )
        )

        # 2. FERTILIZING REMINDER
        fert_interval = 30
        fert_basis: list[str] = []
        fert_action_parts: list[str] = []
        skip_fert = False

        if supp_rec and supp_rec.get("fertilizer_interval_days"):
            fert_interval = int(supp_rec["fertilizer_interval_days"])
            fert_basis.append(f"Dataset 5: {supp_rec.get('fertilizer_type')} every {fert_interval} days")
            fert_action_parts.append(f"{supp_rec.get('fertilizer_type')} — {supp_rec.get('fertilizer_schedule')}")
        if ds1_sum.get("common_fertilizer_type"):
            fert_basis.append(
                f"Dataset 1: {ds1_sum['common_fertilizer_type']} (~{ds1_sum.get('avg_fertilizer_amount_ml')} ml)"
            )
            fert_action_parts.append(
                f"Apply {ds1_sum['common_fertilizer_type']} (~{ds1_sum.get('avg_fertilizer_amount_ml')} ml)"
            )
        if ds4_sum.get("common_fertilizer_type"):
            fert_basis.append(f"Dataset 4: common fertilizer '{ds4_sum['common_fertilizer_type']}'")
            if not fert_action_parts:
                fert_action_parts.append(f"Use {ds4_sum['common_fertilizer_type']} fertilizer")
        if ds6_sum:
            npk_str = f"N:{ds6_sum.get('avg_n')} P:{ds6_sum.get('avg_p')} K:{ds6_sum.get('avg_k')}"
            fert_basis.append(f"Dataset 6 NPK target: {npk_str} (pH {ds6_sum.get('avg_ph')})")
            fert_action_parts.append(f"Target NPK {npk_str} kg/ha ratio (Dataset 6)")
        if ds2_sum.get("fertilization_type"):
            fert_type_2 = ds2_sum["fertilization_type"]
            fert_basis.append(f"Dataset 2: '{fert_type_2}'")
            if fert_type_2.strip().lower() in ("no", "none") and not supp_rec and not ds4_sum and not ds6_sum:
                skip_fert = True

        if skip_fert:
            notifications.append(
                ReminderNotification(
                    notification_id=f"FERT-{uuid.uuid4().hex[:6].upper()}",
                    category="Fertilizing",
                    priority="LOW",
                    status="ON_TRACK",
                    title=f"Fertilizing Advisory: {canonical}",
                    message=f"Dataset 2 indicates 'No' routine fertilization required for {canonical}; feed lightly only during active spring growth.",
                    due_date=(ref_date + timedelta(days=90)).isoformat(),
                    days_until_due=90,
                    interval_days=90,
                    recommended_action="Skip routine fertilizer; optional light compost top-dress in spring.",
                    dataset_basis=" | ".join(fert_basis),
                )
            )
        else:
            f_due, f_delta = _compute_due(req.last_fertilized_date, fert_interval, ref_date)
            f_status, f_priority = _status_for_delta(f_delta)
            notifications.append(
                ReminderNotification(
                    notification_id=f"FERT-{uuid.uuid4().hex[:6].upper()}",
                    category="Fertilizing",
                    priority=f_priority,
                    status=f_status,
                    title=f"Fertilizing Reminder: {canonical}",
                    message=f"Fertilize {canonical} on {f_due.isoformat()} (every {fert_interval} days).",
                    due_date=f_due.isoformat(),
                    days_until_due=f_delta,
                    interval_days=fert_interval,
                    recommended_action="; ".join(fert_action_parts) if fert_action_parts else "Apply balanced organic/NPK fertilizer",
                    dataset_basis=" | ".join(fert_basis) if fert_basis else "Dataset default schedule",
                )
            )

        # 3. PRUNING REMINDER
        if supp_rec:
            prun_req = str(supp_rec.get("pruning_required") or "No").strip()
            prun_interval = int(supp_rec.get("pruning_interval_days") or 0)
            prun_method = str(supp_rec.get("pruning_method_and_season") or "")
            if prun_req.lower() == "yes" and prun_interval > 0:
                p_due, p_delta = _compute_due(req.last_pruned_date, prun_interval, ref_date)
                p_status, p_priority = _status_for_delta(p_delta)
                notifications.append(
                    ReminderNotification(
                        notification_id=f"PRUNE-{uuid.uuid4().hex[:6].upper()}",
                        category="Pruning",
                        priority=p_priority,
                        status=p_status,
                        title=f"Pruning Reminder: {canonical}",
                        message=f"Pruning due {p_due.isoformat()} (every {prun_interval} days): {prun_method}",
                        due_date=p_due.isoformat(),
                        days_until_due=p_delta,
                        interval_days=prun_interval,
                        recommended_action=prun_method,
                        dataset_basis=f"Dataset 5 ({supp_rec.get('data_source')})",
                    )
                )
            else:
                notifications.append(
                    ReminderNotification(
                        notification_id=f"PRUNE-{uuid.uuid4().hex[:6].upper()}",
                        category="Pruning",
                        priority="LOW",
                        status="ON_TRACK",
                        title=f"Pruning & Canopy Check: {canonical}",
                        message=f"Routine structural pruning not required for {canonical}. Guidance: {prun_method}",
                        due_date=(ref_date + timedelta(days=30)).isoformat(),
                        days_until_due=30,
                        interval_days=30,
                        recommended_action=prun_method or "Remove only dead/diseased lower leaves.",
                        dataset_basis=f"Dataset 5 ({supp_rec.get('data_source')})",
                    )
                )
        else:
            prune_interval = 45 if ds1_sum else 60
            p_due, p_delta = _compute_due(req.last_pruned_date, prune_interval, ref_date)
            p_status, p_priority = _status_for_delta(p_delta)
            notifications.append(
                ReminderNotification(
                    notification_id=f"PRUNE-{uuid.uuid4().hex[:6].upper()}",
                    category="Pruning",
                    priority=p_priority,
                    status=p_status,
                    title=f"Pruning & Grooming Reminder: {canonical}",
                    message=f"Trim yellowed/dead leaves and leggy stems for {canonical} (growth rate: {ds2_sum.get('growth_rate') or 'moderate'}).",
                    due_date=p_due.isoformat(),
                    days_until_due=p_delta,
                    interval_days=prune_interval,
                    recommended_action="Sanitize shears, remove dead/yellow foliage, and pinch tips above leaf nodes for fuller growth.",
                    dataset_basis="Dataset 1 & 2 (Growth & Health_Notes)",
                )
            )

        # 4. OTHER PLANT-CARE ACTIVITIES: PEST, DISEASE, SOIL, SUNLIGHT, HARVEST/STAGE
        # 4a. Pest Control
        pest_name = req.observed_pest or (ds1_sum.get("common_pests")[0] if ds1_sum.get("common_pests") else None)
        if req.observed_pest and _norm_name(req.observed_pest) != "none":
            notifications.append(
                ReminderNotification(
                    notification_id=f"PEST-{uuid.uuid4().hex[:6].upper()}",
                    category="Pest Control",
                    priority="CRITICAL" if _norm_name(req.pest_severity) == "high" else "HIGH",
                    status="ACTION_REQUIRED",
                    title=f"Active Pest Alert: {req.observed_pest} ({req.pest_severity or 'Observed'})",
                    message=f"Treat {req.observed_pest} on {canonical} today and repeat inspection in 5 days.",
                    due_date=ref_date.isoformat(),
                    days_until_due=0,
                    interval_days=5,
                    recommended_action="Inspect leaf undersides, install sticky/pheromone traps, and apply Neem oil IPM or targeted remedy from Remedies sheet.",
                    dataset_basis="User observation + Remedies_Lookup / Dataset 1",
                )
            )
        else:
            common_pests_str = (
                supp_rec.get("common_pests_diseases")
                if supp_rec
                else (", ".join(ds1_sum.get("common_pests", [])) or "Aphids, Whiteflies, Spider mites")
            )
            notifications.append(
                ReminderNotification(
                    notification_id=f"PEST-{uuid.uuid4().hex[:6].upper()}",
                    category="Pest Control",
                    priority="MEDIUM",
                    status="UPCOMING",
                    title=f"Preventive Pest Scouting: {canonical}",
                    message=f"Check leaves and stems every 10 days for: {common_pests_str}.",
                    due_date=(ref_date + timedelta(days=7)).isoformat(),
                    days_until_due=7,
                    interval_days=10,
                    recommended_action=f"Scout for {common_pests_str}; maintain traps & Neem spray readiness.",
                    dataset_basis="Dataset 1 & Dataset 5",
                )
            )

        # 4b. Disease Care & Health Notes
        if req.crop_disease_status and _norm_name(req.crop_disease_status) != "none":
            sev = req.crop_disease_status
            notifications.append(
                ReminderNotification(
                    notification_id=f"DISEASE-{uuid.uuid4().hex[:6].upper()}",
                    category="Disease Care",
                    priority="CRITICAL" if _norm_name(sev) == "severe" else "HIGH",
                    status="ACTION_REQUIRED",
                    title=f"Crop Disease Alert ({sev}): {canonical}",
                    message=f"{sev} disease status reported on {canonical}. Immediate IPM intervention required.",
                    due_date=ref_date.isoformat(),
                    days_until_due=0,
                    interval_days=3,
                    recommended_action="Follow Remedies_Lookup for Trichoderma/Pseudomonas bio-control or KVK-recommended fungicide/bactericide.",
                    dataset_basis="Dataset 4 (crop_disease_status) + Remedies_Lookup",
                )
            )
        elif req.observed_health_notes and _norm_name(req.observed_health_notes) not in ("none", "dark green color", "new bud", "strong stem"):
            notifications.append(
                ReminderNotification(
                    notification_id=f"HEALTH-{uuid.uuid4().hex[:6].upper()}",
                    category="Disease Care",
                    priority="HIGH",
                    status="ACTION_REQUIRED",
                    title=f"Plant Symptom Alert: {req.observed_health_notes}",
                    message=f"Observed '{req.observed_health_notes}' on {canonical}. Apply corrective care immediately.",
                    due_date=ref_date.isoformat(),
                    days_until_due=0,
                    interval_days=3,
                    recommended_action="Check soil moisture, drainage, and apply remedy listed in Remedies_Lookup.",
                    dataset_basis="Dataset 1 (Health_Notes) + Remedies_Lookup",
                )
            )

        # 4c. Soil & Moisture Check
        soil_msg_parts = []
        if ds4_sum.get("avg_soil_ph") is not None:
            soil_msg_parts.append(f"Target Soil pH ~{ds4_sum['avg_soil_ph']}")
        elif ds6_sum.get("avg_ph") is not None:
            soil_msg_parts.append(f"Target Soil pH ~{ds6_sum['avg_ph']} (Dataset 6)")
        elif supp_rec and supp_rec.get("soil_ph_min") is not None:
            soil_msg_parts.append(f"Optimal Soil pH {supp_rec['soil_ph_min']}-{supp_rec['soil_ph_max']}")
        if ds6_sum:
            soil_msg_parts.append(f"NPK avg N:{ds6_sum.get('avg_n')} P:{ds6_sum.get('avg_p')} K:{ds6_sum.get('avg_k')}")
        if moisture_trigger is not None:
            soil_msg_parts.append(f"Moisture trigger {moisture_trigger}%")
        if ds1_sum.get("common_soil_type"):
            soil_msg_parts.append(f"Preferred soil: {ds1_sum['common_soil_type']}")
        elif ds2_sum.get("soil"):
            soil_msg_parts.append(f"Preferred soil: {ds2_sum['soil']}")

        notifications.append(
            ReminderNotification(
                notification_id=f"SOIL-{uuid.uuid4().hex[:6].upper()}",
                category="Soil & Moisture",
                priority="MEDIUM",
                status="UPCOMING",
                title=f"Soil & Moisture Inspection: {canonical}",
                message=" | ".join(soil_msg_parts) if soil_msg_parts else "Check topsoil moisture and drainage.",
                due_date=(ref_date + timedelta(days=3)).isoformat(),
                days_until_due=3,
                interval_days=7,
                recommended_action="Verify drainage, aeration, and soil moisture before irrigation.",
                dataset_basis="Dataset 1, 2, 3, 4, 5 & 6",
            )
        )

        # 4d. Sunlight & Microclimate
        sun_parts = []
        if ds1_sum.get("common_sunlight_exposure"):
            sun_parts.append(f"Sunlight: {ds1_sum['common_sunlight_exposure']}")
        elif supp_rec and supp_rec.get("sunlight_requirement"):
            sun_parts.append(f"Sunlight: {supp_rec['sunlight_requirement']}")
        elif ds2_sum.get("sunlight"):
            sun_parts.append(f"Sunlight: {ds2_sum['sunlight']}")
        if ds1_sum.get("avg_room_temp_c") is not None:
            sun_parts.append(f"Avg Temp: {ds1_sum['avg_room_temp_c']}°C, Humidity: {ds1_sum.get('avg_humidity_pct')}%")
        elif ds6_sum:
            sun_parts.append(
                f"Target Temp: {ds6_sum.get('avg_temperature_c')}°C, Humidity: {ds6_sum.get('avg_humidity_pct')}%, Rainfall: {ds6_sum.get('avg_rainfall_mm')} mm"
            )
        elif supp_rec:
            sun_parts.append(
                f"Optimal Temp: {supp_rec.get('optimal_temp_c_min')}-{supp_rec.get('optimal_temp_c_max')}°C, Humidity: {supp_rec.get('optimal_humidity_pct')}%"
            )

        notifications.append(
            ReminderNotification(
                notification_id=f"SUN-{uuid.uuid4().hex[:6].upper()}",
                category="Sunlight & Microclimate",
                priority="LOW",
                status="ON_TRACK",
                title=f"Sunlight & Climate Check: {canonical}",
                message=" | ".join(sun_parts) if sun_parts else "Ensure optimal light exposure.",
                due_date=(ref_date + timedelta(days=7)).isoformat(),
                days_until_due=7,
                interval_days=14,
                recommended_action=supp_rec.get("other_care_activities") if supp_rec else "Rotate pots weekly or maintain field shade/spacing.",
                dataset_basis="Dataset 1, 2, 4 & 5",
            )
        )

        # 4e. Harvest & Crop Stage Countdown (when sowing_date or crop cycle days are available)
        total_days = (
            ds4_sum.get("avg_total_days")
            or (int(supp_rec["harvest_days"]) if supp_rec and supp_rec.get("harvest_days") else None)
            or ds3_sum.get("max_crop_days")
        )
        if req.sowing_date and total_days:
            elapsed = (ref_date - req.sowing_date).days
            harvest_date = req.sowing_date + timedelta(days=int(total_days))
            days_left = (harvest_date - ref_date).days
            h_status, h_prio = ("DUE_TODAY", "HIGH") if days_left <= 0 else (("UPCOMING", "HIGH") if days_left <= 10 else ("ON_TRACK", "LOW"))
            notifications.append(
                ReminderNotification(
                    notification_id=f"HARV-{uuid.uuid4().hex[:6].upper()}",
                    category="Harvest & Stage",
                    priority=h_prio,
                    status=h_status,
                    title=f"Crop Stage & Harvest Countdown: {canonical} (Day {max(0, elapsed)}/{int(total_days)})",
                    message=(
                        f"Sown on {req.sowing_date.isoformat()}. Expected harvest around {harvest_date.isoformat()} "
                        f"({days_left} day(s) remaining). Stop irrigation 10-15 days before harvest for grain/tuber curing where applicable."
                    ),
                    due_date=harvest_date.isoformat(),
                    days_until_due=days_left,
                    interval_days=None,
                    recommended_action=(
                        supp_rec.get("other_care_activities")
                        if supp_rec
                        else "Monitor maturity indicators and prepare harvest/curing."
                    ),
                    dataset_basis="Dataset 3, 4 & 5 (total_days / CropDays / harvest_days)",
                )
            )
        elif supp_rec and supp_rec.get("sowing_window"):
            notifications.append(
                ReminderNotification(
                    notification_id=f"STAGE-{uuid.uuid4().hex[:6].upper()}",
                    category="Harvest & Stage",
                    priority="LOW",
                    status="ON_TRACK",
                    title=f"Seasonal Calendar ({loc.country}): {canonical}",
                    message=f"Recommended sowing window: {supp_rec.get('sowing_window')} | Cycle: ~{supp_rec.get('harvest_days')} days | Season: {supp_rec.get('season')}.",
                    due_date=(ref_date + timedelta(days=14)).isoformat(),
                    days_until_due=14,
                    interval_days=None,
                    recommended_action=str(supp_rec.get("other_care_activities") or "Align care with regional monsoon/winter season."),
                    dataset_basis=f"Dataset 5 ({supp_rec.get('data_source')})",
                )
            )

        # Sort notifications by urgency (CRITICAL -> HIGH -> MEDIUM -> LOW, then days_until_due)
        prio_rank = {"CRITICAL": 0, "HIGH": 1, "MEDIUM": 2, "LOW": 3}
        notifications.sort(key=lambda n: (prio_rank.get(n.priority, 9), n.days_until_due))

        # 5. Build 30-day Care Schedule Calendar
        schedule_calendar = self._build_30_day_calendar(notifications, ref_date)

        # 6. Fetch Remedies directly from Excel DB
        remedies = self.db.fetch_remedies(
            health_notes=req.observed_health_notes,
            pest=req.observed_pest,
            disease_status=req.crop_disease_status,
            soil_moisture_pct=req.current_soil_moisture_pct,
            moisture_trigger_pct=moisture_trigger,
            supplement_record=supp_rec,
            ds1_common_notes=ds1_sum.get("common_health_notes"),
            ds1_common_pests=ds1_sum.get("common_pests"),
        )

        # 7. Build "If you are in other countries like..." comparison
        comparisons, comp_text = build_country_comparisons(canonical, loc, raw_matches)

        # 8. Build Crop-Specific Dynamic Maintenance Checklist
        maintenance_checklist = self._build_maintenance_checklist(
            canonical=canonical,
            loc=loc,
            summary=summary,
            supp_rec=supp_rec,
            moisture_trigger=moisture_trigger,
            water_interval=water_interval,
        )

        return CarePlanResponse(
            status="ok",
            location=loc,
            query_crop=req.plant_or_crop,
            canonical_crop=canonical,
            matched_synonyms=bundle["aliases"],
            datasets_fetched=bundle["datasets_fetched"],
            dataset_summary=summary,
            dataset_sample_rows=bundle["samples"],
            notifications=notifications,
            schedule_calendar=schedule_calendar,
            remedies=remedies,
            maintenance_checklist=maintenance_checklist,
            other_countries_comparison=comparisons,
            other_countries_summary_text=comp_text,
            generated_at=datetime.now().isoformat(timespec="seconds"),
        )

    def _build_maintenance_checklist(
        self,
        canonical: str,
        loc: LocationResolution,
        summary: dict[str, Any],
        supp_rec: Optional[dict[str, Any]],
        moisture_trigger: Optional[float],
        water_interval: int,
    ) -> list[MaintenanceTaskItem]:
        """Generate crop-specific field/plant maintenance checklist items from matched Excel datasets."""
        items: list[MaintenanceTaskItem] = []
        ds1_sum = summary.get("indoor_plant_health", {})
        ds2_sum = summary.get("plant_care_guide", {})
        ds3_sum = summary.get("crop_irrigation_cycles", {})
        ds4_sum = summary.get("smart_farm_sensors", {})
        ds6_sum = summary.get("crop_npk_recommendations", {})

        # 1. Moisture & Irrigation Trigger Check
        moisture_details_parts: list[str] = []
        if moisture_trigger is not None:
            moisture_details_parts.append(f"Irrigate when soil moisture drops near {moisture_trigger}%")
        if ds1_sum.get("avg_watering_amount_ml"):
            moisture_details_parts.append(f"Indoor avg dose: ~{ds1_sum['avg_watering_amount_ml']} ml")
        elif supp_rec and supp_rec.get("watering_amount_or_depth"):
            moisture_details_parts.append(
                f"{supp_rec['watering_amount_or_depth']} ({supp_rec.get('irrigation_method') or 'standard irrigation'})"
            )
        elif ds2_sum.get("watering_original"):
            moisture_details_parts.append(str(ds2_sum["watering_original"]))
        if ds3_sum.get("crop_days_range"):
            moisture_details_parts.append(f"Cycle range: {ds3_sum['crop_days_range']}")
        items.append(
            MaintenanceTaskItem(
                task_id="moisture-watering-check",
                category="Soil & Moisture",
                title=f"Check topsoil moisture & {canonical} watering readiness",
                details=" | ".join(moisture_details_parts) if moisture_details_parts else "Verify root-zone moisture 2 inches deep before watering.",
                frequency=f"Every {water_interval} day(s)",
                priority="HIGH",
                dataset_source="Datasets 1, 2, 3, 4 & 5",
            )
        )

        # 2. Crop-Specific Cultural / Field Care (Dataset 5: earthing up, bagging, mulching, drainage, Bahar)
        if supp_rec and supp_rec.get("other_care_activities"):
            items.append(
                MaintenanceTaskItem(
                    task_id="regional-field-care",
                    category="Seasonal Field Care",
                    title=f"{canonical} regional care ({loc.country} / {supp_rec.get('subregion')})",
                    details=str(supp_rec["other_care_activities"]),
                    frequency=f"Season: {supp_rec.get('season') or 'Active'}",
                    priority="HIGH",
                    dataset_source=f"05_indian_subcontinent_supplement.xlsx ({supp_rec.get('data_source')})",
                )
            )

        # 3. Soil NPK & pH Check (Dataset 6 & Dataset 4/5)
        if ds6_sum:
            items.append(
                MaintenanceTaskItem(
                    task_id="npk-ph-check",
                    category="Fertilizing & NPK",
                    title=f"Verify {canonical} soil NPK balance & pH (~{ds6_sum.get('avg_ph')})",
                    details=(
                        f"Dataset target N:{ds6_sum.get('avg_n')} P:{ds6_sum.get('avg_p')} K:{ds6_sum.get('avg_k')} kg/ha | "
                        f"Target pH ~{ds6_sum.get('avg_ph')} | Avg rainfall {ds6_sum.get('avg_rainfall_mm')} mm."
                    ),
                    frequency="Pre-basal & split top-dress",
                    priority="MEDIUM",
                    dataset_source="06_crop_npk_recommendations.xlsx",
                )
            )
        elif supp_rec and supp_rec.get("fertilizer_schedule"):
            items.append(
                MaintenanceTaskItem(
                    task_id="fertilizer-schedule-check",
                    category="Fertilizing & NPK",
                    title=f"Inspect nutrient uptake & {supp_rec.get('fertilizer_type') or 'fertilizer'} schedule",
                    details=str(supp_rec["fertilizer_schedule"]),
                    frequency=f"Every {supp_rec.get('fertilizer_interval_days') or 30} day(s)",
                    priority="MEDIUM",
                    dataset_source=f"05_indian_subcontinent_supplement.xlsx ({supp_rec.get('data_source')})",
                )
            )
        elif ds1_sum.get("common_fertilizer_type"):
            items.append(
                MaintenanceTaskItem(
                    task_id="indoor-feed-check",
                    category="Fertilizing & NPK",
                    title=f"Check pot soil drainage & apply {ds1_sum['common_fertilizer_type']} feed",
                    details=f"Dataset 1 indoor average dose ~{ds1_sum.get('avg_fertilizer_amount_ml')} ml; avoid salt buildup.",
                    frequency="Monthly / active growth",
                    priority="MEDIUM",
                    dataset_source="01_indoor_plant_health.xlsx",
                )
            )

        # 4. Pruning & Canopy Grooming
        if supp_rec and str(supp_rec.get("pruning_required") or "").strip().lower() == "yes":
            items.append(
                MaintenanceTaskItem(
                    task_id="pruning-canopy-check",
                    category="Pruning & Canopy",
                    title=f"Prune & train {canonical} canopy",
                    details=str(supp_rec.get("pruning_method_and_season") or "Prune dead/crossing shoots with sanitized shears."),
                    frequency=f"Every {supp_rec.get('pruning_interval_days') or 60} day(s)",
                    priority="MEDIUM",
                    dataset_source=f"05_indian_subcontinent_supplement.xlsx ({supp_rec.get('data_source')})",
                )
            )
        else:
            items.append(
                MaintenanceTaskItem(
                    task_id="sanitation-leaf-grooming",
                    category="Pruning & Canopy",
                    title=f"Remove yellowed/dried lower leaves on {canonical}",
                    details="Sanitize shears before trimming spent leaves; keep base clean for airflow.",
                    frequency="Bi-weekly",
                    priority="LOW",
                    dataset_source="01_indoor_plant_health & 02_plant_care_guide",
                )
            )

        # 5. Pest & Health Note Scouting
        pest_list = (
            supp_rec.get("common_pests_diseases")
            if supp_rec and supp_rec.get("common_pests_diseases")
            else (", ".join(ds1_sum.get("common_pests", [])) or "Aphids, Whiteflies, Spider mites")
        )
        note_hint = (
            f" Watch symptoms: {', '.join(ds1_sum['common_health_notes'])}."
            if ds1_sum.get("common_health_notes")
            else ""
        )
        items.append(
            MaintenanceTaskItem(
                task_id="pest-leaf-scouting",
                category="Pest Scouting",
                title=f"Scout leaf undersides & stems for {pest_list}",
                details=f"Check sticky/pheromone traps and new buds; keep Neem IPM ready.{note_hint}",
                frequency="Every 7-10 days",
                priority="HIGH",
                dataset_source="Datasets 1, 4 & 5",
            )
        )

        # 6. Sunlight, Humidity & Drainage Check
        clim_parts: list[str] = []
        if ds1_sum.get("common_sunlight_exposure") or ds2_sum.get("sunlight") or (supp_rec and supp_rec.get("sunlight_requirement")):
            clim_parts.append(
                f"Light: {ds1_sum.get('common_sunlight_exposure') or (supp_rec.get('sunlight_requirement') if supp_rec else None) or ds2_sum.get('sunlight')}"
            )
        if ds1_sum.get("avg_humidity_pct") is not None:
            clim_parts.append(f"Target humidity ~{ds1_sum['avg_humidity_pct']}% at {ds1_sum.get('avg_room_temp_c')}°C")
        elif ds4_sum.get("avg_soil_ph") is not None:
            clim_parts.append(f"Field pH ~{ds4_sum['avg_soil_ph']}, avg temp {ds4_sum.get('avg_temperature_c')}°C")
        items.append(
            MaintenanceTaskItem(
                task_id="drainage-microclimate-check",
                category="Climate & Drainage",
                title=f"Inspect pot drainage holes / runoff channels & light exposure",
                details=" | ".join(clim_parts) if clim_parts else "Prevent standing water after irrigation or rain and verify light exposure.",
                frequency="Weekly",
                priority="LOW",
                dataset_source="Datasets 1, 2 & 4",
            )
        )
        return items

    def _build_30_day_calendar(
        self, notifications: list[ReminderNotification], ref_date: date
    ) -> list[dict[str, Any]]:
        events: list[dict[str, Any]] = []
        end_date = ref_date + timedelta(days=30)

        for n in notifications:
            try:
                first_due = date.fromisoformat(n.due_date)
            except ValueError:
                continue
            start_cursor = max(ref_date, first_due) if first_due < ref_date else first_due
            if first_due < ref_date:
                events.append({
                    "date": ref_date.isoformat(),
                    "category": n.category,
                    "priority": n.priority,
                    "task": f"[OVERDUE from {n.due_date}] {n.title}",
                    "action": n.recommended_action,
                })
                if n.interval_days and n.interval_days > 0:
                    start_cursor = ref_date + timedelta(days=n.interval_days)
                else:
                    continue

            if n.interval_days and n.interval_days > 0:
                cur = start_cursor
                while cur <= end_date:
                    events.append({
                        "date": cur.isoformat(),
                        "category": n.category,
                        "priority": n.priority,
                        "task": n.title,
                        "action": n.recommended_action,
                    })
                    cur += timedelta(days=n.interval_days)
            elif start_cursor <= end_date:
                events.append({
                    "date": start_cursor.isoformat(),
                    "category": n.category,
                    "priority": n.priority,
                    "task": n.title,
                    "action": n.recommended_action,
                })

        events.sort(key=lambda e: (e["date"], e["category"]))
        return events


def _norm_name(val: Optional[str]) -> str:
    return (val or "").strip().lower()


# --- Persistent User Plant Subscription Store (Excel-backed) ---

SUB_HEADERS = [
    "subscription_id",
    "user_id",
    "plant_or_crop",
    "nickname",
    "location",
    "sowing_date",
    "last_watered_date",
    "last_fertilized_date",
    "last_pruned_date",
    "current_soil_moisture_pct",
    "observed_health_notes",
    "observed_pest",
    "created_at",
]


MAINT_HEADERS = [
    "log_id",
    "user_id",
    "subscription_id",
    "plant_or_crop",
    "location",
    "activity_type",
    "task_id",
    "task_title",
    "completed_date",
    "notes",
    "logged_at",
]


class SubscriptionStore:
    """Stores user plant reminder subscriptions in Microsoft Excel (.xlsx)."""

    def __init__(self, path: Path = USER_PLANTS_EXCEL_DB) -> None:
        self.path = path

    def _ensure_file(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        if not self.path.exists():
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Subscriptions"
            ws.append(SUB_HEADERS)
            ws_m = wb.create_sheet("Maintenance_History")
            ws_m.append(MAINT_HEADERS)
            wb.save(self.path)
            return
        wb = openpyxl.load_workbook(self.path)
        changed = False
        if "Subscriptions" not in wb.sheetnames:
            ws = wb.create_sheet("Subscriptions", 0)
            ws.append(SUB_HEADERS)
            changed = True
        if "Maintenance_History" not in wb.sheetnames:
            ws_m = wb.create_sheet("Maintenance_History")
            ws_m.append(MAINT_HEADERS)
            changed = True
        if changed:
            wb.save(self.path)
        else:
            wb.close()

    def list_all(self, user_id: Optional[str] = None) -> list[dict[str, Any]]:
        self._ensure_file()
        wb = openpyxl.load_workbook(self.path, data_only=True)
        ws = wb["Subscriptions"]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if len(rows) <= 1:
            return []
        headers = [str(h) for h in rows[0]]
        result = []
        for r in rows[1:]:
            if not any(r):
                continue
            item = {headers[i]: (r[i] if i < len(r) else None) for i in range(len(headers))}
            if user_id and item.get("user_id") != user_id:
                continue
            result.append(item)
        return result

    def add(self, payload: dict[str, Any]) -> dict[str, Any]:
        self._ensure_file()
        sub_id = f"SUB-{uuid.uuid4().hex[:8].upper()}"
        record = {
            "subscription_id": sub_id,
            "user_id": sanitize_excel_cell(payload.get("user_id", "default_user"), 120),
            "plant_or_crop": sanitize_excel_cell(payload["plant_or_crop"], 120),
            "nickname": sanitize_excel_cell(payload.get("nickname") or payload["plant_or_crop"], 160),
            "location": sanitize_excel_cell(payload["location"], 160),
            "sowing_date": payload.get("sowing_date").isoformat() if payload.get("sowing_date") else "",
            "last_watered_date": payload.get("last_watered_date").isoformat() if payload.get("last_watered_date") else "",
            "last_fertilized_date": payload.get("last_fertilized_date").isoformat() if payload.get("last_fertilized_date") else "",
            "last_pruned_date": payload.get("last_pruned_date").isoformat() if payload.get("last_pruned_date") else "",
            "current_soil_moisture_pct": payload.get("current_soil_moisture_pct"),
            "observed_health_notes": sanitize_excel_cell(payload.get("observed_health_notes") or "", 160),
            "observed_pest": sanitize_excel_cell(payload.get("observed_pest") or "", 160),
            "created_at": datetime.now().isoformat(timespec="seconds"),
        }
        wb = openpyxl.load_workbook(self.path)
        ws = wb["Subscriptions"]
        ws.append([record[h] for h in SUB_HEADERS])
        wb.save(self.path)
        return record

    def mark_done(self, subscription_id: str, activity: str, completed: date) -> Optional[dict[str, Any]]:
        self._ensure_file()
        col_map = {
            "watering": "last_watered_date",
            "fertilizing": "last_fertilized_date",
            "pruning": "last_pruned_date",
        }
        target_col_name = col_map[activity]
        wb = openpyxl.load_workbook(self.path)
        ws = wb["Subscriptions"]
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        id_col = headers.index("subscription_id") + 1
        target_col = headers.index(target_col_name) + 1
        updated = None
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, id_col).value == subscription_id:
                ws.cell(r, target_col).value = completed.isoformat()
                updated = {headers[c - 1]: ws.cell(r, c).value for c in range(1, len(headers) + 1)}
                break
        wb.save(self.path)
        return updated


class MaintenanceLogStore:
    """Stores completed crop-specific maintenance tasks and care logs in the Excel Maintenance_History sheet."""

    def __init__(self, sub_store: SubscriptionStore) -> None:
        self.sub_store = sub_store

    def add_log(self, payload: dict[str, Any]) -> dict[str, Any]:
        self.sub_store._ensure_file()
        completed_val = payload.get("completed_date")
        completed_iso = (
            completed_val.isoformat()
            if isinstance(completed_val, date)
            else (str(completed_val).strip() if completed_val else date.today().isoformat())
        )
        record = {
            "log_id": f"LOG-{uuid.uuid4().hex[:8].upper()}",
            "user_id": sanitize_excel_cell(payload.get("user_id") or "default_user", 120),
            "subscription_id": sanitize_excel_cell(payload.get("subscription_id") or "", 64),
            "plant_or_crop": sanitize_excel_cell(payload["plant_or_crop"], 120),
            "location": sanitize_excel_cell(payload.get("location") or "", 160),
            "activity_type": sanitize_excel_cell(payload.get("activity_type") or "checklist", 40),
            "task_id": sanitize_excel_cell(payload.get("task_id") or "", 80),
            "task_title": sanitize_excel_cell(payload["task_title"], 240),
            "completed_date": completed_iso,
            "notes": sanitize_excel_cell(payload.get("notes") or "", 400),
            "logged_at": datetime.now().isoformat(timespec="seconds"),
        }
        wb = openpyxl.load_workbook(self.sub_store.path)
        ws = wb["Maintenance_History"]
        ws.append([record[h] for h in MAINT_HEADERS])
        wb.save(self.sub_store.path)
        return record

    def list_logs(
        self,
        user_id: Optional[str] = None,
        plant_or_crop: Optional[str] = None,
        limit: int = 100,
    ) -> list[dict[str, Any]]:
        self.sub_store._ensure_file()
        wb = openpyxl.load_workbook(self.sub_store.path, data_only=True)
        ws = wb["Maintenance_History"]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if len(rows) <= 1:
            return []
        headers = [str(h) for h in rows[0]]
        result: list[dict[str, Any]] = []
        crop_norm = _norm_name(plant_or_crop)
        for r in rows[1:]:
            if not any(r):
                continue
            item = {headers[i]: (r[i] if i < len(r) else None) for i in range(len(headers))}
            if user_id and item.get("user_id") != user_id:
                continue
            if crop_norm and _norm_name(item.get("plant_or_crop")) != crop_norm:
                continue
            result.append(item)
        result.reverse()  # newest first
        return result[:limit]

    def delete_log(self, log_id: str) -> bool:
        self.sub_store._ensure_file()
        wb = openpyxl.load_workbook(self.sub_store.path)
        ws = wb["Maintenance_History"]
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        id_col = headers.index("log_id") + 1
        deleted = False
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, id_col).value == log_id:
                ws.delete_rows(r, 1)
                deleted = True
                break
        if deleted:
            wb.save(self.sub_store.path)
        else:
            wb.close()
        return deleted


reminder_engine = ReminderEngine()
subscription_store = SubscriptionStore()
maintenance_store = MaintenanceLogStore(subscription_store)
